"""
Paper Note Agent — CLI entry point and pipeline orchestration.

Reads academic PDF papers and generates structured reading notes in Word (.docx)
format based on a template, using LLM for structured extraction and image classification.

Usage:
    python -m src.main --input "2.papers/paper.pdf"
    python -m src.main --batch "2.papers/"
    python -m src.main --setup
"""
import sys
import os
import io
import argparse
from pathlib import Path
from datetime import date
from typing import Callable

# Fix Windows GBK encoding issues — force UTF-8 on stdout/stderr
if sys.platform == 'win32':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

# Add project root to path
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.config import (
    TEMPLATE_FILE, PAPERS_DIR, OUTPUT_DIR,
    MAX_TEXT_CHARS, get_provider_config, provider_has_vision,
)
from src.utils.text_utils import detect_paper_language, truncate_for_context, remove_references_section
from src.utils.file_utils import get_paper_stem, list_pdfs, safe_filename


def build_parser() -> argparse.ArgumentParser:
    """Build command line argument parser."""
    parser = argparse.ArgumentParser(
        prog="paper-note-agent",
        description="Generate structured reading notes from academic PDF papers.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python -m src.main --input "2.papers/paper.pdf"
  python -m src.main --batch "2.papers/"
  python -m src.main --input "paper.pdf" --no-report --no-images
  python -m src.main --input "paper.pdf" --length-mode detailed
  python -m src.main --input "paper.pdf" --length-mode custom --custom-words 5000
  python -m src.main --setup
        """,
    )

    input_group = parser.add_mutually_exclusive_group(required=True)
    input_group.add_argument(
        "--input", "-i", type=str,
        help="Path to a single PDF paper",
    )
    input_group.add_argument(
        "--batch", "-b", type=str,
        help="Path to directory containing PDF papers (batch mode)",
    )
    input_group.add_argument(
        "--setup", action="store_true",
        help="Configure or reconfigure API key",
    )

    parser.add_argument(
        "--output", "-o", type=str, default=None,
        help="Output path for the reading note .docx (single paper mode only)",
    )
    parser.add_argument(
        "--no-report", action="store_true",
        help="Skip generating the group meeting report",
    )
    parser.add_argument(
        "--no-images", action="store_true",
        help="Skip image extraction and classification",
    )
    parser.add_argument(
        "--provider", type=str, default=None,
        choices=["deepseek", "anthropic", "openai", "custom"],
        help="LLM provider (default: from .env LLM_PROVIDER, or deepseek)",
    )
    parser.add_argument(
        "--model", type=str, default=None,
        help="Model name (default: from .env LLM_MODEL, or provider default)",
    )
    parser.add_argument(
        "--reader", type=str, default="",
        help="Reader name to fill in the reading note",
    )
    parser.add_argument(
        "--length-mode",
        type=str,
        default=None,
        choices=["compact", "standard", "detailed", "custom"],
        help=(
            "Reading note length: compact=1200-2500, "
            "standard=2500-4500, detailed=4500-9000, custom=use --custom-words"
        ),
    )
    parser.add_argument(
        "--custom-words",
        type=int,
        default=None,
        help="Custom reading note target words, clamped to 1200-9000.",
    )
    parser.add_argument(
        "--verbose", "-v", action="store_true",
        help="Enable verbose logging",
    )
    parser.add_argument(
        "--dry-run", action="store_true",
        help="Extract text and images only, skip LLM calls",
    )

    return parser


def _build_reading_note_summary(extraction) -> str:
    """Build a text summary of the reading note for figure placement context.

    Constructs a lightweight preview of what the reading note will contain,
    so the LLM can match figure captions to reading note sections.
    """
    parts = []

    # Title
    title = extraction.get("title", "") or extraction.title or ""
    if title:
        parts.append(f"标题：{title}")

    # Structure parts
    structure = extraction.get("structure_parts", [])
    if isinstance(structure, list):
        for sp in structure:
            if isinstance(sp, dict):
                label = sp.get("label", "")
                sp_title = sp.get("title", "")
                parts.append(f"[{label}] {sp_title}")
                subs = sp.get("subsections", [])
                if isinstance(subs, list):
                    for sub in subs[:5]:  # Top 5 subsections
                        parts.append(f"  {sub}")
            elif isinstance(sp, str):
                parts.append(sp)

    # Figure anchors from extraction
    anchors = extraction.get("figure_anchors", [])
    if isinstance(anchors, list) and anchors:
        parts.append("\n插图锚点：")
        for a in anchors:
            parts.append(f"  - {a}")

    # Key labels that serve as natural anchors — include MORE text
    parts.append("\n内容摘要（以下各段落首句可用作插图锚点）：")
    label_fields = [
        ("数据来源与处理", "data_processing"),
        ("指标体系", "indicator_system"),
        ("研究框架", "research_framework"),
        ("技术路线", "technical_route"),
        ("模型构建", "model_construction"),
        ("数据分析", "data_analysis"),
        ("结果分析", "results_analysis"),
        ("核心结论", "core_conclusions"),
        ("理论贡献", "theoretical_contributions"),
        ("实践贡献", "practical_contributions"),
        ("政策建议", "policy_suggestions"),
        ("研究局限", "limitations"),
        ("未来展望", "future_outlook"),
    ]
    for label, field in label_fields:
        content = extraction.get(field, "")
        if content and str(content).strip() and "未在论文中明确提及" not in str(content):
            # Include up to 200 chars so LLM can match anchor text
            text = str(content).strip()
            parts.append(f"  [{label}] {text[:200]}")

    # Include structure part titles and first content lines as anchors
    if isinstance(structure, list):
        parts.append("\n可用的段落锚点文本：")
        for sp in structure:
            if isinstance(sp, dict):
                sp_title = sp.get("title", "")
                if sp_title:
                    parts.append(f"  - {sp_title}")
                subs = sp.get("subsections", [])
                if isinstance(subs, list):
                    for sub in subs[:4]:
                        # Extract the first ~20 chars as a potential anchor
                        sub_str = str(sub).strip()
                        if sub_str:
                            parts.append(f"    • {sub_str[:80]}")

    return "\n".join(parts)


def _extract_paper_sections(full_text: str) -> list[str]:
    """Extract section headings from paper text for structure context."""
    import re
    sections = []
    # Match common section heading patterns
    heading_patterns = [
        re.compile(r'^#+\s+(.+)$', re.MULTILINE),              # Markdown headings
        re.compile(r'^\d+[\.\s]+\s*([A-Z][A-Za-z\s\-]{3,60})\s*$', re.MULTILINE),  # "1. Introduction"
        re.compile(r'^([A-Z][A-Z\s\-]{3,60})\s*$', re.MULTILINE),  # ALL CAPS lines
    ]
    for pat in heading_patterns:
        for m in pat.finditer(full_text):
            try:
                section = m.group(1).strip()
                if section and len(section) < 80 and section not in sections:
                    sections.append(section)
                if len(sections) >= 15:
                    break
            except IndexError:
                continue
        if sections:
            break
    return sections


# ==========================================================================
# Structure headings validator
# ==========================================================================

_GENERIC_TITLES = {
    "研究背景", "研究方法", "结果分析", "结论讨论", "研究方案",
    "数据分析", "讨论与结论", "引言", "文献综述", "研究结果",
    "结论与建议", "研究内容", "研究设计", "数据与方法", "结果与讨论",
    "实证分析", "结论与展望", "研究结论", "研究不足与展望",
}


def validate_structure_headings(extraction) -> tuple[bool, str | None]:
    """Validate that 三、文章结构 has proper content-driven sub-headings.

    Checks:
      1. At least 3 structure parts present
      2. Each part has a non-empty title
      3. Each title is 4-20 chars
      4. Title is not a generic/template placeholder
      5. Each part has at least 1 subsection

    Returns (is_valid, error_message).
    """
    parts = extraction.get("structure_parts", [])
    if not isinstance(parts, list):
        return False, "structure_parts 不是列表"

    if len(parts) < 3:
        return False, f"结构部分不足：需要≥3，实际{len(parts)}"

    for i, part in enumerate(parts):
        if not isinstance(part, dict):
            return False, f"第{i+1}部分不是有效对象"

        title = (part.get("title") or "").strip()
        if not title:
            return False, f"第{i+1}部分缺少小标题"

        # Clean up common artifacts
        title_clean = title.strip(" ：:，。.、（）()《》\"\"''")
        if len(title_clean) < 4:
            return False, f"第{i+1}部分小标题过短：\"{title_clean}\"（需≥4字）"
        if len(title_clean) > 25:
            return False, f"第{i+1}部分小标题过长：\"{title_clean}\"（需≤25字）"

        # Check against generic titles
        if title_clean in _GENERIC_TITLES:
            return False, f"第{i+1}部分小标题过于模板化：\"{title_clean}\""

        # Must have subsections
        subs = part.get("subsections", [])
        if not isinstance(subs, list) or len(subs) < 1:
            return False, f"第{i+1}部分缺少子条目"

    return True, None


def _repair_structure_headings(
    client,
    extraction,
    paper_text: str,
) -> dict | None:
    """Auto-repair structure_parts using LLM when validation fails.

    Sends a focused repair prompt asking the LLM to re-generate only
    the structure_parts field with proper content-driven titles.
    Returns the repaired structure_parts list, or None on failure.
    """
    repair_prompt = f"""你正在修复一份论文阅读笔记的"三、文章结构"部分。

## 论文原文片段

{paper_text[:5000]}

## 当前有问题的结构

当前提取的 structure_parts 缺少有效的小标题或使用了模板化泛称。

## 要求

1. 输出 4 个 part（第一部分 ~ 第四部分），每个 part 必须有：
   - label: "第一部分" / "第二部分" / "第三部分" / "第四部分"
   - title: 根据论文内容自拟的小标题（6-18个汉字，体现论文主题）
   - summary: 内容概括（80-120字）
   - subsections: 2-5条编号子项

2. 小标题禁止使用：研究背景、研究方法、结果分析、结论讨论、研究方案、
   数据分析、讨论与结论、引言、文献综述、研究结果

3. 小标题必须根据论文原文内容生成。如果原文是英文论文，翻译并概括
   英文原标题。如果是中文论文，可精简原文章节标题。

4. 输出 VALID JSON，仅包含 structure_parts 数组：

```json
{{
  "structure_parts": [
    {{
      "label": "第一部分",
      "title": "自拟小标题",
      "summary": "内容概括",
      "subsections": ["1. xxx", "2. xxx"]
    }}
  ]
}}
```
"""
    try:
        raw = client.chat(
            messages=[{"role": "user", "content": repair_prompt}],
            system_prompt="You are an academic paper structure analyst. Output valid JSON only.",
            temperature=0.3,
            max_tokens=3000,
        )
        from src.llm.client import parse_extraction_json
        data = parse_extraction_json(raw)
        repaired = data.get("structure_parts", [])
        if isinstance(repaired, list) and len(repaired) >= 3:
            return repaired
    except Exception as e:
        print(f"[repair] Structure headings repair failed: {e}")

    return None


def process_single_paper(
    pdf_path: str,
    output_path: str | None = None,
    skip_report: bool = False,
    skip_images: bool = False,
    provider: str | None = None,
    model: str | None = None,
    reader_name: str = "",
    verbose: bool = False,
    dry_run: bool = False,
    progress_callback: Callable[[int, str], None] | None = None,
) -> dict:
    """Process a single PDF paper through the complete pipeline.

    Returns a dict with result information including extraction data for batch summary.
    """
    # Resolve provider from arg or .env
    cfg = get_provider_config(provider)
    provider = cfg["provider"]
    model = model or cfg["model"]
    has_vision = cfg["has_vision"]

    pdf_path = Path(pdf_path)
    if not pdf_path.exists():
        print(f"[error] PDF not found: {pdf_path}")
        return {"success": False, "error": "PDF not found", "path": str(pdf_path)}

    paper_stem = get_paper_stem(str(pdf_path))
    print(f"\n{'='*60}")
    print(f"[paper-note-agent] Processing: {pdf_path.name}")
    print(f"{'='*60}")

    # --- Step 1: Extract PDF text ---
    if progress_callback:
        progress_callback(1, "正在提取 PDF 文本…")
    print("[1/6] Extracting text from PDF...", end=" ", flush=True)
    from src.pdf.extractor import extract_pdf_text

    paper_text = extract_pdf_text(str(pdf_path))

    if paper_text.error:
        print(f"\n[error] PDF extraction failed: {paper_text.error}")
        return {"success": False, "error": paper_text.error, "path": str(pdf_path)}

    print(f"{paper_text.page_count} pages, {paper_text.char_count} characters")

    if paper_text.char_count < 100:
        print("[warning] Very little extractable text. The PDF may be a scanned document.")

    # Prepare text for LLM
    full_text = remove_references_section(paper_text.full_text)
    lang = detect_paper_language(full_text)
    print(f"[info] Detected language: {'Chinese' if lang == 'zh' else 'English'}")

    truncated_text = truncate_for_context(full_text, MAX_TEXT_CHARS)

    # --- Step 2: Extract images ---
    images = []
    if not skip_images:
        if progress_callback:
            progress_callback(2, "正在提取图片…")
        print("[2/6] Extracting images from PDF...", end=" ", flush=True)
        from src.config import ensure_output_dir
        from src.pdf.image_extractor import extract_images

        out_dir = ensure_output_dir(paper_stem)
        img_dir = out_dir / "images"

        images = extract_images(str(pdf_path), str(img_dir))
        print(f"{len(images)} images extracted")
    else:
        print("[2/6] Skipping image extraction (--no-images)")

    if dry_run:
        print("[dry-run] Stopping after text/image extraction.")
        return {"success": True, "dry_run": True, "images": len(images)}

    # Initialize placement plan (may stay empty if --no-images)
    placement_plan: dict | None = None

    # --- Step 3: LLM Structured Extraction ---
    if progress_callback:
        progress_callback(3, "正在调用 DeepSeek 解析论文…")
    print("[3/6] Extracting structured information via LLM...", end=" ", flush=True)
    from src.llm.client import LLMClient, extract_structured_info
    from src.llm.prompts import EXTRACTION_SYSTEM_PROMPT

    try:
        client = LLMClient(provider=provider, model=model)
        extraction = extract_structured_info(
            client=client,
            paper_text=truncated_text,
            system_prompt=EXTRACTION_SYSTEM_PROMPT,
        )
        print("done")
    except Exception as e:
        print(f"\n[error] LLM extraction failed: {e}")
        return {"success": False, "error": str(e), "path": str(pdf_path)}

    # --- Step 3b: Validate & repair structure headings ---
    valid, err_msg = validate_structure_headings(extraction)
    if not valid:
        print(f"[warn] Structure headings invalid: {err_msg}")
        print("[info] Attempting auto-repair via LLM...", end=" ", flush=True)
        repaired = _repair_structure_headings(client, extraction, truncated_text)
        if repaired:
            # Replace structure_parts in extraction
            extraction._data["structure_parts"] = repaired
            ok, _ = validate_structure_headings(extraction)
            if ok:
                print("repaired successfully")
            else:
                print("repair applied but still not ideal — continuing")
        else:
            print("repair failed — continuing with original structure")


    # --- Step 3c: Reading-note length audit & repair ---
    try:
        from src.llm.wordcount_control import (
            should_adjust_extraction,
            estimate_reading_note_chars,
            build_length_repair_prompt,
        )
        need_adjust, action, current_chars, low_chars, high_chars = should_adjust_extraction(extraction)
        print(
            f"[info] Estimated reading-note length: {current_chars} chars "
            f"(target range {low_chars}-{high_chars})"
        )
        if need_adjust:
            label = "expanding" if action == "expand" else "compressing"
            print(f"[info] Length outside target range; {label} reading-note fields...", end=" ", flush=True)
            repair_prompt = build_length_repair_prompt(extraction, truncated_text, action, current_chars)
            raw = client.chat(
                messages=[{"role": "user", "content": repair_prompt}],
                system_prompt="你是论文阅读笔记字数修正助手。只输出完整有效 JSON，不输出解释。",
                temperature=0.25,
                max_tokens=20000,
            )
            from src.llm.client import parse_extraction_json, StructuredExtractionResult
            repaired_data = parse_extraction_json(raw)
            extraction = StructuredExtractionResult(repaired_data)
            repaired_chars = estimate_reading_note_chars(extraction)
            print(f"done ({current_chars} -> {repaired_chars} chars)")
    except Exception as e:
        print(f"[warn] Length audit/repair skipped: {e}")

    # --- Step 4: Build and filter figure candidates ---
    # Placement is intentionally deferred until AFTER the final reading-note
    # paragraphs exist.  The model must select figures from what the note
    # actually says, not from a pre-generation outline.
    placement_plan = None
    figure_candidates = []
    if not skip_images and images:
        if progress_callback:
            progress_callback(4, "正在筛选可插入图片…")
        print(f"[4/6] Building valid figure candidate pool ({len(images)} images)...")
        from src.docx.figure_placer import build_candidates, filter_candidates

        candidates = build_candidates(images)
        keep, reject = filter_candidates(candidates, references_page=9999)
        figure_candidates = keep
        print(
            f"[info] Figure pool: {len(keep)} valid candidates, "
            f"{len(reject)} rejected"
        )
        for rejected in reject[:5]:
            print(f"  - {rejected.figure_id}: {rejected.reject_reason}")
    elif skip_images:
        print("[4/6] Skipping figure extraction/placement (--no-images)")

    # --- Step 5: Fill reading note template ---
    if progress_callback:
        progress_callback(5, "正在生成阅读笔记 Word…")
    print("[5/6] Filling reading note template...", end=" ", flush=True)

    from src.docx.template_handler import TemplateHandler
    from src.docx.content_filler import fill_reading_note

    if output_path:
        note_output = Path(output_path)
    else:
        note_output = OUTPUT_DIR / safe_filename(paper_stem) / f"阅读笔记_{safe_filename(paper_stem)}.docx"

    handler = TemplateHandler(TEMPLATE_FILE)
    doc = handler.clone_and_clear(str(note_output))
    doc = fill_reading_note(doc, extraction, reader_name=reader_name)

    # --- Select figures from the FINAL generated reading note ---
    # No fixed number is targeted.  DeepSeek chooses content-supporting figures,
    # then code validates real anchors, semantic fit and redundancy.
    actual_inserted = 0
    if figure_candidates and not skip_images:
        from src.docx.figure_placer import (
            extract_note_anchors,
            build_figure_placement_prompt,
            finalize_content_driven_plan,
            execute_placement_plan,
        )
        from src.llm.prompts import FIGURE_PLACEMENT_SYSTEM_PROMPT

        note_anchors = extract_note_anchors(doc)
        reading_note_text = "\n".join(
            paragraph.text.strip()
            for paragraph in doc.paragraphs
            if paragraph.text.strip()
        )
        placement_prompt = build_figure_placement_prompt(
            reading_note_text=reading_note_text,
            candidates=figure_candidates,
            paper_sections=_extract_paper_sections(paper_text.full_text),
            reading_note_anchors=note_anchors,
        )

        print(
            f"[info] Selecting figures from {len(note_anchors)} real note anchors...",
            end=" ",
            flush=True,
        )
        raw_plan = client.figure_placement_chat(
            user_prompt=placement_prompt,
            system_prompt=FIGURE_PLACEMENT_SYSTEM_PROMPT,
        )
        if raw_plan:
            print(
                f"DeepSeek proposed "
                f"{len(raw_plan.get('selected_figures', []))} figure(s)"
            )
        else:
            print("DeepSeek plan unavailable; using conservative semantic fallback")

        placement_plan = finalize_content_driven_plan(
            doc=doc,
            plan=raw_plan,
            candidates=figure_candidates,
        )
        selected = placement_plan.get("selected_figures", [])
        print(f"[info] Final content-driven selection: {len(selected)} figure(s)")
        for item in selected:
            print(
                f"  ✓ {item.get('figure_no', '?')} → "
                f"{item.get('target_section', '')} / "
                f"{item.get('anchor_id', '')} "
                f"(score={item.get('semantic_score', 0):.2f})"
            )

        if selected:
            candidate_map = {candidate.figure_id: candidate for candidate in figure_candidates}
            doc, actual_inserted = execute_placement_plan(
                doc, placement_plan, candidate_map=candidate_map
            )
        else:
            print("[info] No figure directly supports the generated note; inserting none")

    # Remove truly empty template slots after all content and images are in
    # place, then run self-check on the actual final paragraph structure.
    from src.docx.content_filler import remove_empty_paragraphs
    doc = remove_empty_paragraphs(doc)

    from src.docx.self_check import self_check_and_fix
    doc = self_check_and_fix(doc)

    # --- Restore heading texts and fix fonts ---
    handler.restore_headings(doc)

    from docx.shared import Pt
    from docx.oxml.ns import qn
    for para in doc.paragraphs:
        sid = para.style.style_id
        if sid in {"1", "2", "3"}:  # Heading styles
            for run in para.runs:
                if run.text.strip():
                    # Keep Chinese headings in 黑体 while rendering Latin letters
                    # and numbers in Times New Roman.
                    run.font.name = 'Times New Roman'
                    run.bold = True
                    if sid == "1":
                        run.font.size = Pt(16) if para == doc.paragraphs[0] else Pt(14)
                    else:
                        run.font.size = Pt(14)
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
                    run._element.rPr.rFonts.set(qn('w:ascii'), 'Times New Roman')
                    run._element.rPr.rFonts.set(qn('w:hAnsi'), 'Times New Roman')
                    run._element.rPr.rFonts.set(qn('w:cs'), 'Times New Roman')

    doc.save(str(note_output))
    print(f"done → {note_output}")

    # --- Step 6: Generate group meeting report ---
    report_output = None
    if not skip_report:
        if progress_callback:
            progress_callback(6, "正在生成组会汇报…")
        print("[6/6] Generating group meeting report...", end=" ", flush=True)
        from src.docx.report_builder import build_group_meeting_report

        report_output = (
            OUTPUT_DIR / safe_filename(paper_stem) /
            f"组会汇报_{safe_filename(paper_stem)}.docx"
        )
        build_group_meeting_report(
            extraction,
            template_path=TEMPLATE_FILE,
            output_path=str(report_output),
        )
        print(f"done → {report_output}")
    else:
        print("[6/6] Skipping group meeting report (--no-report)")

    # Summary
    print(f"\n{'─'*60}")
    print("Output saved:")
    print(f"  阅读笔记: {note_output}")
    if report_output:
        print(f"  组会汇报: {report_output}")
    if actual_inserted > 0:
        print(f"  Images:   {actual_inserted} figures inserted")
    print(f"{'─'*60}")

    return {
        "success": True,
        "extraction": extraction,
        "note_path": str(note_output),
        "report_path": str(report_output) if report_output else None,
        "image_count": actual_inserted,
    }


def process_batch(
    papers_dir: str,
    skip_report: bool = False,
    skip_images: bool = False,
    provider: str | None = None,
    model: str | None = None,
    reader_name: str = "",
    verbose: bool = False,
) -> list[dict]:
    """Process all PDFs in a directory and generate batch summary xlsx."""
    pdf_paths = list_pdfs(papers_dir)

    if not pdf_paths:
        print(f"[error] No PDF files found in: {papers_dir}")
        return []

    print(f"\n[paper-note-agent] Batch mode: {len(pdf_paths)} papers found\n")

    results = []
    extractions_for_xlsx = []

    for i, pdf_path in enumerate(pdf_paths, 1):
        print(f"\n{'#'*60}")
        print(f"# Paper {i}/{len(pdf_paths)}")
        print(f"{'#'*60}")

        try:
            result = process_single_paper(
                pdf_path=str(pdf_path),
                skip_report=skip_report,
                skip_images=skip_images,
                provider=provider,
                model=model,
                reader_name=reader_name,
                verbose=verbose,
            )
            results.append(result)

            if result.get("success") and result.get("extraction"):
                from src.batch.xlsx_writer import extraction_to_row_dict
                row = extraction_to_row_dict(result["extraction"])
                row["pdf_path"] = str(pdf_path)
                extractions_for_xlsx.append(row)

        except Exception as e:
            print(f"[error] Failed to process {pdf_path.name}: {e}")
            results.append({
                "success": False,
                "error": str(e),
                "path": str(pdf_path),
            })

    # Generate summary xlsx
    if extractions_for_xlsx:
        from src.batch.xlsx_writer import create_summary_xlsx
        xlsx_path = OUTPUT_DIR / "文献总表.xlsx"
        create_summary_xlsx(extractions_for_xlsx, str(xlsx_path))

    # Batch summary
    succeeded = [r for r in results if r.get("success")]
    failed = [r for r in results if not r.get("success")]
    print(f"\n{'='*60}")
    print(f"Batch Complete: {len(succeeded)}/{len(results)} succeeded")
    if failed:
        print(f"Failed papers:")
        for f in failed:
            print(f"  - {Path(f.get('path', 'unknown')).name}: {f.get('error', 'unknown error')}")
    print(f"{'='*60}")

    return results


def cmd_setup(provider: str | None = None):
    """Handle --setup: configure API key interactively."""
    if provider is None:
        provider = os.getenv("LLM_PROVIDER", "deepseek")
    print("[paper-note-agent] API Key Setup")
    print(f"[paper-note-agent] Provider: {provider}")

    from src.config import prompt_for_api_key
    prompt_for_api_key(provider)
    print("[paper-note-agent] Setup complete. You can now process papers.")


def main():
    parser = build_parser()
    args = parser.parse_args()

    from src.llm.wordcount_control import apply_wordcount_env, enable_wordcount_control
    apply_wordcount_env(args.length_mode, args.custom_words)
    enable_wordcount_control()

    # Handle --setup
    if args.setup:
        cmd_setup(args.provider)
        return

    # Determine mode
    if args.input:
        # Single paper mode
        result = process_single_paper(
            pdf_path=args.input,
            output_path=args.output,
            skip_report=args.no_report,
            skip_images=args.no_images,
            provider=args.provider,
            model=args.model,
            reader_name=args.reader,
            verbose=args.verbose,
            dry_run=args.dry_run,
        )
        if not result.get("success"):
            sys.exit(1)

    elif args.batch:
        # Batch mode
        results = process_batch(
            papers_dir=args.batch,
            skip_report=args.no_report,
            skip_images=args.no_images,
            provider=args.provider,
            model=args.model,
            reader_name=args.reader,
            verbose=args.verbose,
        )
        if not results or all(not r.get("success") for r in results):
            sys.exit(1)


if __name__ == "__main__":
    main()
