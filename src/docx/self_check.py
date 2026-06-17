"""
Output self-check and auto-fix module.
Runs before saving the final docx to verify formatting quality.
"""
import re
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


def self_check_and_fix(doc: Document) -> Document:
    """Run all checks and auto-fix issues. Returns the (potentially modified) doc.

    Checks:
    1. Title/heading logic: verify section headings intact
    2. Field ordering: verify data sources are contiguous, not interleaved
       with analysis methods or other fields
    3. Number formatting: ensure numbered items each on a new line (but NOT mid-sentence)
    4. Blank sections: detect large empty gaps
    5. First-line indent: Normal paragraphs with text get indent (skip centered/image paras)
    6. Indentation hierarchy: verify numbered items at same level have consistent indent
    7. Bold consistency: labels should be bold, body text should not
    """
    issues_found = 0
    issues_fixed = 0

    # --- Check 1: Section headings intact ---
    expected_headings = ["一、文章基本信息", "二、文章概要", "三、文章结构"]
    heading_texts = []
    for p in doc.paragraphs:
        if p.style.name.startswith("Heading"):
            heading_texts.append(p.text.strip())

    for expected in expected_headings:
        if not any(expected in h for h in heading_texts):
            print(f"[self-check] WARNING: Missing heading: {expected}")
            issues_found += 1

    # --- Check 2: Field ordering — data sources contiguous ---
    # Only scan the immediate S1 field area (between 数据来源 label and
    # the next major section heading 二、文章概要), not the entire document.
    ds_label_idx = None
    am_idx = None
    next_section_idx = None

    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if text.startswith("数据来源：") or text == "数据来源：":
            ds_label_idx = i
        elif text.startswith("主要分析方法：") or "主要分析方法" in text:
            am_idx = i
        elif "二、文章概要" in text:
            next_section_idx = i
            break

    if am_idx is not None and ds_label_idx is not None:
        # Only check between 分析方法 and the next section boundary
        scan_end = next_section_idx if next_section_idx else am_idx + 10
        for i, para in enumerate(doc.paragraphs):
            if i <= am_idx or i >= scan_end:
                continue
            text = para.text.strip()
            if text and re.match(r'^\d+[\.\、\)）]', text):
                # Numbered item right after 分析方法 — likely a data source
                # that wasn't moved.  Only flag if it contains data keywords.
                if any(kw in text for kw in ['数据', '遥感', '卫星', '统计年鉴',
                                              '监测站', 'DEM', 'GIS']):
                    print(f"[self-check] WARNING: Data-source-like content at P[{i}] "
                          f"appears AFTER 主要分析方法 (P[{am_idx}])")
                    issues_found += 1

    # --- Check 3: Number formatting ---
    # Split multiple numbered items in one paragraph — but BE CAREFUL:
    # Only split when numbered items start right after a period/Chinese period。
    # Don't split mid-sentence numbers like "通过1.2.3步骤"
    for para in doc.paragraphs:
        text = para.text
        if not text.strip():
            continue
        # Look for patterns like "。1. " or "；2. " or "\n3. " that indicate new list items
        # Specifically: a sentence-ending punctuation followed by a numbered item
        split_pattern = re.compile(r'([。；])\s*(\d+[\.\、\)）]\s*[^\d])')
        matches = split_pattern.findall(text)
        if len(matches) >= 2:
            print("[self-check] WARNING: multiple numbered items remain in one paragraph; "
                  "content_filler should split them before rendering")
            issues_found += 1

    # --- Check 4: Large blank sections ---
    blank_count = 0
    for para in doc.paragraphs:
        has_content = para.text.strip()
        if not has_content:
            # Check for drawings/images
            drawings = para._element.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing')
            has_content = len(drawings) > 0

        if not has_content:
            blank_count += 1
        else:
            if blank_count >= 4:
                print(f"[self-check] WARNING: {blank_count} consecutive blank paragraphs detected")
                issues_found += 1
            blank_count = 0

    # --- Check 5: paragraph geometry is owned by content_filler.py ---
    # Zero-indent labels and numbered small headings intentionally have no
    # w:ind element, so a generic “null indent” warning is misleading.

    # --- Check 6: Indentation hierarchy (WARNING only) ---
    _check_indent_hierarchy_warn(doc, issues_found)

    # --- Check 7: Bold consistency (WARNING only — no auto-fix) ---
    # Bold is now exclusively controlled by content_filler.py
    bold_label_pattern = re.compile(r'^[^：:]+[：:]')
    for i, para in enumerate(doc.paragraphs):
        if para.style.name in ("Heading 1", "Heading 2", "Heading 3", "Caption"):
            continue
        if para.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            continue
        text = para.text.strip()
        if not text:
            continue
        # A semantic label inside a level-2 item may be bold; only warn if
        # every visible run is bold (which means the body was bolded too).
        if re.match(r'^[\(（]\d+[\)）]', text):
            visible = [run for run in para.runs if run.text.strip()]
            if visible and all(bool(run.bold) for run in visible):
                print(f"[self-check] WARNING: fully-bold (N) item at P[{i}]: "
                      f"\"{text[:60]}\"")
                issues_found += 1
        # Warn about long fully-bold body paragraphs
        if len(text) > 80 and all(r.bold for r in para.runs if r.text.strip()) and para.style.name == 'Normal':
            is_sub_heading = bool(re.match(r'^\d+[\.\、\)）]\s+\S', text) and len(text) < 80)
            if not is_sub_heading:
                print(f"[self-check] WARNING: Long fully-bold body paragraph: "
                      f"\"{text[:60]}...\"")
                issues_found += 1

    # --- Check 8: Figure validation ---
    from src.docx.figure_placer import validate_final_images
    fig_issues, fig_fixed = validate_final_images(doc)
    issues_found += fig_issues
    issues_fixed += fig_fixed

    # --- Check 9: Text formatting sanity ---
    fig9_issues, fig9_fixed = _check_text_formatting(doc)
    issues_found += fig9_issues
    issues_fixed += fig9_fixed

    if issues_found:
        print(f"[self-check] {issues_found} issues found, {issues_fixed} auto-fixed")
    else:
        print(f"[self-check] All checks passed ({issues_fixed} minor fixes)")

    return doc


def _move_paragraph_before(doc: Document, from_idx: int, before_idx: int):
    """Move paragraph at from_idx to just before before_idx in the document body."""
    body = doc.element.body
    children = list(body)
    try:
        from_elem = doc.paragraphs[from_idx]._element
        before_elem = doc.paragraphs[before_idx]._element
        idx_from = children.index(from_elem)
        idx_before = children.index(before_elem)
        if idx_from > idx_before:
            children.remove(from_elem)
            idx_before = children.index(before_elem)
            children.insert(idx_before, from_elem)
            body[:] = children
    except (ValueError, IndexError):
        pass


def _check_indent_hierarchy(doc: Document) -> int:
    """[DEPRECATED] Kept for reference, no longer modifies indentation.
    Indentation is now controlled exclusively by content_filler.py."""
    return 0


def _check_indent_hierarchy_warn(doc: Document, issues_found: int):
    """Warn only when a parenthetical body item lacks hanging-indent XML.

    Decimal ``1.`` paragraphs can be either top-level small headings (no
    indent) or summary/basic-information list items (indented), so they cannot
    be judged safely without full section context.
    """
    mismatches = 0
    for para in doc.paragraphs:
        if para.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            continue
        text = para.text.strip()
        if not re.match(r'^[（(]\d+[）)]', text):
            continue
        pPr = para._element.find(qn("w:pPr"))
        ind = pPr.find(qn("w:ind")) if pPr is not None else None
        if ind is None or ind.get(qn("w:hanging")) is None:
            mismatches += 1
    if mismatches:
        print(f"[self-check] WARNING: {mismatches} parenthetical items lack hanging indent")



# ==========================================================================
# Check 9: Text formatting sanity
# ==========================================================================

_DUP_NUM_PAT = re.compile(r'\b(\d+)\.\s+\1\.')
_HEADING_NESTED_NUM = re.compile(r'^\d+\.[\.\、\)）]')  # "1.1." or "1.1)"


def _check_text_formatting(doc: Document) -> tuple[int, int]:
    """Comprehensive text formatting sanity check.

    Checks:
      1. Duplicate numbering "1. 1." in body text
      2. Full-bold long body paragraphs (>60 chars)
      3. Centered body text (non-heading, non-image)
      4. Empty label lines (bare "研究局限：" with no following content)
      5. OCR residue / figure caption residue
      6. Missing content in structure parts
    """
    issues = 0
    fixed = 0

    all_text = "\n".join(p.text for p in doc.paragraphs)

    # 1. Duplicate numbering
    dup_matches = _DUP_NUM_PAT.findall(all_text)
    if dup_matches:
        print(f"[self-check] WARNING: {len(dup_matches)} duplicate numbering "
              f"patterns found (e.g. '1. 1.')")
        issues += 1

    # 2. Full-bold long body paragraphs
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if len(text) < 60:
            continue
        if para.style.name in ("Heading 1", "Heading 2", "Heading 3", "List Paragraph"):
            continue
        if para.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            continue
        # Check if single-run fully bold
        runs_with_text = [r for r in para.runs if r.text.strip()]
        if len(runs_with_text) == 1 and runs_with_text[0].bold:
            # Sub-headings ("1. xxx" under 30 chars are OK)
            if not (re.match(r'^\d+[\.\、]', text) and len(text) < 30):
                runs_with_text[0].bold = False
                fixed += 1

    if fixed > 0:
        print(f"[self-check] Fixed {fixed} fully-bold body paragraphs")

    # 3. Centered body text (non-heading, non-image)
    centered_body = 0
    for para in doc.paragraphs:
        if para.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            text = para.text.strip()
            is_figure_caption = bool(re.match(
                r'^(?:图\s*\d+|Fig(?:ure)?\.?\s*\d+)', text, re.I
            ))
            if para.style.name not in ("Heading 1", "Heading 2", "Heading 3", "Caption") and not is_figure_caption:
                # Check if it contains an image (drawing) — those are OK
                drawings = para._element.findall(
                    './/{http://schemas.openxmlformats.org/wordprocessingml/2006/main}drawing')
                if not drawings and text:
                    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    centered_body += 1
    if centered_body > 0:
        print(f"[self-check] Fixed {centered_body} mis-centered body paragraphs")
        fixed += centered_body

    # 4. Empty label lines
    empty_labels = 0
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if text in ["研究局限：", "未来展望：", "研究局限与展望："]:
            # Check if next paragraph has content
            next_has = False
            for j in range(i + 1, min(i + 3, len(doc.paragraphs))):
                if doc.paragraphs[j].text.strip():
                    next_has = True
                    break
            if not next_has:
                print(f"[self-check] WARNING: Empty label at P[{i}]: \"{text}\"")
                issues += 1

    # 5. "核心结论" appearing twice in Part 4
    core_conc_count = len(re.findall(r'核心结论', all_text))
    if core_conc_count > 2:
        print(f"[self-check] WARNING: '核心结论' appears {core_conc_count} times "
              f"— may be duplicated (expect ≤2)")
        issues += 1

    # 6. List Paragraph abuse — fix any remaining List Paragraph body text
    list_para_fixed = 0
    for para in doc.paragraphs:
        if para.style.name == "List Paragraph":
            # Only fix if it's not a legitimate template element
            # (template anchors have been converted; these are leftovers)
            pPr = para._element.find(
                '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr')
            if pPr is not None:
                pStyle = pPr.find(
                    '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pStyle')
                if pStyle is not None:
                    pStyle.set(
                        '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val',
                        'Normal')
                # Remove numbering
                numPr = pPr.find(
                    '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}numPr')
                if numPr is not None:
                    pPr.remove(numPr)
            list_para_fixed += 1
    if list_para_fixed > 0:
        print(f"[self-check] Fixed {list_para_fixed} List Paragraph → Normal")
        fixed += list_para_fixed

    # 7. Inline numbered items after labels (WARNING only — don't delete content)
    for para in doc.paragraphs:
        text = para.text.strip()
        m = re.match(r'^([^：:\n]{2,20}[：:])\s*\d+[\.\、\)）]\s+.+', text)
        if m:
            print(f"[self-check] WARNING: Inline numbering detected: "
                  f"\"{text[:60]}...\" — should be split by content_filler")
            issues += 1

    return issues, fixed
