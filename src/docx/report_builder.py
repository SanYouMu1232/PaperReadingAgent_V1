"""
Group meeting report builder.
Generates a condensed 2-3 page A4 Word document from extracted paper data.
Structure: NO 研究启发 section (removed per user requirement).

Formatting policy:
- Chinese body text uses 宋体, section headings use 黑体.
- Latin letters and numbers use Times New Roman via explicit OOXML rFonts.
- Bullets are written as plain manual numbering, not Word auto lists.
"""
from datetime import date
from pathlib import Path
import re

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


FONT_BODY = "宋体"
FONT_HEADING = "黑体"
FONT_LATIN = "Times New Roman"
SIZE_BODY = Pt(11)
SIZE_TITLE = Pt(15)
SIZE_SUBTITLE = Pt(10)
SIZE_HEADING = Pt(13)


def build_group_meeting_report(
    extraction,
    template_path: str | Path,
    output_path: str | Path,
) -> Document:
    """Generate a group meeting report from extraction data.

    The report is a condensed version (2-3 A4 pages) suitable for
    oral presentation in a 5-8 minute slot.

    Structure:
    一、论文基本信息
    二、大白话解释论文
    三、研究思路
    四、核心研究发现（3-5条）
    五、创新点
    六、存在不足
    (NO 七、对本人研究的启发 — removed per user request)

    Args:
        extraction: StructuredExtractionResult with paper data.
        template_path: Path to the reading note template (kept for API compatibility).
        output_path: Output path for the report .docx.

    Returns:
        The generated Document.
    """
    doc = Document()
    _setup_document_defaults(doc)

    today = date.today().strftime("%Y/%m/%d")

    # Title
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_para.paragraph_format.space_after = Pt(4)
    title_run = title_para.add_run(f"组会汇报：{_get_display_title(extraction) or '学术论文'}")
    _set_run_font(title_run, chinese_font=FONT_HEADING, size=SIZE_TITLE, bold=True)

    # Subtitle (date)
    sub_para = doc.add_paragraph()
    sub_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_para.paragraph_format.space_after = Pt(10)
    sub_run = sub_para.add_run(f"汇报日期：{today}")
    _set_run_font(sub_run, chinese_font=FONT_BODY, size=SIZE_SUBTITLE, bold=False)

    # 一、论文基本信息
    add_section_heading(doc, "一、论文基本信息", first=True)
    info_items = [
        ("论文标题", _get_display_title(extraction)),
        ("作者", extraction.authors or ""),
        ("期刊", extraction.journal_name or ""),
    ]
    for label, content in info_items:
        if content:
            _add_label_paragraph(doc, label, content)

    # 二、大白话解释论文
    add_section_heading(doc, "二、大白话解释论文")
    plain_explanation = (
        extraction.get("plain_language_explanation", "")
        or extraction.get("one_sentence_summary", "")
        or extraction.main_content
        or ""
    )
    if plain_explanation:
        _add_body_paragraph(doc, _clean_plain_text(plain_explanation), first_line_indent=True)

    # 三、研究思路
    add_section_heading(doc, "三、研究思路")
    approach = extraction.get("research_approach", "") or extraction.research_methods or ""
    if approach:
        _add_body_paragraph(doc, _clean_plain_text(approach), first_line_indent=True)

    # 四、核心研究发现
    add_section_heading(doc, "四、核心研究发现")
    findings = extraction.get("core_findings_3to5", "")
    if isinstance(findings, list):
        findings = "\n".join(findings)
    if not findings:
        findings = extraction.research_findings or ""
    _add_numbered_items(doc, findings)

    # 五、创新点
    add_section_heading(doc, "五、创新点")
    innovations = extraction.get("innovations", "")
    if isinstance(innovations, list):
        innovations = "\n".join(innovations)
    if not innovations:
        innovations = "未在论文中明确提及"
    _add_numbered_items(doc, innovations)

    # 六、存在不足
    add_section_heading(doc, "六、存在不足")
    weaknesses = extraction.get("weaknesses", "")
    if isinstance(weaknesses, list):
        weaknesses = "\n".join(weaknesses)
    if not weaknesses:
        weaknesses = extraction.limitations or "未在论文中明确提及"
    _add_numbered_items(doc, weaknesses)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return doc


def _get_display_title(extraction) -> str:
    """Return the visible paper title.

    For English papers, the extraction prompt requires ``title`` to be the
    Chinese translated title.  ``title_cn`` is also supported.  The original
    English title is not used in visible output because only journal names and
    author names should remain in English.
    """
    try:
        title_cn = extraction.get("title_cn", "")
    except Exception:
        title_cn = ""
    return (title_cn or getattr(extraction, "title", "") or "").strip()


def _setup_document_defaults(doc: Document):
    """Apply stable page and font defaults for the report."""
    for section in doc.sections:
        section.top_margin = Cm(2.3)
        section.bottom_margin = Cm(2.3)
        section.left_margin = Cm(2.8)
        section.right_margin = Cm(2.8)

    style = doc.styles["Normal"]
    style.font.name = FONT_LATIN
    style.font.size = SIZE_BODY
    style.paragraph_format.space_after = Pt(4)
    style.paragraph_format.line_spacing = 1.35
    _set_style_fonts(style, east_asia=FONT_BODY, latin=FONT_LATIN)


def _set_style_fonts(style, east_asia: str, latin: str):
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), east_asia)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    rFonts.set(qn("w:cs"), latin)


def _set_run_font(run, *, chinese_font: str = FONT_BODY, size=SIZE_BODY, bold: bool = False):
    """Set CJK and Latin fonts explicitly on a run.

    Word stores East Asian and ASCII/HAnsi fonts separately.  Setting only
    ``run.font.name`` is insufficient for mixed Chinese + English/numeric text.
    """
    run.font.name = FONT_LATIN
    run.font.size = size
    run.bold = bool(bold)
    run.italic = False
    run.underline = False
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), chinese_font)
    rFonts.set(qn("w:ascii"), FONT_LATIN)
    rFonts.set(qn("w:hAnsi"), FONT_LATIN)
    rFonts.set(qn("w:cs"), FONT_LATIN)


def _strip_auto_numbering(para):
    pPr = para._element.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        para._element.insert(0, pPr)
    numPr = pPr.find(qn("w:numPr"))
    if numPr is not None:
        pPr.remove(numPr)


def add_section_heading(doc: Document, text: str, *, first: bool = False):
    """Add a section heading with consistent formatting."""
    p = doc.add_paragraph()
    _strip_auto_numbering(p)
    p.paragraph_format.space_before = Pt(4 if first else 10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.2
    run = p.add_run(text)
    _set_run_font(run, chinese_font=FONT_HEADING, size=SIZE_HEADING, bold=True)
    return p


def _add_label_paragraph(doc: Document, label: str, content: str):
    p = doc.add_paragraph()
    _strip_auto_numbering(p)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.35
    label_run = p.add_run(f"{label}：")
    _set_run_font(label_run, chinese_font=FONT_BODY, size=SIZE_BODY, bold=True)
    body_run = p.add_run(_clean_plain_text(content))
    _set_run_font(body_run, chinese_font=FONT_BODY, size=SIZE_BODY, bold=False)
    return p


def _add_body_paragraph(doc: Document, text: str, *, first_line_indent: bool = False):
    p = doc.add_paragraph()
    _strip_auto_numbering(p)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.35
    if first_line_indent:
        p.paragraph_format.first_line_indent = Pt(22)
    run = p.add_run(text)
    _set_run_font(run, chinese_font=FONT_BODY, size=SIZE_BODY, bold=False)
    return p


def _add_numbered_items(doc: Document, items):
    """Add manual numbered list items.  Avoid Word's auto List Bullet style."""
    lines = _split_items(items)
    if not lines:
        lines = ["未在论文中明确提及"]
    for idx, line in enumerate(lines, 1):
        p = doc.add_paragraph()
        _strip_auto_numbering(p)
        p.paragraph_format.left_indent = Pt(22)
        p.paragraph_format.first_line_indent = Pt(-22)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.3
        run = p.add_run(f"{idx}. {line}")
        _set_run_font(run, chinese_font=FONT_BODY, size=SIZE_BODY, bold=False)


def _split_items(value) -> list[str]:
    if isinstance(value, list):
        raw_lines = value
    else:
        raw_lines = str(value or "").splitlines()
    lines: list[str] = []
    for raw in raw_lines:
        line = _clean_plain_text(str(raw))
        if not line:
            continue
        # Remove common bullets and existing top-level numbering; the renderer
        # re-numbers items sequentially for a consistent meeting-report format.
        line = re.sub(r"^\s*[-•·●]\s*", "", line)
        line = re.sub(r"^\s*\d+[\.、]\s*", "", line)
        line = re.sub(r"^\s*[（(]\d+[）)]\s*", "", line)
        if line:
            lines.append(line)
    return lines


def _clean_plain_text(text: str) -> str:
    text = str(text or "").replace("\r", "\n")
    text = re.sub(r"\s*\n\s*", " ", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()
