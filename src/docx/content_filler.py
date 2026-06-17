"""
Content filler — fills structured extraction into cloned template.
Formatting aligned with updated 阅读笔记模板.docx (96 paragraphs, 4-part structure).

Key fixes:
  - Data sources: multi-paragraph numbered list (like affiliations)
  - BOLD only labels/headings, body text NOT bold
  - Article structure: 4 sequential parts with numbered sub-headings
  - No more separate S4/S5 sections (merged into structure parts)
  - Proper line-break handling
"""
import re
from datetime import date
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH

FONT_BODY = '黑体'
FONT_LATIN = 'Times New Roman'
SIZE_BODY = Pt(10)
INDENT_BODY = Pt(24)
SIZE_LIST_HEADING = Pt(12)

# Paragraph indices for the UPDATED template (96 paragraphs)
FIELD_INDEX = {
    "paper_title": 0,
    "reader_name": 2, "reading_date": 3,
    "journal_name": 4, "journal_intro": 5,
    "impact_factor_c": 6, "impact_factor_z": 7,
    "authors": 8, "affiliations_label": 9,
    "affiliations_1": 10, "affiliations_2": 11, "affiliations_3": 12,
    "keywords": 13, "data_sources_label": 14,
    "analysis_methods": 16,
    "main_content": 20, "research_background": 21,
    "research_significance": 22, "research_methods_label": 23,
    "research_findings_label": 29,
}

# Structure parts: 4 anchors (List Paragraph style) with content ranges
# P[34]="第一部分", P[41]="第二部分", P[60]="第三部分", P[78]="第四部分"
STRUCT_ANCHORS = [34, 41, 60, 78]
STRUCT_STARTS  = [35, 42, 61, 79]
STRUCT_ENDS    = [40, 59, 77, 95]

EXPECTED_PARAGRAPH_COUNT = 96
# Use style_id for robustness (1=Heading1, 2=Heading2, 3=Heading3)
PROTECTED_IDS = {"1", "2", "3"}


def validate_template(doc):
    actual = len(doc.paragraphs)
    if actual != EXPECTED_PARAGRAPH_COUNT:
        print(f"[filler] Warning: {actual} paragraphs, expected {EXPECTED_PARAGRAPH_COUNT}")
    return True


def _set_format(run, bold=False):
    """Set font and explicit bold on a run.

    Uses run.bold = bool(bold) which produces <w:b w:val="1"/> or <w:b w:val="0"/>.
    This ensures an EXPLICIT non-bold that overrides paragraph-level bold inheritance.
    """
    # Word stores CJK and Latin fonts separately.  Keep the template's
    # Chinese face for East Asian text, but force ASCII/Latin/numbers to
    # Times New Roman for stricter academic formatting.
    run.font.name = FONT_LATIN
    run.font.size = SIZE_BODY
    run.bold = bool(bold)
    run.italic = False
    run.underline = False
    run.font.color.rgb = RGBColor(0x23, 0x1F, 0x20)
    try:
        run.font.highlight_color = None
    except Exception:
        pass
    rpr = run._r.get_or_add_rPr()
    rFonts = rpr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rpr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), FONT_BODY)
    rFonts.set(qn('w:ascii'), FONT_LATIN)
    rFonts.set(qn('w:hAnsi'), FONT_LATIN)
    rFonts.set(qn('w:cs'), FONT_LATIN)


def strip_paragraph_numbering(para):
    """Remove Word auto-numbering (w:numPr) from a paragraph.

    Must be called before writing to any non-Heading paragraph to prevent
    template-inherited auto-numbering from interfering with plain-text numbering.
    """
    pPr = para._element.find(qn('w:pPr'))
    if pPr is None:
        pPr = OxmlElement('w:pPr')
        para._element.insert(0, pPr)
    numPr = pPr.find(qn('w:numPr'))
    if numPr is not None:
        pPr.remove(numPr)
    # Also ensure Normal style
    pStyle = pPr.find(qn('w:pStyle'))
    if pStyle is None:
        pStyle = OxmlElement('w:pStyle')
        pPr.append(pStyle)
    pStyle.set(qn('w:val'), 'Normal')


def _indent(para):
    para.paragraph_format.first_line_indent = INDENT_BODY


def _set_style_to_normal(para):
    """Force a paragraph to use Normal style (not List Paragraph or auto-numbered).

    Modifies the w:pPr/w:pStyle element directly to avoid python-docx
    style resolution issues.
    """
    pPr = para._element.find(qn('w:pPr'))
    if pPr is None:
        pPr = OxmlElement('w:pPr')
        para._element.insert(0, pPr)
    pStyle = pPr.find(qn('w:pStyle'))
    if pStyle is None:
        pStyle = OxmlElement('w:pStyle')
        pPr.append(pStyle)
    pStyle.set(qn('w:val'), 'Normal')
    # Remove any numbering properties
    numPr = pPr.find(qn('w:numPr'))
    if numPr is not None:
        pPr.remove(numPr)


def _write(para, text, bold=False):
    """Write text to paragraph's first run, clearing other runs.

    Enforces LEFT alignment and Normal style for all non-heading paragraphs.
    """
    # Force Normal style + strip auto-numbering
    if para.style.style_id not in {"1", "2", "3"}:
        strip_paragraph_numbering(para)
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if para.runs:
        para.runs[0].text = text
        _set_format(para.runs[0], bold=bold)
        for r in para.runs[1:]:
            r.text = ""
    elif text:
        r = para.add_run(text)
        _set_format(r, bold=bold)


def _write_label(para, label, content, bold_label=True):
    """Write label (bold) + content (NOT bold) as separate runs.

    Enforces LEFT alignment and strips auto-numbering.
    """
    if para.style.style_id not in {"1", "2", "3"}:
        strip_paragraph_numbering(para)
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    while len(para.runs) < 2:
        para.add_run("")
    para.runs[0].text = label or ""
    _set_format(para.runs[0], bold=bold_label)
    para.runs[1].text = content or ""
    _set_format(para.runs[1], bold=False)
    for r in para.runs[2:]:
        r.text = ""


def _write_label_split(para, text: str):
    """Write text where "Label：content" is split into bold-label + non-bold-content runs.

    Example: "理论贡献：首次在全球尺度上整合..." becomes:
      [BOLD] 理论贡献： [NON-BOLD] 首次在全球尺度上整合...
    """
    colon = text.find('：')
    if colon == -1:
        colon = text.find(':')

    if colon >= 2 and colon <= 25:
        label = text[:colon + 1]
        content = text[colon + 1:].strip()
        _write_label(para, label, content, bold_label=True)
    else:
        # No clear split — write as plain non-bold
        _write(para, text, bold=False)


def _write_label_content(para, label, content):
    """Alias: bold label + non-bold content."""
    _write_label(para, label, content, bold_label=True)


def _clear(para):
    for r in para.runs:
        r.text = ""


def _move_paragraphs_before(ref_para, paragraphs):
    """Move paragraphs immediately before *ref_para* while preserving order.

    Paragraph objects remain valid even when other paragraphs have been moved or
    inserted; numeric indices do not.
    """
    for para in paragraphs:
        if para is None or para is ref_para:
            continue
        ref_para._element.addprevious(para._element)


def _insert_empty_paragraph_before(ref_para) -> "Paragraph":
    """Insert an empty paragraph immediately before *ref_para*."""
    from docx.text.paragraph import Paragraph
    new_p = OxmlElement('w:p')
    ref_para._element.addprevious(new_p)
    return Paragraph(new_p, ref_para._parent)

def _insert_empty_paragraph_after(ref_para) -> "Paragraph":
    """Insert an empty paragraph after ref_para. Returns a real Paragraph object."""
    from docx.text.paragraph import Paragraph
    new_p = OxmlElement('w:p')
    ref_para._element.addnext(new_p)
    return Paragraph(new_p, ref_para._parent)


def _insert_paragraph_after(doc: Document, after_idx: int, text: str = "", bold: bool = False):
    """[DEPRECATED] Legacy stub — use _insert_empty_paragraph_after + write_paragraph_with_bold."""
    ref_para = doc.paragraphs[after_idx]
    new_para = _insert_empty_paragraph_after(ref_para)
    if text:
        role = detect_paragraph_role(text)
        write_paragraph_with_bold(new_para, text, role)
    return new_para


# ====================================================================
# Numbering & structure normalization
# ====================================================================

# Labels that trigger "(1)(2)(3)" conversion for subsequent numbered lines
_NESTED_CONVERT_TRIGGERS = [
    "研究核心结论", "核心结论", "理论与实践贡献", "理论贡献",
    "实践贡献", "政策建议", "实践建议", "研究局限", "未来展望",
    "研究局限与展望", "数据分析", "结果分析", "模型构建",
    "技术路线", "指标体系", "研究框架", "数据来源与处理",
    "研究发现", "针对性政策建议",
]

# Duplicate numbering fix: "1. 1. xxx" → "1. xxx"
_DUP_NUM_RE = re.compile(r'^(\s*)(\d+)\.\s+(\d+)\.\s*')
# Numbered-heading pattern
_NUM_HEADING_RE = re.compile(r'^\s*(\d+)[\.\、\)）]\s*')
# Parenthetical item pattern
_PAREN_ITEM_RE = re.compile(r'^[\(（]\d+[\)）]')


def normalize_note_structure(text: str) -> str:
    """Comprehensive normalization of reading note numbering and structure.

    Rules:
      1. Fix duplicate numbering: "1. 1. xxx" → "1. xxx"
      2. Rename bare labels to numbered sub-headings
      3. Merge orphan labels into "(N)label：" format
      4. Under trigger labels, convert "N. xxx" → "（N）xxx"
    """
    lines = text.split('\n')
    result: list[str] = []
    in_nested = False
    bare_queue: list[str] = []  # Collect bare labels for merging

    def _flush_bare():
        nonlocal bare_queue
        for k, lbl in enumerate(bare_queue, 1):
            result.append(f"（{k}）{lbl}")
        bare_queue = []

    for line in lines:
        stripped = line.strip()
        leading = line[:len(line) - len(stripped)]

        # Rule 1: Fix duplicate numbering
        fixed = _DUP_NUM_RE.sub(r'\1\3. ', stripped)

        # Rule 2: Rename bare labels → numbered sub-headings
        if fixed == "核心结论：" or (fixed.startswith("核心结论：") and len(fixed) < 30):
            in_nested = True
            fixed = fixed.replace("核心结论：", "1. 研究核心结论：", 1)
        elif fixed == "政策建议：" or (fixed.startswith("政策建议：") and len(fixed) < 30):
            in_nested = True
            fixed = fixed.replace("政策建议：", "3. 针对性政策建议：", 1)
        elif fixed == "理论贡献：" or (fixed.startswith("理论贡献：") and len(fixed) < 40):
            bare_queue.append(fixed)
            continue
        elif fixed == "实践贡献：" or (fixed.startswith("实践贡献：") and len(fixed) < 40):
            bare_queue.append(fixed)
            continue
        elif fixed == "研究局限：" or (fixed.startswith("研究局限：") and len(fixed) < 30):
            bare_queue.append(fixed)
            continue
        elif fixed == "未来展望：" or (fixed.startswith("未来展望：") and len(fixed) < 30):
            bare_queue.append(fixed)
            continue
        else:
            if bare_queue and not fixed.startswith("（"):
                _flush_bare()
                in_nested = True

        # Detect trigger labels and convert numbered body items while inside
        # a nested section.  The old branch required both m_head and not m_head.
        m_head = _NUM_HEADING_RE.match(fixed)
        if m_head:
            heading_body = fixed[m_head.end():]
            is_trigger = any(heading_body.startswith(l) for l in _NESTED_CONVERT_TRIGGERS)
            if is_trigger:
                _flush_bare()
                in_nested = True
            elif in_nested:
                fixed = f"（{m_head.group(1)}）{heading_body}"
                m_head = None
            else:
                in_nested = False
        else:
            is_bare = any(
                fixed.startswith(l + "：") or fixed == (l + "：")
                for l in _NESTED_CONVERT_TRIGGERS
            )
            if is_bare:
                _flush_bare()
                in_nested = True
                result.append(leading + fixed)
                continue

        result.append(leading + fixed)

    _flush_bare()
    return '\n'.join(result)


def _split_inline_numbered_items(text: str) -> str:
    """Split "Label：1. xxx" patterns into separate lines.

    Detects labels followed by numbered items on the same line and splits them.
    Example: "研究局限：1. data limitation" →
             "研究局限：\n（1）data limitation"
    """
    # Pattern: Label followed by "N. " on the same line
    m = re.match(r'^([^：:\n]{2,20}[：:])\s*(\d+)[\.\、\)）]\s*(.+)', text)
    if m:
        label = m.group(1)
        num = m.group(2)
        rest = m.group(3)
        return f"{label}\n（{num}）{rest}"
    return text


def _convert_body_numbering(text: str) -> str:
    """Convert "1. xxx" to "（1）xxx" for body-content items."""
    text = text.strip()
    if _PAREN_ITEM_RE.match(text):
        return text
    m = _NUM_HEADING_RE.match(text)
    if m:
        num = m.group(1)
        rest = text[m.end():]
        return f"（{num}）{rest}"
    return text


# ====================================================================
# Paragraph role detection & style application
# ====================================================================

# Roles that get full-bold
_FULL_BOLD_ROLES = {"main_heading", "part_heading", "level1_subheading"}
# Roles that get NO bold
_NO_BOLD_ROLES = {
    "body", "level2_item", "plain_numbered_item",
    "summary_numbered_item", "bullet_item",
}
# Roles that may get label-bold (only the "Label：" prefix, body not bold)
_LABEL_BOLD_ROLES = {"body", "level2_item", "label_paragraph", "summary_label"}

# Known summary labels — only the prefix before ：gets bold
_SUMMARY_LABELS = [
    "理论贡献", "实践贡献", "数据来源与处理", "研究框架", "技术路线",
    "模型构建", "结果分析", "政策建议", "研究局限", "未来展望",
    "核心结论", "指标体系", "数据分析", "研究发现", "研究意义",
    "研究背景", "主要内容", "数据来源", "主要分析方法",
]

# Paragraph geometry per role.  Numbering is plain text; Word auto-numbering
# is never used.  List items use a true hanging indent so wrapped lines align
# with the content text instead of jumping back to the page margin.
_ROLE_GEOMETRY = {
    "main_heading":          (Pt(0),  Pt(0)),
    "part_heading":          (Pt(0),  Pt(0)),
    "level1_subheading":     (Pt(0),  Pt(0)),
    # The first visible character begins 24pt from the margin, while wrapped
    # lines begin at 42pt, aligning with the text after the number marker.
    "level2_item":           (Pt(42), Pt(-18)),
    "plain_numbered_item":   (Pt(42), Pt(-18)),
    # Section 2 labels must be flush left.
    "summary_label":         (Pt(0),  Pt(0)),
    # Section 2 numbered method/finding items start two Chinese characters in.
    "summary_numbered_item": (Pt(42), Pt(-18)),
    "label_paragraph":       (Pt(0),  Pt(24)),
    "body":                  (Pt(0),  Pt(24)),
    "bullet_item":           (Pt(42), Pt(-18)),
}


def detect_paragraph_role(text: str, in_list_context: bool = False) -> str:
    """Detect the paragraph role from text and the caller's list context."""
    text = text.strip()

    if re.match(r'^[一二三四五六七八九十]+、', text):
        return "main_heading"
    if re.match(r'^(?:■\s*)?第[一二三四五六七八九十]+部分', text):
        return "part_heading"
    if re.match(r'^[\(（]\d+[\)）]', text):
        return "level2_item"

    if re.match(r'^\d+[\.、\)）]', text):
        if in_list_context:
            return "plain_numbered_item"
        return "level1_subheading"

    if re.match(r'^[-•·]\s', text):
        return "bullet_item"

    colon_pos = -1
    for c in ['：', ':']:
        pos = text.find(c)
        if pos != -1 and (colon_pos == -1 or pos < colon_pos):
            colon_pos = pos
    if 2 <= colon_pos <= 22:
        prefix = text[:colon_pos]
        if any(prefix == lbl for lbl in _SUMMARY_LABELS):
            if colon_pos == len(text) - 1:
                return "level1_subheading"
            return "label_paragraph"
        if re.match(r'^[^：:\n]{2,20}[：:]', text):
            return "label_paragraph"

    return "body"


_INDENT_ATTR_NAMES = (
    "left", "leftChars", "right", "rightChars",
    "firstLine", "firstLineChars", "hanging", "hangingChars",
    "start", "startChars", "end", "endChars",
)


def _clear_all_indent_attributes(para):
    """Remove every OOXML indentation attribute from a paragraph.

    python-docx only updates twip-based attributes such as ``w:left`` and
    ``w:hanging``.  The template also contains character-based attributes such
    as ``w:firstLineChars=200``.  If those remain, Word/WPS may give them
    precedence and reverse the intended hanging indent: the first line moves
    right while continuation lines move left.  Remove all mutually exclusive
    attributes before setting the one canonical twip-based geometry.
    """
    pPr = para._element.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        return
    for name in _INDENT_ATTR_NAMES:
        ind.attrib.pop(qn(f"w:{name}"), None)
    if not ind.attrib:
        pPr.remove(ind)


def _set_indent_twips(para, left, first, right=Pt(0)):
    """Set indentation using only twip-based OOXML attributes.

    ``first`` > 0 creates a first-line indent; ``first`` < 0 creates a hanging
    indent.  The function never writes both ``w:firstLine`` and ``w:hanging``.
    """
    _clear_all_indent_attributes(para)
    pPr = para._element.get_or_add_pPr()
    ind = OxmlElement("w:ind")

    left_twips = int(round(left.pt * 20))
    right_twips = int(round(right.pt * 20))
    first_twips = int(round(first.pt * 20))

    if left_twips:
        ind.set(qn("w:left"), str(left_twips))
    if right_twips:
        ind.set(qn("w:right"), str(right_twips))
    if first_twips > 0:
        ind.set(qn("w:firstLine"), str(first_twips))
    elif first_twips < 0:
        ind.set(qn("w:hanging"), str(abs(first_twips)))

    if ind.attrib:
        pPr.append(ind)


def apply_paragraph_style(para, role: str):
    """Apply deterministic alignment and indentation for one paragraph role.

    Important: do not use ``paragraph_format.first_line_indent`` here.  It does
    not clear template-level ``*Chars`` attributes, which is the root cause of
    the visibly reversed/misaligned numbering in Word and WPS.
    """
    if para.style.style_id not in {"1", "2", "3"}:
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    left, first = _ROLE_GEOMETRY.get(role, (Pt(0), Pt(24)))
    _set_indent_twips(para, left=left, first=first, right=Pt(0))


def write_paragraph_with_bold(para, text: str, role: str):
    """Write one paragraph with controlled bold scope and indentation."""
    text = text.strip()

    if para.style.style_id not in {"1", "2", "3"}:
        strip_paragraph_numbering(para)
    apply_paragraph_style(para, role)

    for r in para.runs:
        r.text = ""

    if role in ("main_heading", "part_heading"):
        _write(para, text, bold=True)
        apply_paragraph_style(para, role)
        return

    if role == "level1_subheading":
        # "1. 小标题：正文" -> bold prefix only; bare heading -> full bold.
        m = re.match(r'^(\d+[\.、\)）]\s*[^：:\n]{1,40}[：:])\s*(.*)$', text)
        if m and m.group(2).strip():
            _write_label(para, m.group(1), m.group(2).strip(), bold_label=True)
        else:
            _write(para, text, bold=True)
        apply_paragraph_style(para, role)
        return

    if role == "summary_numbered_item":
        # Section-2 numbered items are body entries, not subheadings.
        # Keep the full line non-bold and use the dedicated two-character indent.
        _write(para, text, bold=False)
        apply_paragraph_style(para, role)
        return

    if role == "level2_item":
        # Number remains normal.  Only a semantic label such as 理论贡献： is bold.
        m = re.match(r'^(（\d+）|\(\d+\))\s*([^：:\n]{2,20}[：:])\s*(.*)$', text)
        if m:
            if para.runs:
                para.runs[0].text = m.group(1)
                _set_format(para.runs[0], bold=False)
            else:
                number_run = para.add_run(m.group(1))
                _set_format(number_run, bold=False)
            label_run = para.add_run(m.group(2))
            _set_format(label_run, bold=True)
            if m.group(3):
                body_run = para.add_run(m.group(3))
                _set_format(body_run, bold=False)
        else:
            _write(para, text, bold=False)
        apply_paragraph_style(para, role)
        return

    if role == "label_paragraph":
        colon_pos = -1
        for c in ['：', ':']:
            pos = text.find(c)
            if pos != -1 and (colon_pos == -1 or pos < colon_pos):
                colon_pos = pos
        if 2 <= colon_pos <= 22 and colon_pos < len(text) - 1:
            _write_label(para, text[:colon_pos + 1], text[colon_pos + 1:].strip(), bold_label=True)
            apply_paragraph_style(para, role)
            return

    _write(para, text, bold=False)
    apply_paragraph_style(para, role)


def _detect_item_level(text: str) -> tuple:
    """Legacy wrapper — delegates to detect_paragraph_role.

    Returns (level, is_bold, has_label_split) for backward compatibility.
    """
    role = detect_paragraph_role(text)
    if role == "level2_item":
        return (2, False, False)
    if role == "level1_subheading":
        return (1, True, False)
    if role == "label_paragraph":
        return (0, True, True)
    if role == "plain_numbered_item":
        return (0, False, False)
    if role in ("main_heading", "part_heading"):
        return (1, True, False)
    return (0, False, False)



def _merge_numbered_clauses(text: str) -> str:
    """Merge numbered lines into one clean Chinese sentence.

    Used for Part 4 limitations / future outlook.  It strips any LLM numbering
    (``1.``, ``（1）`` etc.), removes duplicated sentence-ending punctuation,
    joins clauses with ``；``, and appends one final ``。``.
    """
    raw = str(text or "").strip()
    if not raw:
        return ""

    parts = [line.strip() for line in raw.splitlines() if line.strip()]
    if len(parts) == 1:
        split_parts = re.split(
            r'(?=\s*(?:\d+[\.、\)）]\s*|[（(]\d+[）)]\s*))',
            parts[0],
        )
        split_parts = [p.strip() for p in split_parts if p.strip()]
        if len(split_parts) > 1:
            parts = split_parts

    cleaned: list[str] = []
    for part in parts:
        part = re.sub(r'^\s*\d+[\.、\)）]\s*', '', part).strip()
        part = re.sub(r'^\s*[（(]\d+[）)]\s*', '', part).strip()
        part = part.strip(' ；;。.,，、')
        if part:
            cleaned.append(part)

    if not cleaned:
        return ""
    return "；".join(cleaned) + "。"

def _build_part4_items(data: dict) -> list[str]:
    """Build Part 4 content items directly from LLM fields.

    Produces the fixed structure:
      1. 研究核心结论：
      （1）...
      （2）...
      2. 理论与实践贡献：
      （1）理论贡献：...
      （2）实践贡献：...
      3. 针对性政策建议：
      （1）...
      4. 研究局限与未来展望：
      （1）研究局限：...
      （2）未来展望：...
    """
    items: list[str] = []

    # 1. 研究核心结论
    cc = data.get("core_conclusions", "").strip()
    if cc and "未在论文中明确提及" not in cc:
        items.append("1. 研究核心结论：")
        for line in cc.split('\n'):
            line = line.strip()
            if line:
                items.append(_convert_body_numbering(line))

    # 2. 理论与实践贡献
    tc = data.get("theoretical_contributions", "").strip()
    pc = data.get("practical_contributions", "").strip()
    has_tc = tc and "未在论文中明确提及" not in tc
    has_pc = pc and "未在论文中明确提及" not in pc
    if has_tc or has_pc:
        items.append("2. 理论与实践贡献：")
        if has_tc:
            content = tc.split('\n')[0].strip() if '\n' in tc else tc
            items.append(f"（1）理论贡献：{content}")
        if has_pc:
            content = pc.split('\n')[0].strip() if '\n' in pc else pc
            items.append(f"（2）实践贡献：{content}")

    # 3. 针对性政策建议
    ps = data.get("policy_suggestions", "").strip()
    if ps and "未在论文中明确提及" not in ps and "未明确提及" not in ps:
        items.append("3. 针对性政策建议：")
        for line in ps.split('\n'):
            line = line.strip()
            if line:
                items.append(_convert_body_numbering(line))

    # 4. 研究局限与未来展望
    lim = data.get("limitations", "").strip()
    fo = data.get("future_outlook", "").strip()
    has_lim = lim and "未在论文中明确提及" not in lim and "未明确提及" not in lim
    has_fo = fo and "未在论文中明确提及" not in fo and "未明确提及" not in fo
    if has_lim or has_fo:
        items.append("4. 研究局限与未来展望：")
        if has_lim:
            lim_content = _merge_numbered_clauses(lim)
            if lim_content:
                items.append(f"（1）研究局限：{lim_content}")
        if has_fo:
            fo_content = _merge_numbered_clauses(fo)
            if fo_content:
                items.append(f"（2）未来展望：{fo_content}")

    return items


# ====================================================================

def _clean_subsection_number(text: str) -> tuple[int | None, str, str]:
    """Parse ``1. 小标题：正文`` into ``(number, title, body)``.

    The subsection title remains fully content-driven.  This helper only
    separates the title from its explanation so Word can render them as two
    paragraph roles instead of one bold line.
    """
    text = " ".join(str(text).strip().split())
    m = re.match(r'^(\d+)[\.、\)）]\s*(.*)$', text)
    number = int(m.group(1)) if m else None
    rest = m.group(2).strip() if m else text

    colon_pos = -1
    for c in ("：", ":"):
        pos = rest.find(c)
        if pos != -1 and (colon_pos == -1 or pos < colon_pos):
            colon_pos = pos

    if colon_pos >= 0:
        title = rest[:colon_pos].strip()
        body = rest[colon_pos + 1:].strip()
    else:
        title = rest.strip()
        body = ""
    return number, title, body


def _append_heading_body(
    items: list[str], number: int, title: str, body: str = ""
) -> None:
    """Append a standalone numbered subheading followed by body paragraphs."""
    title = str(title or "").strip().rstrip("：:")
    if not title:
        return

    items.append(f"{number}. {title}：")
    body = str(body or "").strip()
    if not body:
        return

    chunks = [c.strip() for c in body.split("\n") if c.strip()]
    if len(chunks) == 1:
        inline = re.split(r'(?=（\d+）|\(\d+\))', chunks[0])
        inline = [c.strip() for c in inline if c.strip()]
        if len(inline) > 1 and all(
            re.match(r'^[（(]\d+[）)]', c) for c in inline
        ):
            chunks = inline
    items.extend(chunks)


def _build_part_items(
    subsections,
    summary: str = "",
    extras: list[tuple[str, str]] | None = None,
) -> list[str]:
    """Build Parts 1-3 using the same heading/body hierarchy as Part 4.

    Output shape:
      1. 动态小标题：
      正文解释……
      2. 动态小标题：
      正文解释……

    ``extras`` are additional extracted fields such as research framework or
    result analysis.  They become normal numbered small headings rather than
    unnumbered labels mixed into the body.
    """
    items: list[str] = []
    next_number = 1
    existing_titles: list[str] = []

    if isinstance(subsections, list):
        for raw in subsections:
            if isinstance(raw, dict):
                title = raw.get("title", "")
                body = raw.get("body", raw.get("content", ""))
                explicit = raw.get("number")
                try:
                    number = int(explicit) if explicit else next_number
                except Exception:
                    number = next_number
            else:
                parsed_no, title, body = _clean_subsection_number(str(raw))
                number = parsed_no or next_number

            _append_heading_body(items, number, title, body)
            existing_titles.append(str(title))
            next_number = max(next_number, number + 1)

    if not items and summary:
        _append_heading_body(items, 1, "内容概述", summary)
        existing_titles.append("内容概述")
        next_number = 2

    existing_text = " ".join(existing_titles)
    for title, body in extras or []:
        body = str(body or "").strip()
        if not body or "未在论文中明确提及" in body:
            continue
        if title in existing_text:
            continue
        _append_heading_body(items, next_number, title, body)
        next_number += 1

    return items


def _normalize_decimal_numbered_lines(raw: str) -> list[str]:
    """Return a clean sequential ``1. 2. 3.`` list.

    The LLM may omit a number, repeat a number, or mix ``1、`` / ``1）``.
    Word formatting must not depend on that output.  The renderer therefore
    strips any existing decimal marker and writes a fresh sequential marker.
    """
    lines = [line.strip() for line in str(raw or "").split("\n") if line.strip()]
    normalized: list[str] = []
    for index, line in enumerate(lines, start=1):
        body = re.sub(r'^\s*\d+[\.、）)]\s*', '', line).strip()
        body = re.sub(r'^\s*[（(]\d+[）)]\s*', '', body).strip()
        if body:
            normalized.append(f"{index}. {body}")
    return normalized


def _get_display_title(extraction) -> str:
    """Return the visible paper title for Chinese notes/reports.

    Prompts ask the LLM to put the Chinese translated title in ``title`` for
    English papers.  ``title_cn`` is accepted as a forward-compatible alias.
    ``original_title`` is intentionally not used for visible output.
    """
    title_cn = ""
    try:
        title_cn = extraction.get("title_cn", "")
    except Exception:
        title_cn = ""
    return (title_cn or getattr(extraction, "title", "") or "").strip()


def fill_reading_note(doc: Document, extraction, reader_name: str = "") -> Document:
    validate_template(doc)
    today = date.today().strftime("%Y/%m/%d")
    idx = FIELD_INDEX

    # Stable paragraph-object references. Numeric indices become unsafe after
    # a paragraph is inserted or moved.
    analysis_methods_para = doc.paragraphs[FIELD_INDEX["analysis_methods"]]
    data_source_paras = [doc.paragraphs[15], doc.paragraphs[17], doc.paragraphs[18]]
    pending_extra_data_sources: list[str] = []

    # --- S0: Title (P[0], Heading 1) ---
    _write(doc.paragraphs[idx["paper_title"]], _get_display_title(extraction))

    # ================================================================
    # S1: 一、文章基本信息 (P[2]–P[18])
    # ================================================================
    _write_label(doc.paragraphs[idx["reader_name"]], "阅读人：", reader_name or "")
    _write_label(doc.paragraphs[idx["reading_date"]], "阅读时间：", today)
    _write_label(doc.paragraphs[idx["journal_name"]], "期刊信息：", extraction.journal_name or "")
    _write_label(doc.paragraphs[idx["journal_intro"]], "期刊介绍：", extraction.journal_intro or "")

    ji = (extraction.journal_intro or "").lower()
    if not any(kw in ji for kw in ['影响因子', 'impact factor']):
        _clear(doc.paragraphs[idx["impact_factor_c"]])
        _clear(doc.paragraphs[idx["impact_factor_z"]])

    _write_label(doc.paragraphs[idx["authors"]], "文章作者：", extraction.authors or "")
    _write_label(doc.paragraphs[idx["affiliations_label"]], "作者单位：", "")

    # --- Affiliations ---
    aff_raw = extraction.affiliations or ""
    aff_lines = [re.sub(r'^[\d]+[\.\、\)）]\s*', '', a.strip())
                 for a in aff_raw.split('\n') if a.strip()]
    aff_lines = list(dict.fromkeys(aff_lines))
    merged = []
    for a in aff_lines:
        if len(a) <= 8 and merged:
            merged[-1] = f"{merged[-1]}，{a}"
        else:
            merged.append(a)
    aff_lines = merged
    for i, slot in enumerate([10, 11, 12]):
        if i < len(aff_lines):
            _write(doc.paragraphs[slot], f"{i+1}. {aff_lines[i]}")
            apply_paragraph_style(doc.paragraphs[slot], "plain_numbered_item")
        else:
            _clear(doc.paragraphs[slot])

    _write_label(doc.paragraphs[idx["keywords"]], "关键词：", extraction.keywords or "")

    # --- Data sources: MULTI-LINE like affiliations ---
    _write_label(doc.paragraphs[idx["data_sources_label"]], "数据来源：", "")
    ds_raw = extraction.data_sources or ""
    ds_lines = [re.sub(r'^[\d]+[\.\、\)）]\s*', '', l.strip())
                for l in ds_raw.split('\n') if l.strip()]
    if not ds_lines and ds_raw.strip():
        ds_lines = [l.strip() for l in re.split(r'[；;]', ds_raw) if l.strip()]

    # Available data source template paragraphs: P[15], P[17], P[18]
    # (P[16] is analysis methods — never use for data sources)
    # CRITICAL: Do NOT insert extra paragraphs (would shift all subsequent
    # FIELD_INDEX references and corrupt headings/content placement).
    ds_slots = [15, 17, 18]
    for j in range(len(ds_slots)):
        pi = ds_slots[j]
        if pi >= len(doc.paragraphs):
            break
        if j < len(ds_lines):
            _write(doc.paragraphs[pi], f"{j+1}. {ds_lines[j]}")
            apply_paragraph_style(doc.paragraphs[pi], "plain_numbered_item")
        else:
            _clear(doc.paragraphs[pi])

    # Defer overflow sources until all fixed-index fields are filled.
    # Inserting here shifts every later index and overwrites heading paragraphs.
    pending_extra_data_sources = ds_lines[len(ds_slots):]

    # Methods
    methods_raw = extraction.analysis_methods or ""
    if '\n' in methods_raw:
        parts = re.split(r'[\n；;]', methods_raw)
        methods_raw = "；".join(p.strip().lstrip('0123456789. )）') for p in parts if p.strip())
    _write_label(analysis_methods_para, "主要分析方法：", methods_raw)

    # ================================================================
    # S2: 二、文章概要 (P[20]–P[32])
    # ================================================================
    for pi, label, field in [
        (idx["main_content"], "主要内容：", extraction.main_content or ""),
        (idx["research_background"], "研究背景：", extraction.research_background or ""),
        (idx["research_significance"], "研究意义：", extraction.research_significance or ""),
    ]:
        _write_label(doc.paragraphs[pi], label, field)
        apply_paragraph_style(doc.paragraphs[pi], "summary_label")

    # 研究方法 (P[23-27]): label flush left; numbered items two chars in.
    _write_label(doc.paragraphs[idx["research_methods_label"]], "研究方法：", "")
    apply_paragraph_style(
        doc.paragraphs[idx["research_methods_label"]], "summary_label"
    )
    m_items = _normalize_decimal_numbered_lines(extraction.research_methods or "")
    m_slots = [24, 25, 26, 27]
    for j in range(len(m_slots)):
        if j < len(m_items):
            write_paragraph_with_bold(
                doc.paragraphs[m_slots[j]],
                m_items[j],
                "summary_numbered_item",
            )
        else:
            _clear(doc.paragraphs[m_slots[j]])
    _clear(doc.paragraphs[28])  # empty separator

    # 研究发现 (P[29-32])
    _write_label(doc.paragraphs[idx["research_findings_label"]], "研究发现：", "")
    apply_paragraph_style(
        doc.paragraphs[idx["research_findings_label"]], "summary_label"
    )
    f_items = _normalize_decimal_numbered_lines(extraction.research_findings or "")
    f_slots = [30, 31, 32]
    for j in range(len(f_slots)):
        if j < len(f_items):
            clean = ' '.join(f_items[j].split('\n'))
            write_paragraph_with_bold(
                doc.paragraphs[f_slots[j]],
                clean,
                "summary_numbered_item",
            )
        else:
            _clear(doc.paragraphs[f_slots[j]])

    # ================================================================
    # S3: 三、文章结构 (P[34]–P[95])
    # 4 annotated parts, each with: List Paragraph heading + Normal content
    # (Section headings restored in main.py after all content + images are in place)
    # ================================================================

    parts = extraction.get("structure_parts", [])
    if not isinstance(parts, list):
        parts = []

    # Collect all S4/S5 data to inject into structure parts
    s4_s5_data = {
        "data_processing": extraction.get("data_processing", ""),
        "indicator_system": extraction.get("indicator_system", ""),
        "research_framework": extraction.get("research_framework", ""),
        "technical_route": extraction.get("technical_route", ""),
        "model_construction": extraction.get("model_construction", ""),
        "data_analysis": extraction.get("data_analysis", ""),
        "results_analysis": extraction.get("results_analysis", ""),
        "core_conclusions": extraction.get("core_conclusions", ""),
        "theoretical_contributions": extraction.get("theoretical_contributions", ""),
        "practical_contributions": extraction.get("practical_contributions", ""),
        "policy_suggestions": extraction.get("policy_suggestions", ""),
        "limitations": extraction.get("limitations", ""),
        "future_outlook": extraction.get("future_outlook", ""),
    }

    # --- Normalize numbering in multi-line fields ---
    for key in ["core_conclusions", "policy_suggestions", "limitations",
                "results_analysis", "data_analysis", "research_findings",
                "theoretical_contributions", "practical_contributions",
                "future_outlook"]:
        val = s4_s5_data.get(key, "")
        if isinstance(val, str) and val.strip():
            # First: split inline "Label：1. xxx" → "Label：\n（1）xxx"
            val = _split_inline_numbered_items(val)
            # Then: normalize numbering hierarchy
            s4_s5_data[key] = normalize_note_structure(val)

    # Write parts in REVERSE (Part 4 → 1) so overflow doesn't break fixed indices
    for pi in reversed(range(len(STRUCT_ANCHORS))):
        anchor = STRUCT_ANCHORS[pi]
        start  = STRUCT_STARTS[pi]
        end    = STRUCT_ENDS[pi]

        if pi < len(parts):
            pd = parts[pi]
            if isinstance(pd, dict):
                label = pd.get("label", f"第{pi+1}部分")
                title = pd.get("title", "")
                summary = pd.get("summary", "")
                subsections = pd.get("subsections", [])
            else:
                label = f"第{pi+1}部分"
                title = str(pd) if pd else ""
                summary = ""
                subsections = []

            # Write anchor heading — strip numbering, bold
            bare_label = re.sub(r'^■\s*', '', str(label)).strip()
            heading_core = f"{bare_label} {title}" if title else bare_label
            heading_text = f"■　{heading_core}"
            anchor_para = doc.paragraphs[anchor]
            strip_paragraph_numbering(anchor_para)
            _write(anchor_para, heading_text, bold=True)
            if anchor_para.runs:
                anchor_para.runs[0].font.size = SIZE_LIST_HEADING

            # --- Build content items ---
            content_items: list[str] = []

            if pi == 3:
                # Part 4: built DIRECTLY from fields (ignore subsections)
                content_items = _build_part4_items(s4_s5_data)
            else:
                # Parts 1-3 use the same hierarchy as Part 4:
                # standalone numbered small heading + following body paragraph.
                # Parts 1-3 are rendered only from content-driven structure_parts.
                # Do NOT inject global fields (data_processing / research_framework /
                # technical_route / model_construction / data_analysis / results_analysis)
                # here; otherwise method/data fields reappear in later analysis parts.
                extras: list[tuple[str, str]] = []

                content_items = _build_part_items(
                    subsections=subsections,
                    summary=summary,
                    extras=extras,
                )


            # Write content items into the paragraph slots with proper hierarchy
            item_idx = 0
            last_filled = start - 1

            for ci in range(start, end + 1):
                if ci >= len(doc.paragraphs):
                    break
                if item_idx < len(content_items):
                    item_text = str(content_items[item_idx])
                    item_text = ' '.join(item_text.split('\n'))

                    # Detect role and write with correct bold/indent
                    role = detect_paragraph_role(item_text)
                    write_paragraph_with_bold(doc.paragraphs[ci], item_text, role)

                    item_idx += 1
                    last_filled = ci
                else:
                    _clear(doc.paragraphs[ci])

            # --- Overflow: insert new paragraphs via proper render pipeline ---
            overflow_count = 0
            while item_idx < len(content_items):
                item_text = str(content_items[item_idx])
                item_text = ' '.join(item_text.split('\n'))
                new_para = _insert_empty_paragraph_after(doc.paragraphs[last_filled + overflow_count])
                role = detect_paragraph_role(item_text)
                write_paragraph_with_bold(new_para, item_text, role)
                overflow_count += 1
                item_idx += 1

            if overflow_count > 0:
                print(f"[content_filler] Part {pi+1}: inserted {overflow_count} "
                      f"overflow paragraph(s) (slots exhausted)")
        else:
            # No data for this part — clear everything
            _clear(doc.paragraphs[anchor])
            for ci in range(start, end + 1):
                if ci < len(doc.paragraphs):
                    _clear(doc.paragraphs[ci])

    # Insert overflow data sources only now, after every fixed-index field and
    # structure slot has been populated.
    extra_paras = []
    for offset, source in enumerate(pending_extra_data_sources, start=4):
        new_para = _insert_empty_paragraph_before(analysis_methods_para)
        write_paragraph_with_bold(new_para, f"{offset}. {source}", "plain_numbered_item")
        extra_paras.append(new_para)

    # Template order is ds1, methods, ds2, ds3. Move all source paragraph
    # objects before methods in a deterministic 1..N order.
    ordered_ds = [p for p in data_source_paras if p.text.strip()] + extra_paras
    _move_paragraphs_before(analysis_methods_para, ordered_ds)

    # NOTE: Empty paragraph removal is deferred to main.py (after images inserted).
    return doc


def _remove_empty_paragraphs(doc: Document):
    """Remove empty Normal paragraphs.
    Preserves Headings (style_id 1/2/3) and paragraphs with content (text or images).
    Call this ONLY at the very end, after all filling and image insertion."""
    for i in range(len(doc.paragraphs) - 1, -1, -1):
        para = doc.paragraphs[i]
        if para.style.style_id in PROTECTED_IDS:
            continue
        has_content = bool(para.text.strip())
        if not has_content:
            drawings = para._element.findall('.//' + qn('w:drawing'))
            if not drawings:
                para._element.getparent().remove(para._element)


def remove_empty_paragraphs(doc: Document) -> Document:
    """Public API: remove empty paragraphs. Call after all content is in place."""
    _remove_empty_paragraphs(doc)
    return doc


def fill_reading_note_simple(doc, extraction, reader_name=""):
    return fill_reading_note(doc, extraction, reader_name)
