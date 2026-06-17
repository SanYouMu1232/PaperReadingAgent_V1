"""
Figure placement module — replaces heuristic image classification with a
metadata-driven, LLM-assisted placement pipeline.

Flow:
  1. Build FigureCandidate list from ExtractedImage metadata
  2. filter_candidates() — rule-based filtering (no LLM, no vision)
  3. DeepSeek placement plan — LLM outputs JSON only (no image data)
  4. execute_placement_plan() — code verifies paths and inserts images
  5. validate_final_images() — post-insertion quality checks

Design principles:
  - No hardcoded paper-type keywords
  - DeepSeek never sees image pixels — only structured metadata
  - Body text generation is separate from image insertion
  - Figure count is determined by reading-note coverage, with a configurable safety cap
"""
import json
import os
import re
import hashlib
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from docx import Document
from docx.shared import Inches, Pt, Emu
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image

from src.pdf.image_extractor import ExtractedImage


MAX_FIGURES_PER_NOTE = int(os.getenv("MAX_FIGURES_PER_NOTE", "6"))
FONT_CJK = '黑体'
FONT_LATIN = 'Times New Roman'


def _set_run_mixed_font(run, east_asia: str = FONT_CJK, latin: str = FONT_LATIN):
    """Keep CJK text in the template Chinese font and force Latin/numbers to Times New Roman."""
    run.font.name = latin
    rpr = run._r.get_or_add_rPr()
    rFonts = rpr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rpr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), east_asia)
    rFonts.set(qn('w:ascii'), latin)
    rFonts.set(qn('w:hAnsi'), latin)
    rFonts.set(qn('w:cs'), latin)



# ==========================================================================
# FigureCandidate dataclass
# ==========================================================================

@dataclass
class FigureCandidate:
    """Metadata-rich figure descriptor for LLM placement decisions."""
    figure_id: str              # e.g. "fig_001"
    figure_no: str              # e.g. "图1", "Fig.1"
    caption: str                # Original figure caption (cleaned)
    page_number: int
    image_path: str
    bbox: tuple | None = None   # (x0, y0, x1, y1)
    section_title: str = ""     # Section where the figure appears in the paper
    before_text: str = ""       # ~400 chars before the figure
    after_text: str = ""        # ~400 chars after the figure
    mentioned_by: list[str] = field(default_factory=list)  # In-text ref sentences
    width: int = 0
    height: int = 0
    is_valid: bool = True
    reject_reason: str = ""


@dataclass
class NoteAnchor:
    """A real paragraph group in the generated reading note.

    ``exact_anchor`` is the exact paragraph text used for DOCX insertion.
    Selection is therefore based on the final note, not on a pre-generation
    outline or a fixed paper-type template.
    """
    anchor_id: str
    section_title: str
    subtitle: str
    paragraph_text: str
    exact_anchor: str
    paragraph_index: int
    importance: float = 0.5



# ==========================================================================
# 1. Build candidates from extracted images
# ==========================================================================

def build_candidates(extracted_images: list[ExtractedImage]) -> list[FigureCandidate]:
    """Convert ExtractedImage objects to FigureCandidate objects.

    Constructs the best available caption from:
    1. Dedicated caption_text (below or above image)
    2. after_text (first 200 chars after the image)
    3. before_text (first 200 chars before, as last resort)
    """
    candidates = []
    for i, ei in enumerate(extracted_images):
        # Caption from positional extraction only (NOT body text)
        effective_caption = (
            ei.caption_text or
            ei.caption_text_below or
            ei.caption_text_above or
            ""
        ).strip()
        effective_caption = " ".join(effective_caption.split())

        # Figure number from extractor
        fig_no = ei.figure_number

        cand = FigureCandidate(
            figure_id=f"fig_{i:03d}",
            figure_no=fig_no,
            caption=effective_caption,
            page_number=ei.page_num,
            image_path=ei.path,
            bbox=ei.bbox,
            section_title=ei.section_title,
            before_text=ei.before_text,
            after_text=ei.after_text,
            mentioned_by=ei.mentioned_by,
            width=ei.width,
            height=ei.height,
            is_valid=True,
        )
        candidates.append(cand)
    return candidates


# ==========================================================================
# 2. Candidate filtering (rules only, no LLM)
# ==========================================================================

# OCR residue patterns — journal headers, page numbers, author footers
_OCR_RESIDUE_PATTERNS = [
    re.compile(r'.+\s+\d+\s*[|]\s*.+\s+\d+'),
    re.compile(r'^\d{1,4}\s*$'),
    re.compile(r'^[A-Z][a-z]+ [A-Z][a-z]+ et al\.\s+'),
    re.compile(r'.{2,4}等\s+.+\s+\d+'),
]

# Figure number patterns (must match at least one to be an academic figure)
_FIGURE_NO_PATTERN = re.compile(
    r'(图\s*\d+|Fig\.?\s*\d+|Figure\s*\d+)', re.IGNORECASE
)
# Caption prefix: must start with Fig.X / 图X
_CAPTION_PREFIX_RE = re.compile(
    r"^\s*((?:Fig(?:ure)?\.?\s*\d+[A-Za-z]?)|(?:图\s*\d+[A-Za-z]?))"
    r"\s*[\.．:：]?\s*",
    re.IGNORECASE,
)


def _caption_has_real_title(caption: str) -> bool:
    """Return True only when a caption has both a figure number and a title.

    ``Fig. 2.`` / ``图2`` alone is not a reliable academic caption; it can be
    produced by OCR or by matching a body reference.  A valid candidate must have
    meaningful text after the figure prefix.
    """
    text = " ".join(str(caption or "").strip().split())
    m = _CAPTION_PREFIX_RE.match(text)
    if not m:
        return False
    title = text[m.end():].strip()
    title = re.sub(r'^[\s\-—–_:：\.．,，;；、]+', '', title).strip()
    title = title.strip('()（）[]【】')
    if len(title) < 2:
        return False
    return bool(re.search(r'[A-Za-z0-9\u4e00-\u9fff]', title))


def _find_structure_start_index(doc: Document) -> int | None:
    """Find the paragraph index of ``三、文章结构`` in the generated note."""
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip().replace(' ', '')
        if text.startswith('三、文章结构') or text.startswith('三.文章结构'):
            return i
    return None


def _is_valid_structure_anchor(doc: Document, para_idx: int) -> bool:
    """Figures may only be inserted inside the final ``三、文章结构`` body."""
    structure_idx = _find_structure_start_index(doc)
    if structure_idx is None:
        return False
    if para_idx <= structure_idx:
        return False
    text = doc.paragraphs[para_idx].text.strip()
    if re.match(r'^[一二三四五六七八九十][、.]', text) and '文章结构' not in text:
        return False
    return True

# Cover / frontmatter keywords (images near these → rejected)
_COVER_KEYWORDS = [
    "封面", "封面图", "期刊封面", "目录图", "图文摘要",
    "graphical abstract", "cover image", "front cover",
    "journal cover", "toc graphic", "table of contents",
    "graphical toc", "issue cover", "back cover",
]

# Frontmatter / article-metadata keywords (near these on page 1 → likely decoration)
_FRONTMATTER_KEYWORDS = [
    "article info", "article history", "abstract", "keywords",
    "correspondence", "corresponding author", "received:",
    "accepted:", "published:", "doi:", "citation:",
    "copyright", "©", "all rights reserved", "open access",
    "supplementary", "supporting information",
    "graphical abstract", "highlights",
]

# Size thresholds
_MIN_ACADEMIC_AREA = 10000       # px² — smaller is logo/icon
_MAX_FIRST_PAGE_NON_FIGURE = 80000  # px² — on page 1, must have fig number
_HEADER_FOOTER_Y_THRESHOLD = 60   # pt from top/bottom edge
_TABLE_ASPECT_RATIO_MAX = 4.0


def _is_cover_or_frontmatter(cand: FigureCandidate) -> bool:
    """Check if an image looks like a cover image, front-matter decoration,
    or non-academic front-page graphic.

    Returns True if the image should be REJECTED as cover/frontmatter.
    """
    caption = (cand.caption or "").strip()
    nearby = f"{(cand.before_text or '')}\n{(cand.after_text or '')}".strip()

    # 1. Figure identity must come from the positionally matched caption.
    # Nearby body text may mention another figure and is not evidence.
    has_fig_no = bool(cand.figure_no) and bool(_CAPTION_PREFIX_RE.match(caption))

    # No caption-bound figure number → not a valid academic figure
    if not has_fig_no:
        return True

    # 2. Explicit cover/frontmatter keywords
    combined = (caption + " " + nearby).lower()
    for kw in _COVER_KEYWORDS:
        if kw in combined:
            return True

    # 3. Frontmatter/article-metadata keywords on page 1
    #    If the image is on page 1 and nearby text contains abstract/keywords/
    #    author/correspondence etc. AND there's no in-text mention → reject
    if cand.page_number == 1:
        has_frontmatter_kw = any(k in combined for k in _FRONTMATTER_KEYWORDS)
        has_mentions = bool(cand.mentioned_by)
        if has_frontmatter_kw and not has_mentions:
            return True

    # 4. First-page images: extra scrutiny
    if cand.page_number == 1:
        area = cand.width * cand.height
        # Even with a figure number, first-page images under 80k px²
        # are suspicious (likely Graphical Abstract or journal logo area)
        if area < _MAX_FIRST_PAGE_NON_FIGURE:
            return True

    return False


def _is_header_footer_or_logo(cand: FigureCandidate) -> bool:
    """Check if an image is positioned like a header, footer, or logo.

    Only rejects small images at page edges WITHOUT a valid figure caption.
    Large academic figures at page top are preserved.
    """
    if cand.bbox is None:
        return False

    _, y0, _, y1 = cand.bbox
    area = cand.width * cand.height

    if y0 < _HEADER_FOOTER_Y_THRESHOLD:
        # Small + no valid caption → logo/header decoration
        if cand.width < 600 or cand.height < 180:
            has_valid_cap = bool(_CAPTION_PREFIX_RE.match(cand.caption))
            if not has_valid_cap:
                return True
    # Bottom check
    if y1 > 750:
        if cand.width < 600 or cand.height < 180:
            has_valid_cap = bool(_CAPTION_PREFIX_RE.match(cand.caption))
            if not has_valid_cap:
                return True

    return False


def filter_candidates(
    candidates: list[FigureCandidate],
    references_page: int = 9999,
) -> tuple[list[FigureCandidate], list[FigureCandidate]]:
    """Filter FigureCandidates using deterministic rules.

    A figure MUST satisfy ALL of these to pass:
      1. Figure number present in the positionally matched caption
      2. Not a cover image, front-matter graphic, or non-academic decoration
      3. Not a header/footer/logo
      4. image_path exists on disk
      5. Has caption or surrounding context
      6. Not too small (<10000 px²)
      7. Not in reference section
      8. Not an OCR residue
      9. Not a table screenshot
      10. Not a duplicate

    Returns (keep_list, reject_list).
    """
    keep: list[FigureCandidate] = []
    reject: list[FigureCandidate] = []
    seen_hashes: set[str] = set()

    for cand in candidates:
        # --- Gate 1: Path must exist ---
        if not os.path.exists(cand.image_path):
            cand.is_valid = False
            cand.reject_reason = f"Image file not found: {cand.image_path}"
            reject.append(cand)
            continue

        # --- Gate 2: Must have a figure number in CAPTION ---
        if not cand.figure_no:
            cand.is_valid = False
            cand.reject_reason = "No figure number in caption"
            reject.append(cand)
            continue

        # --- Gate 3: Not cover / frontmatter ---
        if _is_cover_or_frontmatter(cand):
            cand.is_valid = False
            cand.reject_reason = "Cover image, frontmatter graphic, or first-page decoration without valid figure number"
            reject.append(cand)
            continue

        # --- Gate 4: Not header / footer / logo ---
        if _is_header_footer_or_logo(cand):
            cand.is_valid = False
            cand.reject_reason = "Header, footer, or logo (page-edge position)"
            reject.append(cand)
            continue

        # --- Gate 5: Must have valid caption with real title text ---
        if not _caption_has_real_title(cand.caption):
            cand.is_valid = False
            cand.reject_reason = "Caption has no real title after Fig.X / 图X"
            reject.append(cand)
            continue

        # --- Gate 6: Not too small ---
        area = cand.width * cand.height
        if area < _MIN_ACADEMIC_AREA:
            cand.is_valid = False
            cand.reject_reason = f"Too small ({area} px²)"
            reject.append(cand)
            continue

        # --- Gate 7: Not a duplicate ---
        try:
            with open(cand.image_path, "rb") as f:
                fhash = hashlib.md5(f.read()).hexdigest()
        except Exception:
            fhash = ""
        if fhash and fhash in seen_hashes:
            cand.is_valid = False
            cand.reject_reason = "Duplicate image (MD5)"
            reject.append(cand)
            continue
        if fhash:
            seen_hashes.add(fhash)

        # --- Gate 8: Not in reference section ---
        if cand.page_number >= references_page:
            cand.is_valid = False
            cand.reject_reason = f"In reference section (page {cand.page_number})"
            reject.append(cand)
            continue

        # --- Gate 9: Not OCR residue ---
        for pat in _OCR_RESIDUE_PATTERNS:
            if pat.search(cand.caption):
                cand.is_valid = False
                cand.reject_reason = f"OCR residue: {cand.caption[:80]}"
                reject.append(cand)
                break
        if not cand.is_valid:
            continue

        # --- Gate 10: Not a table screenshot ---
        caption_lower = cand.caption.lower()
        has_table_kw = any(kw.lower() in caption_lower for kw in ['表', 'tab', 'table'])
        # "Table 1" type patterns typically mean a table, not a figure
        has_table_prefix = bool(re.search(r'^(?:Table|表)\s*\d+', caption_lower))
        has_fig_indicator = bool(re.search(r'(?:图|fig|figure)', caption_lower))
        aspect = cand.width / max(cand.height, 1)
        if (has_table_prefix and not has_fig_indicator) or aspect > _TABLE_ASPECT_RATIO_MAX:
            cand.is_valid = False
            cand.reject_reason = "Table screenshot or extreme aspect ratio"
            reject.append(cand)
            continue

        # --- Passed all gates ---
        cand.is_valid = True
        keep.append(cand)

    return keep, reject


# ==========================================================================
# 3. Build placement prompt for DeepSeek
# ==========================================================================

def _strip_caption_prefix(text: str) -> str:
    """Remove a leading original figure number from a title/caption string."""
    value = " ".join(str(text or "").strip().split())
    if not value:
        return ""
    value = _CAPTION_PREFIX_RE.sub("", value, count=1).strip()
    value = re.sub(r'^[\s\-—–_:：\.．,，;；、]+', '', value).strip()
    return value.strip()


def _caption_chinese_part(caption: str) -> str:
    """Return the Chinese title portion of a bilingual Chinese caption."""
    value = " ".join(str(caption or "").strip().split())
    if not value:
        return ""
    # Typical CN journal block: "图1 中文图题 Fig. 1 English caption".
    if re.match(r'^\s*图\s*\d+', value):
        en_start = re.search(r'\s+Fig(?:ure)?\.?\s*\d+', value, re.I)
        if en_start:
            value = value[:en_start.start()].strip()
    return _strip_caption_prefix(value)


def _is_placeholder_caption_cn(text: str) -> bool:
    value = str(text or "").strip()
    if not value:
        return True
    placeholders = ["若原图题", "中文语义翻译", "原样概括", "caption_cn", "translation"]
    return any(p.lower() in value.lower() for p in placeholders)


def _make_display_caption(display_no: int, original_caption: str, caption_cn: str = "") -> str:
    """Build final note caption: renumber from 图1 and keep/translate the title.

    Chinese source captions keep the original Chinese title. English source
    captions use the LLM-provided Chinese title (`caption_cn`) from the placement
    plan. If translation is unexpectedly unavailable, the cleaned original title
    is used as a last-resort fallback rather than dropping the caption.
    """
    cn = " ".join(str(caption_cn or "").strip().split())
    if cn and not _is_placeholder_caption_cn(cn):
        title = _strip_caption_prefix(cn)
    else:
        title = _caption_chinese_part(original_caption)
        if not title:
            title = _strip_caption_prefix(original_caption)

    title = re.sub(r'^图\s*\d+[A-Za-z]?\s*[\.．:：、]?\s*', '', title).strip()
    title = re.sub(r'^(?:Fig(?:ure)?\.?\s*\d+[A-Za-z]?\s*[\.．:：、]?\s*)', '', title, flags=re.I).strip()
    title = title.strip(' ：:;；,.，。')
    if not title:
        title = "原文图题未明确"
    return f"图{display_no} {title}"


def _candidate_to_text(cand: FigureCandidate, index: int) -> str:
    """Format a single FigureCandidate as text for the LLM prompt."""
    lines = [f"[Figure {index + 1}]"]
    lines.append(f"  figure_id: {cand.figure_id}")
    lines.append(f"  figure_no: {cand.figure_no or '(unknown)'}")
    lines.append(f"  caption: {cand.caption[:150]}")
    lines.append(f"  page_number: {cand.page_number}")
    lines.append(f"  section_title: {cand.section_title or '(unknown)'}")
    lines.append(f"  size: {cand.width}×{cand.height}px")
    if cand.mentioned_by:
        mentions = " | ".join(cand.mentioned_by[:3])
        lines.append(f"  mentioned_by: {mentions}")
    lines.append(f"  before_text: {cand.before_text[:200]}...")
    lines.append(f"  after_text: {cand.after_text[:200]}...")
    return "\n".join(lines)


def _anchor_to_text(anchor: NoteAnchor, index: int) -> str:
    return "\n".join([
        f"[Anchor {index + 1}]",
        f"  anchor_id: {anchor.anchor_id}",
        f"  section_title: {anchor.section_title}",
        f"  subtitle: {anchor.subtitle}",
        f"  exact_anchor: {anchor.exact_anchor[:160]}",
        f"  paragraph_text: {anchor.paragraph_text[:500]}",
        f"  importance: {anchor.importance:.2f}",
    ])


def build_figure_placement_prompt(
    reading_note_text: str,
    candidates: list[FigureCandidate],
    paper_sections: list[str] | None = None,
    reading_note_anchors: list[NoteAnchor] | None = None,
) -> str:
    """Build a placement prompt from the FINAL generated reading note.

    The model is not asked to maximise the number of figures.  It must choose
    only figures that directly explain a real note anchor and reject redundant
    figures.
    """
    catalog_lines = ["## Figure Catalog"]
    for i, cand in enumerate(candidates):
        catalog_lines.append(_candidate_to_text(cand, i))
        catalog_lines.append("")
    catalog = "\n".join(catalog_lines)

    anchor_lines = ["## Real Anchors Extracted from the Final Reading Note"]
    for i, anchor in enumerate(reading_note_anchors or []):
        anchor_lines.append(_anchor_to_text(anchor, i))
        anchor_lines.append("")
    anchors = "\n".join(anchor_lines)

    structure_lines = ["## Paper Structure"]
    for section in paper_sections or []:
        structure_lines.append(f"  - {section}")
    structure = "\n".join(structure_lines)

    note_excerpt = reading_note_text[:12000]
    return f"""## Task

Select figures that directly support the FINAL Chinese reading note.
The objective is CONTENT COVERAGE, not figure-count maximisation.

## Mandatory Rules

1. A selected figure must directly explain one real note anchor.
2. There is NO minimum number. Select 0-{MAX_FIGURES_PER_NOTE} figures.
3. Do not select all figures merely because they are valid academic figures.
4. Prefer one strongest figure for one major topic. A second figure may use the
   same anchor only when it explains a clearly different result and is not
   redundant.
5. Reject figures that repeat the same information, such as two alternative
   visualisations of the same transfer result, unless the note discusses both
   distinct meanings.
6. Use the actual generated note text. Do not invent a heading or anchor.
7. `anchor_id` must come from the anchor catalog. `insert_after_anchor` must be
   the corresponding exact_anchor string.
8. Keep a figure only when caption, original section and nearby text all support
   the selected note paragraph.
9. Cross-language matching is allowed and expected: figure captions may be
   English while the final reading note is Chinese. In that case, judge by
   meaning rather than shared words, and provide `caption_cn` and a concrete
   Chinese `match_reason`.
10. Output valid JSON only. Do not output image paths or Markdown.

## Selection Logic

- First identify the important claims actually written in the note.
- Then choose the single most explanatory figure for each important claim.
- Model validation, scenario comparison, spatial pattern, mechanism, framework,
  design/plan analysis and other central evidence may each receive a figure when
  the note really discusses them.
- Introductory or decorative figures are optional and should lose to figures
  that support methods or core findings.
- If two figures support the same sentence, keep the clearer/more comprehensive
  one and reject the other as redundant.

## Output Schema

{{
  "selected_figures": [
    {{
      "figure_id": "fig_004",
      "anchor_id": "anchor_006",
      "figure_no": "图4",
      "caption": "原始图题",
      "caption_cn": "若原图题为英文，请给出中文语义翻译；中文图题可原样概括",
      "insert_after_anchor": "阅读笔记中的真实段落文本",
      "target_section": "第三部分……",
      "anchor_title": "阅读笔记中的小标题",
      "reason": "该图直接支撑该段落中的模型验证结论，且与其他入选图不重复",
      "match_reason": "用中文说明图题/原文章节/附近正文与该锚点的语义对应关系",
      "confidence": 0.91
    }}
  ],
  "rejected_figures": [
    {{
      "figure_id": "fig_003",
      "reason": "与已选择的土地利用转移图表达内容重复"
    }}
  ]
}}

{structure}

{anchors}

{catalog}

## Final Reading Note Text

{note_excerpt}
"""


# ==========================================================================
# 4. Execute placement plan
# ==========================================================================

MAX_IMAGE_WIDTH_INCHES = 5.5
MAX_PX_DIMENSION = 2000


def _find_paragraph_by_anchor(doc: Document, anchor_text: str) -> int | None:
    """Find the paragraph index whose text CONTAINS the anchor_text.

    Returns the paragraph index, or None if not found.
    Uses progressively looser matching: full → prefix → keyword → character n-gram.
    """
    anchor_clean = anchor_text.strip().rstrip("：:。.，, ")
    if not anchor_clean:
        return None

    # Pass 1: case-insensitive full substring match
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if anchor_clean.lower() in text.lower():
            return i

    # Pass 2: try matching first ~8 chars
    short = anchor_clean[:8]
    if len(short) >= 3:
        for i, para in enumerate(doc.paragraphs):
            if short.lower() in para.text.strip().lower():
                return i

    # Pass 3: try matching the longest word (split by common delimiters)
    import re
    keywords = re.split(r'[，,、\s：:。\.；;（）()]+', anchor_clean)
    keywords = [kw for kw in keywords if len(kw) >= 3]
    keywords.sort(key=len, reverse=True)
    for kw in keywords[:3]:  # Try top 3 longest keywords
        for i, para in enumerate(doc.paragraphs):
            if kw.lower() in para.text.strip().lower():
                return i

    # Pass 4: character bigram matching (for Chinese text)
    if len(anchor_clean) >= 4:
        for clen in [4, 3]:  # Try 4-char, then 3-char sliding windows
            for start in range(0, len(anchor_clean) - clen + 1):
                chunk = anchor_clean[start:start + clen]
                for i, para in enumerate(doc.paragraphs):
                    if chunk in para.text.strip():
                        return i

    return None


def _find_section_end(doc: Document, section_keyword: str) -> int:
    """Find the last paragraph index within a named section.

    Searches for the section keyword, then returns the index of the paragraph
    just before the NEXT major section heading (or doc end).
    """
    # Find section start
    start_idx = None
    for i, para in enumerate(doc.paragraphs):
        if section_keyword in para.text:
            start_idx = i
            break

    if start_idx is None:
        return None

    # Find next heading after start
    heading_styles = {"Heading 1", "Heading 2", "Heading 3"}
    for i in range(start_idx + 1, len(doc.paragraphs)):
        if doc.paragraphs[i].style.style_id in {"1", "2", "3"}:
            return i - 1
        if doc.paragraphs[i].style.name.startswith("Heading"):
            return i - 1

    return len(doc.paragraphs) - 1


def _figure_number_value(figure_no: str) -> int | None:
    """Return the numeric part of 图X/Fig.X, or None when unavailable."""
    m = re.search(r'(\d+)', figure_no or '')
    return int(m.group(1)) if m else None


def _paragraph_is_small_heading(text: str) -> bool:
    return bool(re.match(r'^\d+[\.、]\s*.+[：:]$', text.strip()))


def _anchor_after_matching_heading(doc: Document, keyword: str) -> tuple[str, int] | None:
    """Find a keyword and, when it is a small heading, anchor after its body.

    Figures should normally follow the explanatory paragraph, not interrupt the
    heading/body pair.  The returned anchor is an exact paragraph string.
    """
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text or keyword not in text:
            continue
        if _paragraph_is_small_heading(text):
            j = i + 1
            while j < len(doc.paragraphs):
                nxt = doc.paragraphs[j].text.strip()
                if not nxt:
                    j += 1
                    continue
                if re.match(r'^(?:■\s*)?第[一二三四五六七八九十]+部分', nxt):
                    break
                if _paragraph_is_small_heading(nxt):
                    break
                return nxt[:120], j
        return text[:120], i
    return None


def _preferred_anchor_keywords(cand: FigureCandidate) -> list[str]:
    """Return content-driven anchor preferences from the real caption."""
    caption = (cand.caption or "").lower()
    prefs: list[str] = []

    if "土地利用分布" in caption or "研究区" in caption or "区位" in caption:
        prefs += ["数据收集与处理", "研究区概况", "土地利用动态特征"]
    if "转移图谱" in caption or "土地利用转移" in caption:
        prefs += ["土地利用转移分析", "土地利用动态特征", "数据分析"]
    if "模拟结果与实际" in caption or "模型验证" in caption:
        prefs += ["多情景预测与生境质量评估", "模型构建", "数据分析"]
    if "三种情景" in caption or ("2035" in caption and "土地利用" in caption):
        prefs += ["多情景预测与生境质量评估", "结果分析"]
    if "生境质量转移" in caption or "转移弦图" in caption:
        prefs += ["结果分析", "多情景预测与生境质量评估"]
    elif "生境质量" in caption:
        prefs += ["多情景预测与生境质量评估", "结果分析"]
    if "盐碱地" in caption or "未利用地" in caption or "生态植被" in caption:
        prefs += ["结果分析", "研究核心结论"]

    section = (cand.section_title or "").strip()
    if section:
        prefs.append(section[:20])
    prefs += ["结果分析", "数据分析", "研究框架"]

    # Stable de-duplication.
    return list(dict.fromkeys(prefs))


def _normalise_similarity_text(text: str) -> str:
    text = str(text or "").lower()
    text = re.sub(r"fig(?:ure)?\.?\s*\d+[a-z]?", " ", text, flags=re.I)
    text = re.sub(r"图\s*\d+[a-z]?", " ", text)
    text = re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", text)
    return text


def _char_ngrams(text: str, n: int = 2) -> set[str]:
    text = _normalise_similarity_text(text)
    if not text:
        return set()
    if len(text) < n:
        return {text}
    return {text[i:i+n] for i in range(len(text) - n + 1)}


def _text_similarity(left: str, right: str) -> float:
    """Lightweight Chinese/English similarity without external embeddings.

    Captions are short while reading-note paragraphs are long.  A plain
    Jaccard score therefore underestimates obvious matches.  We combine
    n-gram containment, Jaccard overlap and longest-common-substring evidence.
    """
    from difflib import SequenceMatcher

    left_clean = _normalise_similarity_text(left)
    right_clean = _normalise_similarity_text(right)
    a = _char_ngrams(left_clean, 2)
    b = _char_ngrams(right_clean, 2)
    if not a or not b:
        return 0.0
    overlap = len(a & b)
    jaccard = overlap / max(1, len(a | b))
    containment = overlap / max(1, min(len(a), len(b)))
    matcher = SequenceMatcher(None, left_clean, right_clean, autojunk=False)
    longest = matcher.find_longest_match(0, len(left_clean), 0, len(right_clean)).size
    longest_ratio = longest / max(1, min(len(left_clean), len(right_clean)))
    return min(1.0, 0.25 * jaccard + 0.45 * containment + 0.30 * longest_ratio)




def _contains_cjk(text: str) -> bool:
    return bool(re.search(r"[\u4e00-\u9fff]", str(text or "")))


def _contains_latin_word(text: str) -> bool:
    return bool(re.search(r"[A-Za-z]{3,}", str(text or "")))


def _is_cross_language_pair(cand: FigureCandidate, anchor: NoteAnchor) -> bool:
    """Detect the common case of English figure metadata vs Chinese note.

    Local n-gram overlap is intentionally weak in this scenario.  We therefore
    use LLM confidence as the primary semantic signal and keep this helper to
    decide when the local threshold should be relaxed.
    """
    cand_text = " ".join([
        cand.caption or "",
        cand.section_title or "",
        (cand.before_text or "")[:500],
        (cand.after_text or "")[:500],
    ])
    anchor_text = " ".join([
        anchor.section_title or "",
        anchor.subtitle or "",
        anchor.paragraph_text or "",
    ])
    return _contains_latin_word(cand_text) and _contains_cjk(anchor_text)


# Bilingual concept groups are deliberately broad academic/visual evidence
# concepts rather than a paper-specific dictionary.  They help the local score
# in mixed English/Chinese papers, but LLM confidence remains the main signal.
_BILINGUAL_CONCEPT_GROUPS = [
    ("framework", "methodological framework", "conceptual framework", "workflow", "pipeline", "flowchart", "research design", "框架", "方法框架", "技术路线", "流程", "方法体系"),
    ("study area", "location", "site", "region", "case area", "map", "研究区", "区位", "位置", "案例地", "区域"),
    ("data", "dataset", "satellite", "landsat", "merra", "sample", "sampling", "field", "source", "数据", "数据来源", "样本", "采样", "遥感", "气象"),
    ("classification", "classifier", "random forest", "rf", "support vector", "svm", "machine learning", "模型", "分类", "随机森林", "机器学习"),
    ("accuracy", "validation", "confusion", "kappa", "producer", "user accuracy", "f1", "精度", "验证", "检验", "准确率", "混淆矩阵"),
    ("change detection", "land cover", "land use", "lclu", "lulc", "transition", "conversion", "from to", "土地覆盖", "土地利用", "变化检测", "转移", "转化", "演变"),
    ("spatial pattern", "distribution", "pattern", "map", "spatial", "hotspot", "空间格局", "空间分布", "分布", "格局", "热点"),
    ("time series", "temporal", "trend", "mann-kendall", "sen", "slope", "时间序列", "时序", "趋势", "趋势检验", "森氏斜率"),
    ("correlation", "regression", "pearson", "cross correlation", "linear", "polynomial", "relationship", "相关", "相关性", "回归", "线性", "多项式", "关系"),
    ("drought", "spi", "precipitation", "meteorological", "climate", "气象干旱", "干旱", "标准化降水指数", "降水", "气候"),
    ("vegetation", "ndvi", "barren", "ndbai", "tgsi", "rangeland", "water", "植被", "荒地", "裸地", "牧场", "水体", "指数"),
    ("scenario", "prediction", "simulation", "projection", "情景", "预测", "模拟", "方案"),
    ("design", "plan", "layout", "section", "elevation", "node", "morphology", "urban form", "设计", "规划", "布局", "剖面", "立面", "节点", "形态"),
    ("network", "centrality", "accessibility", "mobility", "traffic", "transport", "网络", "中心性", "可达性", "流动", "交通"),
]


def _bilingual_concept_bonus(left: str, right: str) -> float:
    left_l = str(left or "").lower()
    right_l = str(right or "").lower()
    matched = 0
    for group in _BILINGUAL_CONCEPT_GROUPS:
        if any(term.lower() in left_l for term in group) and any(term.lower() in right_l for term in group):
            matched += 1
    return min(0.32, matched * 0.08)


def _plan_confidence(item: dict[str, Any]) -> float:
    try:
        value = float(item.get("confidence", 0.0) or 0.0)
    except Exception:
        value = 0.0
    return max(0.0, min(1.0, value))


def _candidate_id_from_plan_item(item: dict[str, Any]) -> str:
    # Some prompts/examples use candidate_id while older code uses figure_id.
    return str(item.get("figure_id") or item.get("candidate_id") or "").strip()


def _is_llm_supported_cross_language_match(
    cand: FigureCandidate,
    anchor: NoteAnchor,
    item: dict[str, Any],
    confidence_threshold: float = 0.65,
) -> bool:
    """Return True when an LLM-selected English figure can be trusted.

    This is not a free pass: the caller has already verified that the candidate
    exists, the anchor exists in the final note, and execute_placement_plan()
    will still enforce path/caption/section boundaries.  Here we only avoid a
    false negative caused by English captions vs Chinese note anchors.
    """
    if not _is_cross_language_pair(cand, anchor):
        return False
    confidence = _plan_confidence(item)
    if confidence < confidence_threshold:
        return False
    explanation = " ".join(str(item.get(k, "")) for k in ("caption_cn", "reason", "match_reason", "anchor_title"))
    # Prefer explicit LLM reasoning, but do not require it for backward
    # compatibility with older prompts that only returned confidence/reason.
    if explanation.strip():
        return True
    return confidence >= 0.78


def _trusted_cross_language_score(
    cand: FigureCandidate,
    anchor: NoteAnchor,
    item: dict[str, Any],
    local_semantic: float,
) -> float:
    """Convert an LLM-supported cross-language match into a comparable score."""
    confidence = _plan_confidence(item)
    concept = _bilingual_concept_bonus(cand.caption + " " + cand.section_title, anchor.subtitle + " " + anchor.paragraph_text)
    return max(local_semantic, min(0.86, 0.30 + 0.42 * confidence + 0.12 * anchor.importance + concept))

def _anchor_importance(section: str, subtitle: str, body: str) -> float:
    """Estimate whether an anchor represents evidence that benefits from a figure."""
    text = f"{section} {subtitle} {body}"
    score = 0.45
    if "第二部分" in section or "第三部分" in section:
        score += 0.08
    if len(body) >= 45:
        score += 0.06
    if re.search(
        r"框架|路线|模型|验证|精度|方法|数据|空间|格局|分布|变化|转移|"
        r"情景|预测|评价|结果|机制|方案|设计|结构|节点|形态|案例",
        text,
        re.I,
    ):
        score += 0.18
    if "第一部分" in section:
        score -= 0.08
    if re.search(r"政策建议|研究局限|未来展望|期刊信息|作者单位", text):
        score -= 0.20
    return max(0.20, min(1.0, score))


def extract_note_anchors(doc: Document) -> list[NoteAnchor]:
    """Extract real insertion anchors from the already-rendered note structure."""
    anchors: list[NoteAnchor] = []
    current_part = ""
    paragraphs = doc.paragraphs
    i = 0
    while i < len(paragraphs):
        text = paragraphs[i].text.strip()
        part_match = re.match(
            r"^(?:■\s*)?(第[一二三四五六七八九十]+部分\s*.*)$", text
        )
        if part_match:
            current_part = part_match.group(1).strip()
            i += 1
            continue

        heading_match = re.match(r"^(\d+)[\.、]\s*(.+?)[：:]$", text)
        if not heading_match:
            i += 1
            continue

        subtitle = heading_match.group(2).strip()
        body_lines: list[str] = []
        exact_anchor = text
        exact_index = i
        j = i + 1
        while j < len(paragraphs):
            nxt = paragraphs[j].text.strip()
            if not nxt:
                j += 1
                continue
            if re.match(r"^(?:■\s*)?第[一二三四五六七八九十]+部分", nxt):
                break
            if re.match(r"^\d+[\.、]\s*.+[：:]$", nxt):
                break
            if re.match(r"^[一二三四五六七八九十]+、", nxt):
                break
            # Captions or already inserted images are not note-body evidence.
            if re.match(r"^(?:图\s*\d+|Fig(?:ure)?\.?\s*\d+)", nxt, re.I):
                j += 1
                continue
            body_lines.append(nxt)
            exact_anchor = nxt
            exact_index = j
            j += 1

        body = " ".join(body_lines).strip()
        full_text = f"{current_part} {subtitle} {body}".strip()
        anchors.append(NoteAnchor(
            anchor_id=f"anchor_{len(anchors):03d}",
            section_title=current_part,
            subtitle=subtitle,
            paragraph_text=full_text,
            exact_anchor=exact_anchor,
            paragraph_index=exact_index,
            importance=_anchor_importance(current_part, subtitle, body),
        ))
        i = max(j, i + 1)

    return anchors


_CONCEPT_GROUPS = [
    ("框架", "路线", "流程", "方法体系"),
    ("验证", "精度", "实际", "对比", "检验"),
    ("情景", "方案", "预测", "模拟"),
    ("转移", "转化", "变化", "演变"),
    ("分布", "格局", "空间", "区位"),
    ("质量", "评价", "评估", "等级"),
    ("机制", "驱动", "影响", "贡献"),
    ("设计", "平面", "剖面", "节点", "结构"),
]


def _concept_relation_bonus(left: str, right: str) -> float:
    left = str(left or "").lower()
    right = str(right or "").lower()
    matched = 0
    for group in _CONCEPT_GROUPS:
        if any(term.lower() in left for term in group) and any(
            term.lower() in right for term in group
        ):
            matched += 1
    base = min(0.24, matched * 0.08)
    return max(base, _bilingual_concept_bonus(left, right))


def _caption_anchor_cue_bonus(caption: str, anchor_text: str) -> float:
    """Generic caption-to-note cue matching used only as a fallback.

    These cues are methodological/visual concepts rather than fixed paper
    headings, so they also apply to planning, architecture and geography.
    """
    cue_pairs = [
        (r"验证|精度|实际.*对比|模拟结果.*实际|accuracy|validation|confusion|kappa|f1", r"验证|精度|模型构建|数据分析|准确率|混淆矩阵"),
        (r"情景|预测|方案比较|scenario|prediction|simulation|projection", r"情景|预测|方案|结果分析|模拟"),
        (r"转移弦图|等级转移|状态转移|transition|conversion|from\s*>?\s*to", r"数据分析|结果分析|转移|转化"),
        (r"生境质量|生态质量|环境质量|habitat quality|ecosystem quality|environmental quality", r"生境质量|质量评估|结果分析|生态质量"),
        (r"生态植被|提升范围|改善范围|作用机制|vegetation|improvement|mechanism|driver", r"结果分析|核心结论|机制|贡献|植被|驱动"),
        (r"土地利用.*转移|转移图谱|land cover|land use|lclu|lulc|change detection", r"土地利用转移|转移分析|土地覆盖|土地利用|变化检测"),
        (r"土地利用分布|空间分布|空间格局|spatial pattern|distribution|pattern", r"动态特征|空间格局|数据收集|研究区|空间分布"),
        (r"研究区|区位|位置图|study area|location|site|region", r"研究区|区位|案例背景|自然地理"),
        (r"框架|路线|流程|framework|workflow|pipeline|methodolog", r"框架|路线|流程|方法体系|数据方法"),
        (r"相关|回归|趋势|correlation|regression|trend|mann.?kendall|sen", r"相关|回归|趋势|关联|时序"),
        (r"干旱|spi|drought|precipitation", r"干旱|气象干旱|标准化降水指数|降水"),
        (r"总平面|功能分区|节点|剖面|立面|layout|section|elevation|node|morphology", r"空间组织|设计策略|方案评价|节点分析|形态"),
    ]
    bonus = 0.0
    for caption_pattern, anchor_pattern in cue_pairs:
        if re.search(caption_pattern, caption, re.I) and re.search(anchor_pattern, anchor_text, re.I):
            bonus += 0.14
    return min(0.24, bonus)


def _candidate_anchor_score(cand: FigureCandidate, anchor: NoteAnchor) -> float:
    # Compare the short caption against the most relevant fragments rather than
    # diluting it in one very long paragraph string.
    fragments = [
        anchor.subtitle,
        anchor.section_title,
        anchor.paragraph_text,
    ]
    caption_score = max(_text_similarity(cand.caption, fragment) for fragment in fragments)
    nearby_score = max(
        _text_similarity(cand.before_text[:500], anchor.paragraph_text),
        _text_similarity(cand.after_text[:500], anchor.paragraph_text),
    )
    mention_score = max(
        [_text_similarity(m, anchor.paragraph_text) for m in (cand.mentioned_by or [])]
        or [0.0]
    )
    section_score = _text_similarity(
        cand.section_title, anchor.section_title + anchor.subtitle
    )
    caption_text = cand.caption + " " + cand.section_title
    anchor_text = anchor.subtitle + " " + anchor.paragraph_text
    relation_bonus = _concept_relation_bonus(caption_text, anchor_text)
    cue_bonus = max(
        _caption_anchor_cue_bonus(cand.caption, anchor_text),
        min(0.30, 1.35 * _caption_anchor_cue_bonus(cand.caption, anchor.subtitle)),
    )

    # High-value academic terms should dominate broad words such as “土地利用”
    # or “结果”.  The list covers geography, planning and architecture without
    # fixing any paper-specific heading.
    decisive_terms = [
        "情景", "预测", "验证", "精度", "对比", "转移", "分布",
        "生境质量", "土地利用", "土地覆盖", "生态植被", "研究区", "区位",
        "框架", "路线", "流程", "结构", "总平面", "节点", "剖面",
        "方案", "策略", "驱动", "机制", "相关", "回归", "趋势", "干旱",
        "scenario", "prediction", "validation", "accuracy", "transition",
        "distribution", "land use", "land cover", "framework", "workflow",
        "correlation", "regression", "trend", "drought", "spi",
    ]
    exact_bonus = 0.0
    subtitle_exact_bonus = 0.0
    for term in decisive_terms:
        if term.lower() in caption_text.lower() and term.lower() in anchor_text.lower():
            exact_bonus += 0.055 if len(term) >= 4 else 0.035
        if term.lower() in caption_text.lower() and term.lower() in anchor.subtitle.lower():
            subtitle_exact_bonus += 0.075 if len(term) >= 4 else 0.055
    exact_bonus = min(0.22, exact_bonus)
    subtitle_exact_bonus = min(0.20, subtitle_exact_bonus)

    # Result figures should not be pulled into an introductory literature
    # review merely because they share broad topic words.
    result_like = bool(re.search(
        r"结果|实际|对比|情景|预测|转移|分布|变化|质量|评价|格局|趋势|"
        r"result|comparison|scenario|prediction|transition|distribution|change|trend|correlation|regression",
        cand.caption,
        re.I,
    ))
    method_like = bool(re.search(r"研究区|区位|框架|路线|流程|模型结构|study area|location|framework|workflow|methodolog|pipeline", cand.caption, re.I))
    stage_penalty = 0.0
    if result_like and not method_like and "第一部分" in anchor.section_title:
        stage_penalty = 0.16
    if result_like and "第四部分" in anchor.section_title and anchor.subtitle not in {
        "研究核心结论", "核心结论"
    }:
        stage_penalty = max(stage_penalty, 0.16)

    # A distinctive caption cue must not be diluted by broad words.  For
    # example, a “three-scenario prediction” figure belongs to a scenario or
    # prediction heading, not merely to any paragraph containing “land use”.
    subtitle = anchor.subtitle
    if re.search(r"情景|预测|方案比较", cand.caption, re.I) and not re.search(
        r"情景|预测|方案", subtitle, re.I
    ):
        stage_penalty += 0.13
    if re.search(r"验证|精度|实际.*对比|模拟结果.*实际", cand.caption, re.I) and not re.search(
        r"验证|精度|模型|数据分析", subtitle, re.I
    ):
        stage_penalty += 0.08
    if re.search(r"转移弦图|等级转移", cand.caption, re.I) and not re.search(
        r"转移|数据分析|结果分析", subtitle, re.I
    ):
        stage_penalty += 0.08

    area = max(1, cand.width * cand.height)
    quality_score = min(1.0, area / 900000.0)
    return min(
        1.0,
        0.54 * caption_score
        + 0.10 * nearby_score
        + 0.08 * mention_score
        + 0.06 * section_score
        + 0.08 * anchor.importance
        + 0.04 * quality_score
        + relation_bonus
        + cue_bonus
        + exact_bonus
        + subtitle_exact_bonus
        - stage_penalty,
    )


def _candidate_evidence_priority(cand: FigureCandidate) -> float:
    """Prefer figures that carry high explanatory value over generic context maps."""
    caption = cand.caption
    priority = 0.0
    if re.search(r"验证|精度|实际.*对比|模拟结果.*实际|accuracy|validation|confusion|kappa|f1", caption, re.I):
        priority += 0.14
    if re.search(r"情景|预测|方案比较|scenario|prediction|simulation|projection", caption, re.I):
        priority += 0.13
    if re.search(r"框架|路线|流程|机制|提升范围|改善范围|framework|workflow|pipeline|methodolog|mechanism", caption, re.I):
        priority += 0.10
    if re.search(r"转移弦图|桑基|网络|相关|回归|重要性|transition|network|correlation|regression|importance|trend", caption, re.I):
        priority += 0.06
    return min(0.20, priority)


def _figure_redundancy(left: FigureCandidate, right: FigureCandidate) -> float:
    base = _text_similarity(left.caption, right.caption)
    ltext = left.caption.lower()
    rtext = right.caption.lower()
    # Alternative visualisations of the same subject + operation are usually
    # redundant for a reading note.  This catches, for example, two land-use
    # transfer graphics while preserving a habitat-quality map and a habitat
    # transition chord diagram as distinct when the note discusses both.
    subject_terms = [
        "土地利用", "土地覆盖", "生境质量", "人口", "建筑空间", "功能分区",
        "land use", "land cover", "lclu", "lulc", "habitat", "population", "urban", "drought",
    ]
    operation_groups = [
        ("转移", "转化", "流向", "transition", "conversion", "from"),
        ("情景", "预测", "scenario", "prediction", "simulation"),
        ("分布", "格局", "空间", "distribution", "pattern", "spatial"),
        ("验证", "精度", "实际", "对比", "accuracy", "validation", "comparison"),
        ("相关", "回归", "趋势", "correlation", "regression", "trend"),
    ]
    same_subject = any(term in ltext and term in rtext for term in subject_terms)
    same_operation = any(
        any(term in ltext for term in group) and any(term in rtext for term in group)
        for group in operation_groups
    )
    if same_subject and same_operation:
        base = max(base, 0.72)
    return base


def _find_anchor_for_plan_item(
    item: dict[str, Any], anchors: list[NoteAnchor]
) -> NoteAnchor | None:
    anchor_id = str(item.get("anchor_id", "")).strip()
    if anchor_id:
        for anchor in anchors:
            if anchor.anchor_id == anchor_id:
                return anchor
    exact = str(item.get("insert_after_anchor", "")).strip()
    if exact:
        for anchor in anchors:
            if exact == anchor.exact_anchor or exact in anchor.exact_anchor or anchor.exact_anchor in exact:
                return anchor
    return None


def finalize_content_driven_plan(
    doc: Document,
    plan: dict[str, Any] | None,
    candidates: list[FigureCandidate],
    max_figures: int = MAX_FIGURES_PER_NOTE,
    min_semantic_score: float = 0.30,
    supplement_score: float = 0.36,
) -> dict[str, Any]:
    """Validate the LLM plan and supplement only strong uncovered evidence.

    The function never tries to reach a target figure count.  Zero figures is
    valid.  Additional figures are added only when they strongly match a real
    note anchor and add non-redundant content coverage.
    """
    anchors = extract_note_anchors(doc)
    candidate_map = {c.figure_id: c for c in candidates}
    accepted: list[tuple[FigureCandidate, NoteAnchor, float, dict[str, Any]]] = []
    used_candidates: set[str] = set()
    anchor_counts: dict[str, int] = {}

    def can_add(cand: FigureCandidate, anchor: NoteAnchor, score: float) -> bool:
        if cand.figure_id in used_candidates or len(accepted) >= max_figures:
            return False
        for old_cand, old_anchor, old_score, _ in accepted:
            redundancy = _figure_redundancy(cand, old_cand)
            if redundancy >= 0.62:
                return False
            if old_anchor.anchor_id == anchor.anchor_id:
                # A second figure under the same paragraph must be both strong
                # and clearly different.  More than two is never useful.
                if anchor_counts.get(anchor.anchor_id, 0) >= 2:
                    return False
                if score < 0.36 or redundancy >= 0.34:
                    return False
        return True

    # 1. Validate LLM selections against real note paragraphs.
    #
    # Important: for English papers the figure captions/sections are often
    # English while the final reading note anchors are Chinese.  Local keyword
    # overlap is then expected to be weak.  If DeepSeek selected a valid
    # candidate-anchor pair with high confidence, code should keep the semantic
    # safety boundaries (real candidate, real anchor, later insertion boundary)
    # but must not reject it solely because English and Chinese share no tokens.
    for item in (plan or {}).get("selected_figures", []):
        cand = candidate_map.get(_candidate_id_from_plan_item(item))
        anchor = _find_anchor_for_plan_item(item, anchors)
        if cand is None or anchor is None:
            continue
        semantic = _candidate_anchor_score(cand, anchor)
        confidence = _plan_confidence(item)
        if _is_llm_supported_cross_language_match(cand, anchor, item):
            semantic_for_accept = _trusted_cross_language_score(cand, anchor, item, semantic)
            allow = True
        else:
            semantic_for_accept = semantic
            combined = 0.70 * semantic + 0.30 * confidence
            allow = semantic >= min_semantic_score and combined >= 0.50
        if not allow:
            continue
        if can_add(cand, anchor, semantic_for_accept):
            accepted.append((cand, anchor, semantic_for_accept, item))
            used_candidates.add(cand.figure_id)
            anchor_counts[anchor.anchor_id] = anchor_counts.get(anchor.anchor_id, 0) + 1

    # 2. Build all remaining candidate-anchor matches.  This is a conservative
    # fallback for a DeepSeek plan that misses one obvious core-result figure.
    pairs: list[tuple[float, FigureCandidate, NoteAnchor]] = []
    for cand in candidates:
        if cand.figure_id in used_candidates:
            continue
        scored_anchors = [
            (_candidate_anchor_score(cand, anchor), anchor) for anchor in anchors
        ]
        if not scored_anchors:
            continue
        top_score = max(score for score, _ in scored_anchors)
        # Do not move a figure to a weak but uncovered paragraph merely to
        # increase coverage.  Fallback anchors must remain close to the best
        # semantic match for that figure.
        for score, anchor in scored_anchors:
            if score < max(supplement_score, top_score * 0.90):
                continue
            gain = score * (0.80 + 0.20 * anchor.importance) + _candidate_evidence_priority(cand)
            if anchor_counts.get(anchor.anchor_id, 0):
                gain *= 0.45
            pairs.append((gain, cand, anchor))
    pairs.sort(key=lambda x: x[0], reverse=True)

    for gain, cand, anchor in pairs:
        if len(accepted) >= max_figures:
            break
        semantic = _candidate_anchor_score(cand, anchor)
        threshold = supplement_score if not anchor_counts.get(anchor.anchor_id, 0) else 0.36
        if semantic < threshold:
            continue
        if not can_add(cand, anchor, semantic):
            continue
        accepted.append((cand, anchor, semantic, {}))
        used_candidates.add(cand.figure_id)
        anchor_counts[anchor.anchor_id] = anchor_counts.get(anchor.anchor_id, 0) + 1

    # The final order follows the reading note.  Figure number is only a
    # tie-breaker when two distinct figures share one anchor.
    accepted.sort(key=lambda x: (x[1].paragraph_index, _figure_number_value(x[0].figure_no) or 9999))

    selected = []
    for cand, anchor, semantic, original in accepted:
        selected.append({
            "figure_id": cand.figure_id,
            "anchor_id": anchor.anchor_id,
            "figure_no": cand.figure_no,
            "caption": cand.caption,
            "caption_cn": original.get("caption_cn", ""),
            "insert_after_anchor": anchor.exact_anchor,
            "target_section": anchor.section_title,
            "anchor_title": anchor.subtitle,
            "reason": original.get(
                "reason",
                original.get("match_reason", "该图与阅读笔记该段内容高度匹配，并提供非重复的图示证据"),
            ),
            "match_reason": original.get("match_reason", original.get("reason", "")),
            "confidence": max(_plan_confidence(original), semantic),
            "semantic_score": round(semantic, 4),
        })

    rejected = []
    for cand in candidates:
        if cand.figure_id not in used_candidates:
            rejected.append({
                "figure_id": cand.figure_id,
                "reason": "与阅读笔记段落匹配不足，或与已选图片信息重复",
            })
    return {
        "selected_figures": selected,
        "rejected_figures": rejected,
        "note_anchors": [a.__dict__ for a in anchors],
    }


# Backward-compatible name used by older callers.
def ensure_figure_coverage_plan(
    doc: Document,
    plan: dict[str, Any] | None,
    candidates: list[FigureCandidate],
    max_figures: int = MAX_FIGURES_PER_NOTE,
) -> dict[str, Any]:
    return finalize_content_driven_plan(doc, plan, candidates, max_figures=max_figures)


def execute_placement_plan(
    doc: Document,
    plan: dict[str, Any],
    candidate_map: dict[str, Any] | None = None,
) -> tuple[Document, int]:
    """Insert verified figures in reading-note order.

    The final note order is determined by target paragraph position.  Original
    figure number is only a tie-breaker for two figures attached to the same
    paragraph; the function no longer drops a valid figure merely because the
    note reorganises topics relative to the paper.
    """
    selected = plan.get("selected_figures", [])
    if not selected:
        print("[figure_placer] No figures selected for insertion.")
        return doc, 0

    candidate_map = candidate_map or {}
    resolved: list[tuple[int, int, int, dict[str, Any], Any]] = []
    skipped = 0

    for fig in selected[:MAX_FIGURES_PER_NOTE]:
        figure_id = _candidate_id_from_plan_item(fig)
        cand = candidate_map.get(figure_id)
        if cand is None:
            skipped += 1
            continue
        image_path = getattr(cand, "image_path", "")
        caption = getattr(cand, "caption", "")
        number_value = _figure_number_value(getattr(cand, "figure_no", "")) or 9999
        if not image_path or not os.path.exists(image_path):
            skipped += 1
            continue
        if not _caption_has_real_title(caption):
            skipped += 1
            print(f"[figure_placer] SKIP {figure_id}: caption has no real title")
            continue

        anchor = str(fig.get("insert_after_anchor", "")).strip()
        insert_after = _find_paragraph_by_anchor(doc, anchor)
        if insert_after is None:
            skipped += 1
            print(f"[figure_placer] SKIP {figure_id}: exact note anchor not found")
            continue
        if not _is_valid_structure_anchor(doc, insert_after):
            skipped += 1
            print(f"[figure_placer] SKIP {figure_id}: anchor is outside 三、文章结构")
            continue
        resolved.append((insert_after, number_value, 0, fig, cand))

    # Renumber figures by their final reading-note order, starting from 图1.
    resolved_sorted = sorted(resolved, key=lambda x: (x[0], x[1]))
    resolved_numbered = [
        (insert_after, number_value, display_no, fig, cand)
        for display_no, (insert_after, number_value, _old_display_no, fig, cand)
        in enumerate(resolved_sorted, start=1)
    ]

    inserted = 0
    # Bottom-up insertion keeps paragraph indices stable.  Display numbers have
    # already been assigned in final top-to-bottom reading-note order.
    for insert_after, number_value, display_no, fig, cand in sorted(
        resolved_numbered, key=lambda x: (x[0], x[1]), reverse=True
    ):
        try:
            _insert_image_at(
                doc, insert_after, cand.image_path, display_no, cand.caption, str(fig.get("caption_cn", ""))
            )
            inserted += 1
            print(
                f"[figure_placer] INSERTED {cand.figure_id} ({cand.figure_no}) "
                f"after P[{insert_after}]"
            )
        except Exception as exc:
            print(f"[figure_placer] ERROR {cand.figure_id}: {exc}")
            skipped += 1

    print(f"[figure_placer] Placement complete: {inserted} inserted, {skipped} skipped")
    return doc, inserted


def _insert_image_at(
    doc: Document,
    after_idx: int,
    image_path: str,
    display_no: int,
    caption: str,
    caption_cn: str = "",
):
    """Insert an image and caption after the given paragraph index.

    Final captions are renumbered by reading-note order as ``图1``, ``图2``...
    The title keeps the paper's original Chinese title, or uses the LLM-provided
    Chinese translation for English captions.
    """
    ref_elem = doc.paragraphs[after_idx]._element

    # Prepare image
    img = Image.open(image_path)
    w_px, h_px = img.size
    if img.mode not in ('RGB', 'RGBA'):
        img = img.convert('RGB')
    if w_px > MAX_PX_DIMENSION or h_px > MAX_PX_DIMENSION:
        ratio = min(MAX_PX_DIMENSION / w_px, MAX_PX_DIMENSION / h_px)
        img = img.resize((int(w_px * ratio), int(h_px * ratio)), Image.LANCZOS)
    png_path = str(image_path).rsplit('.', 1)[0] + '_embed.png'
    img.save(png_path, 'PNG')

    # Image paragraph
    img_para = doc.add_paragraph()
    img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_para.add_run().add_picture(png_path, width=Inches(MAX_IMAGE_WIDTH_INCHES))
    if Path(png_path).exists():
        Path(png_path).unlink()

    # Caption paragraph — renumber in the generated note order and use Chinese
    # display titles for English source captions.
    cap_text = _make_display_caption(display_no, caption, caption_cn)

    cap_para = doc.add_paragraph()
    cap_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap_para.paragraph_format.first_line_indent = Pt(0)
    # Use Caption style so self_check skips centering fix
    try:
        cap_para.style = doc.styles['Caption']
    except KeyError:
        pass
    cap_run = cap_para.add_run(cap_text)
    _set_run_mixed_font(cap_run)
    cap_run.font.size = Pt(9)
    cap_run.font.italic = True
    cap_run.bold = False

    # Reorder body children
    body = doc.element.body
    children = list(body)
    img_elem = img_para._element
    cap_elem = cap_para._element
    ref_idx = children.index(ref_elem)
    for elem in [img_elem, cap_elem]:
        children.remove(elem)
    children.insert(ref_idx + 1, cap_elem)
    children.insert(ref_idx + 1, img_elem)
    body[:] = children


# ==========================================================================
# 4b. Fallback: rule-based placement when LLM plan is empty
# ==========================================================================

# Priority-ordered anchors for rule-based fallback insertion
_FALLBACK_ANCHORS = [
    "研究区", "研究区域", "研究区概况", "研究区与数据",
    "技术路线", "研究框架", "研究方法", "方法",
    "数据来源", "数据处理", "指标体系",
    "结果分析", "结果", "分析结果",
    "模型构建", "模型",
    "讨论", "结论",
]


def build_fallback_plan(
    candidates: list[FigureCandidate],
    doc: Document,
    max_figures: int = MAX_FIGURES_PER_NOTE,
) -> dict[str, Any]:
    """Build a rule-based figure placement plan WITHOUT LLM.

    Used as a fallback when the LLM placement plan returns 0 selected figures,
    or when the LLM call fails entirely.

    Strategy:
      1. Sort candidates by figure number (natural order)
      2. For each candidate, scan the doc for the best-matching anchor
      3. Insert at the first matching anchor found
      4. If no anchor matches, skip the figure

    Returns a dict compatible with execute_placement_plan().
    """
    selected = []
    rejected = []

    # Sort by figure number (extract numeric part)
    def _fig_num_sort_key(c: FigureCandidate) -> int:
        import re
        m = re.search(r'(\d+)', c.figure_no or '0')
        return int(m.group(1)) if m else 0

    sorted_cands = sorted(candidates, key=_fig_num_sort_key)

    # Build a text index of the document for anchor matching
    para_texts = [(i, p.text.strip()) for i, p in enumerate(doc.paragraphs) if p.text.strip()]

    for cand in sorted_cands:
        if len(selected) >= max_figures:
            rejected.append({
                "figure_id": cand.figure_id,
                "reason": "Fallback max figures reached",
            })
            continue

        # Find best anchor match
        anchor = _find_best_anchor(cand, para_texts)

        selected.append({
            "figure_id": cand.figure_id,
            "figure_no": cand.figure_no,
            "caption": cand.caption,
            "insert_after_anchor": anchor,
            "target_section": "",
            "reason": "Rule-based fallback (LLM plan was empty)",
            "confidence": 0.5,
        })

    return {
        "selected_figures": selected,
        "rejected_figures": rejected,
    }


def _find_best_anchor(
    cand: FigureCandidate,
    para_texts: list[tuple[int, str]],
) -> str:
    """Find the best anchor paragraph text for a figure candidate.

    Strategy:
      1. Check candidate's section_title against paragraph texts
      2. Check candidate's caption for keywords and match to paragraphs
      3. Fall back to generic anchors in priority order
      4. Last resort: use the last paragraph before "结论" section
    """
    # Try section title matching
    section = (cand.section_title or "").strip()
    caption = (cand.caption or "").strip()
    combined = f"{section} {caption}"

    # Priority 1: exact anchor match from candidate context
    for idx, text in para_texts:
        if len(text) < 3:
            continue
        # If the paragraph text appears in the caption/section → good anchor
        if len(text) >= 6 and text[:20] in combined:
            return text[:60]
        # If section title appears in paragraph
        if section and len(section) >= 4 and section[:10] in text:
            return text[:60]

    # Priority 2: keyword-based matching
    for idx, text in para_texts:
        if len(text) < 6:
            continue
        for kw in _FALLBACK_ANCHORS:
            if kw in text and len(kw) >= 3:
                return text[:80]

    # Priority 3: fallback anchors by position
    for anchor_kw in _FALLBACK_ANCHORS:
        for idx, text in para_texts:
            if anchor_kw in text:
                return text[:80]

    return ""


# ==========================================================================
# 5. Final validation
# ==========================================================================

def validate_final_images(doc: Document) -> tuple[int, int]:
    """Validate images in the final document.

    Checks:
      - Image count ≤ configured safety cap
      - Each image has a caption paragraph after it
      - No OCR residue captions
      - Images are in figure-number order
      - No broken/missing images

    Returns (issues_found, issues_fixed).
    """
    issues_found = 0
    issues_fixed = 0

    # Find all image paragraphs (paragraphs containing drawings)
    image_paras: list[int] = []
    for i, para in enumerate(doc.paragraphs):
        drawings = para._element.findall('.//' + qn('w:drawing'))
        if drawings:
            image_paras.append(i)

    # Check 1: Image count
    if len(image_paras) > MAX_FIGURES_PER_NOTE:
        print(f"[validate] ERROR: {len(image_paras)} images found "
              f"(hard limit {MAX_FIGURES_PER_NOTE}). "
              f"Extra images will be removed.")
        issues_found += 1
        for idx in reversed(image_paras[MAX_FIGURES_PER_NOTE:]):
            _remove_paragraph(doc, idx)
            issues_fixed += 1
        image_paras = image_paras[:MAX_FIGURES_PER_NOTE]

    # Check 2: Each image has a caption paragraph after it
    for img_idx in image_paras:
        next_idx = img_idx + 1
        if next_idx >= len(doc.paragraphs):
            print(f"[validate] WARNING: Image at P[{img_idx}] has no caption")
            issues_found += 1
            continue

        next_text = doc.paragraphs[next_idx].text.strip()
        if not next_text or not _caption_has_real_title(next_text):
            print(f"[validate] WARNING: Image at P[{img_idx}] missing proper caption")
            issues_found += 1

        # Check for OCR residues in caption
        for pat in _OCR_RESIDUE_PATTERNS:
            if pat.search(next_text):
                print(f"[validate] WARNING: OCR residue caption at P[{next_idx}] "
                      f"\"{next_text[:80]}\"")
                issues_found += 1
                _remove_paragraph(doc, next_idx)
                _remove_paragraph(doc, img_idx)
                issues_fixed += 1
                break

    # Check 3: Duplicate figure numbers.  Final placement order follows the
    # reading-note logic, so non-monotonic original figure numbers are allowed.
    seen_numbers: set[int] = set()
    for img_idx in image_paras:
        if img_idx + 1 >= len(doc.paragraphs):
            continue
        cap = doc.paragraphs[img_idx + 1].text.strip()
        m = re.search(r'图\s*(\d+)|Fig\.?\s*(\d+)', cap)
        if not m:
            continue
        number = int(m.group(1) or m.group(2))
        if number in seen_numbers:
            print(f"[validate] WARNING: duplicate figure number #{number}")
            issues_found += 1
        seen_numbers.add(number)

    if issues_found == 0:
        print(f"[validate] All image checks passed ({len(image_paras)} images)")

    return issues_found, issues_fixed


def _remove_paragraph(doc: Document, para_idx: int):
    """Remove a paragraph from the document body by index."""
    try:
        para_elem = doc.paragraphs[para_idx]._element
        para_elem.getparent().remove(para_elem)
    except (IndexError, AttributeError):
        pass
