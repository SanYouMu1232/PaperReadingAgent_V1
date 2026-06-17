"""
PDF image extraction with deduplication, size filtering, caption extraction,
and enhanced figure metadata (figure number, section, surrounding text,
in-text mentions) for the figure placement pipeline.
"""
import hashlib
import os
import re
from dataclasses import dataclass, field
from pathlib import Path

import fitz

from src.config import MIN_IMAGE_AREA_PX


@dataclass
class ExtractedImage:
    path: str          # Local file path
    page_num: int      # Page number in PDF (1-indexed)
    width: int         # Image width in pixels
    height: int        # Image height in pixels
    img_hash: str      # md5 hash for deduplication
    ext: str           # File extension (png, jpeg, etc.)
    caption_text: str = ""       # Figure caption/title text extracted from near the image
    caption_text_below: str = "" # Text immediately below the image (typically the caption)
    caption_text_above: str = "" # Text immediately above the image

    # --- Enhanced metadata for figure placement (v2) ---
    figure_number: str = ""      # Extracted figure number, e.g. "图1" / "Fig.1"
    section_title: str = ""      # Section/chapter title where the image appears
    before_text: str = ""        # ~400 chars of text before the image
    after_text: str = ""         # ~400 chars of text after the image
    mentioned_by: list[str] = field(default_factory=list)  # In-text reference sentences
    bbox: tuple | None = None    # (x0, y0, x1, y1) on page, or None

    @property
    def filename(self) -> str:
        return os.path.basename(self.path)

    @property
    def area(self) -> int:
        return self.width * self.height

    @property
    def all_caption_context(self) -> str:
        """Combined caption context for classification."""
        parts = []
        if self.caption_text:
            parts.append(self.caption_text)
        if self.caption_text_below:
            parts.append(self.caption_text_below)
        if self.caption_text_above:
            parts.append(self.caption_text_above)
        return " | ".join(parts)


# ==========================================================================
# Caption extraction — requires Fig.X / 图X prefix
# ==========================================================================

_CAPTION_PREFIX_RE = re.compile(
    r"^\s*((?:Fig(?:ure)?\.?\s*\d+[A-Za-z]?)|(?:图\s*\d+[A-Za-z]?))"
    r"\s*[\.．:：]?\s*",
    re.IGNORECASE,
)


def _extract_image_captions(
    page: fitz.Page,
    img_bbox: tuple[float, float, float, float],
    page_text: str,
) -> tuple[str, str, str]:
    """Extract figure caption from text blocks near an image.

    ONLY text blocks starting with "Fig. X", "Figure X", or "图X" are accepted
    as captions.  Body text, bullet points, and method steps are NOT captions.

    Returns (best_caption, caption_below, caption_above).
    """
    x0, y0, x1, y1 = img_bbox

    try:
        blocks = page.get_text("blocks")
    except Exception:
        return "", "", ""

    caption_below = ""
    caption_above = ""

    near_below_threshold = max(80, (y1 - y0) * 0.2)
    near_above_threshold = 50

    for block in blocks:
        bx0, by0, bx1, by1, text, block_no, block_type = block
        if block_type != 0:
            continue
        text = text.strip()
        if not text or not _CAPTION_PREFIX_RE.match(text):
            continue  # Must start with Fig.X / 图X

        # Horizontal overlap
        h_overlap = (bx0 >= x0 - 30 and bx0 <= x1 + 30) or (bx1 >= x0 - 30 and bx1 <= x1 + 30)
        if not h_overlap:
            continue

        # Below the image (standard caption position)
        if by0 >= y1 and (by0 - y1) < near_below_threshold:
            caption_below += " " + text

        # Above the image
        if by1 <= y0 and (y0 - by1) < near_above_threshold:
            caption_above += " " + text

    best = caption_below.strip() or caption_above.strip()
    return best, caption_below.strip(), caption_above.strip()


# ==========================================================================
# Bbox-based figure number assignment (replaces page-level text scanning)
# ==========================================================================

def _assign_figure_numbers_by_bbox(
    images: list[ExtractedImage],
    doc: fitz.Document,
):
    """Assign figure numbers by matching caption blocks to images via bbox.

    For each page:
    1. Find text blocks starting with Fig.X / 图X
    2. Match each caption to the nearest image by vertical proximity
    3. Only assign when distance is reasonable (< 200pt)
    """
    if not images or doc is None:
        return

    by_page: dict[int, list[ExtractedImage]] = {}
    for img in images:
        by_page.setdefault(img.page_num, []).append(img)

    for page_num, page_imgs in by_page.items():
        if page_num > doc.page_count:
            continue
        try:
            page = doc[page_num - 1]
            blocks = page.get_text("blocks")
        except Exception:
            continue

        # Find caption blocks on this page
        captions: list[tuple[float, float, str, str]] = []  # (y0, y1, full_text, figure_no)
        for block in blocks:
            if len(block) > 6 and block[6] != 0:
                continue
            text = block[4].strip()
            m = _CAPTION_PREFIX_RE.match(text)
            if not m:
                continue
            fig_no = m.group(1).strip()
            captions.append((block[1], block[3], text, fig_no))

        if not captions:
            continue

        # Sort captions and images by vertical position
        captions.sort(key=lambda c: c[0])
        page_imgs_sorted = sorted(
            page_imgs,
            key=lambda img: img.bbox[1] if img.bbox else 0,
        )

        # Match each caption to nearest unassigned image
        assigned_imgs: set[int] = set()
        for cap_y0, cap_y1, cap_text, fig_no in captions:
            best_idx = -1
            best_dist = 200.0  # max distance in pt
            for j, img in enumerate(page_imgs_sorted):
                if j in assigned_imgs:
                    continue
                if img.figure_number:
                    continue
                if img.bbox:
                    img_y0, img_y1 = img.bbox[1], img.bbox[3]
                    # Caption below image: gap = cap_y0 - img_y1
                    dist_below = cap_y0 - img_y1
                    # Caption above image: gap = img_y0 - cap_y1
                    dist_above = img_y0 - cap_y1
                    dist = min(abs(dist_below), abs(dist_above)) if dist_below > -50 else abs(dist_below)
                    if 0 <= dist < best_dist:
                        best_dist = dist
                        best_idx = j

            if best_idx >= 0:
                page_imgs_sorted[best_idx].figure_number = fig_no
                assigned_imgs.add(best_idx)


# Legacy stub — replaced by _assign_figure_numbers_by_bbox
def _assign_figure_numbers_by_page(images, doc):
    """[DEPRECATED] Use _assign_figure_numbers_by_bbox instead."""
    _assign_figure_numbers_by_bbox(images, doc)


# ==========================================================================
# Enhanced metadata extraction
# ==========================================================================

def _extract_figure_number(caption: str) -> str:
    """Extract figure number from a caption string.

    Handles Chinese (图1, 图 1, 图一), English (Fig. 1, Fig.1, Figure 1),
    and combined formats. Returns empty string if no number found.
    """
    if not caption:
        return ""

    # Chinese: 图1, 图 1, 图一, 图 一
    m = re.search(r'图\s*([\d]+|[一二三四五六七八九十]+)', caption)
    if m:
        num = m.group(1)
        return f"图{num}"

    # English: Fig. 1, Fig.1, Figure 1, FIGURE 1
    m = re.search(r'(?:Fig\.?\s*|Figure\s+)(\d+)', caption, re.IGNORECASE)
    if m:
        return f"Fig.{m.group(1)}"

    # Bare number at start: "1. Introduction" — not a figure
    return ""


def _extract_surrounding_text(
    page: fitz.Page,
    img_bbox: tuple[float, float, float, float],
    char_count: int = 400,
) -> tuple[str, str]:
    """Extract text before and after an image on a page.

    Uses text blocks sorted by vertical position. Collects ~char_count
    characters from blocks before/after the image's vertical range.
    Falls back to page-level text if no positional blocks found.

    Returns (before_text, after_text).
    """
    x0, y0, x1, y1 = img_bbox

    try:
        blocks = page.get_text("blocks")
    except Exception:
        return "", ""

    # Sort blocks by vertical position
    text_blocks = []
    for block in blocks:
        if len(block) > 6 and block[6] != 0:  # text blocks only
            continue
        text = block[4].strip()
        if not text:
            continue
        by_mid = (block[1] + block[3]) / 2
        text_blocks.append((by_mid, text))

    text_blocks.sort(key=lambda b: b[0])

    before_parts = []
    after_parts = []
    before_len = 0
    after_len = 0

    for by_mid, text in text_blocks:
        if by_mid < y0:  # Before the image
            if before_len < char_count:
                before_parts.append(text)
                before_len += len(text)
        elif by_mid > y1:  # After the image
            if after_len < char_count:
                after_parts.append(text)
                after_len += len(text)

    before = " ".join(before_parts)
    after = " ".join(after_parts)

    # --- Fallback: if no positional text found, use page-level text ---
    if (not before or len(before) < 15) and (not after or len(after) < 15):
        page_text = page.get_text().strip()
        if page_text:
            # Give the first ~300 chars as "before" context
            before = page_text[:char_count]
            # Give the last ~200 chars as "after" context
            after = page_text[-min(200, len(page_text)):] if len(page_text) > char_count else ""

    # Trim to target
    if len(before) > char_count:
        before = before[-char_count:]
    if len(after) > char_count:
        after = after[:char_count]

    return before.strip(), after.strip()


def _find_section_title(
    page: fitz.Page,
    img_bbox: tuple[float, float, float, float],
) -> str:
    """Find the most recent section/chapter heading before the image on this page.

    Looks for text blocks whose text matches common section-header patterns
    (numbered sections, bold-like short lines) and returns the closest one
    above the image.

    Returns the section title string, or empty string if not found.
    """
    x0, y0, x1, y1 = img_bbox

    try:
        blocks = page.get_text("blocks")
    except Exception:
        return ""

    # Section header patterns (detected from text, not hardcoded by domain)
    # A section header typically: short line, may start with number, may be bold
    section_patterns = [
        re.compile(r'^\d+[\.\s]+\w+'),              # "1. Introduction"
        re.compile(r'^[第]?[一二三四五六七八九十\d]+[章节部分]'),  # "第一章" / "第2节"
        re.compile(r'^[A-Z][A-Za-z\s\-]{3,40}$'),   # SHORT English title line
        re.compile(r'^[一-鿿]{4,30}$'),      # SHORT Chinese title line
    ]

    # Collect candidate section headers above the image
    candidates: list[tuple[float, str]] = []  # (y_distance_from_image, text)

    for block in blocks:
        if len(block) > 6 and block[6] != 0:
            continue
        text = block[4].strip()
        if not text or len(text) > 80:  # Headers are short
            continue

        by0, by1 = block[1], block[3]

        # Must be above the image
        if by1 > y0:
            continue

        # Check if it looks like a section header
        is_header = False
        for pat in section_patterns:
            if pat.match(text):
                is_header = True
                break

        # Also check font properties: larger or bold text
        if not is_header:
            # PyMuPDF blocks have font info in the block dict
            # We don't have direct font access here; rely on patterns
            pass

        if is_header:
            candidates.append((y0 - by1, text))

    if not candidates:
        return ""

    # Return the closest one (smallest vertical distance)
    candidates.sort(key=lambda c: c[0])
    return candidates[0][1]


# ==========================================================================
# Page-level figure number assignment
# ==========================================================================

# Regex for figure numbers in page text
_FIG_NO_IN_TEXT = re.compile(
    r'(?:Fig\.?\s*|Figure\s+)(\d+)', re.IGNORECASE
)
_FIG_NO_IN_TEXT_CN = re.compile(
    r'图\s*(\d+)'
)


def _assign_figure_numbers_by_page_legacy_heuristic(
    images: list[ExtractedImage],
    doc: fitz.Document,
):
    """Assign figure numbers to images by scanning page text for 'Fig. X' / '图X'.

    For each page, finds all figure number mentions in the text and assigns
    each to the nearest image (by vertical bbox position) on that page.

    This handles PDFs where captions are not positionally adjacent to images.
    Modifies images in-place.
    """
    if not images or doc is None:
        return

    # Group images by page
    by_page: dict[int, list[ExtractedImage]] = {}
    for img in images:
        if img.page_num not in by_page:
            by_page[img.page_num] = []
        by_page[img.page_num].append(img)

    for page_num, page_imgs in by_page.items():
        if page_num > doc.page_count:
            continue

        # Get all text on this page
        try:
            page_text = doc[page_num - 1].get_text()
        except Exception:
            continue

        # Find ALL figure number mentions on this page
        mentions: list[tuple[float, str, str]] = []  # (y_pos, full_match, num)

        for m in _FIG_NO_IN_TEXT.finditer(page_text):
            num = m.group(1)
            # Estimate y-position from match position in text
            # (rough: proportion of text position → proportion of page height)
            char_pos = m.start()
            text_len = max(len(page_text), 1)
            y_est = (char_pos / text_len) * 800  # ~A4 page height in pt
            mentions.append((y_est, m.group(0), num))

        for m in _FIG_NO_IN_TEXT_CN.finditer(page_text):
            num = m.group(1)
            char_pos = m.start()
            text_len = max(len(page_text), 1)
            y_est = (char_pos / text_len) * 800
            mentions.append((y_est, m.group(0), num))

        if not mentions:
            continue

        # Sort mentions by position
        mentions.sort(key=lambda x: x[0])

        # Sort images by vertical position (bbox y0, or page_num order)
        page_imgs_sorted = sorted(
            page_imgs,
            key=lambda img: img.bbox[1] if img.bbox else 0,
        )

        # Only assign when mention count >= image count (one-to-one mapping)
        if len(mentions) >= len(page_imgs_sorted):
            # Multiple mentions — assign in order
            for j, img in enumerate(page_imgs_sorted):
                if j < len(mentions) and not img.figure_number:
                    img.figure_number = f"Fig.{mentions[j][2]}"
        else:
            # More images than mentions — assign mentions to images by proximity
            for _, _, num in mentions:
                # Find nearest image without a figure number
                best_img = None
                best_dist = float('inf')
                for img in page_imgs_sorted:
                    if img.figure_number:
                        continue
                    if img.bbox:
                        dist = abs(img.bbox[1] - (int(num) * 100))  # rough
                        if dist < best_dist:
                            best_dist = dist
                            best_img = img
                if best_img:
                    best_img.figure_number = f"Fig.{num}"


# ==========================================================================
# In-text mention detection
# ==========================================================================

_IN_TEXT_MENTION_PATTERNS = [
    # Chinese patterns
    re.compile(r'(?:如|参见?|根据|由|从)(?:图|Fig\.?\s*)(\d+)(?:所示|可知|可见|显示|表明|看出)'),
    re.compile(r'(?:图|Fig\.?\s*)(\d+)(?:所示|显示|表明|可知|可见|看出)'),
    re.compile(r'(?:见图|参见图|如图|参照图)\s*(\d+)'),
    re.compile(r'(?:图|Fig\.?\s*)(\d+)\s*(?:中|的|为|是|展示|描绘|说明|总结|给出)'),
    # English patterns
    re.compile(r'(?:as|is)\s+(?:shown|illustrated|depicted|presented|seen|given)\s+in\s+(?:Fig\.?\s*|Figure\s+)(\d+)', re.IGNORECASE),
    re.compile(r'(?:Fig\.?\s*|Figure\s+)(\d+)\s+(?:shows?|illustrates?|depicts?|presents?|displays?)', re.IGNORECASE),
    re.compile(r'(?:see|cf\.?)\s+(?:Fig\.?\s*|Figure\s+)(\d+)', re.IGNORECASE),
    re.compile(r'(?:Fig\.?\s*|Figure\s+)(\d+)', re.IGNORECASE),
]


def _find_in_text_mentions(
    full_text: str,
    figure_numbers: list[str],
) -> dict[str, list[str]]:
    """Find in-text references to specific figures.

    Scans the full paper text for sentences that mention each figure number.
    Returns a dict mapping figure_number → list of mention sentences.

    Args:
        full_text: The complete paper text.
        figure_numbers: List of figure numbers to search for, e.g. ["图1", "Fig.2"].
    """
    if not full_text or not figure_numbers:
        return {}

    mentions: dict[str, list[str]] = {}

    # Split text into sentences (rough: split on . 。！？\n)
    sentences = re.split(r'(?<=[.。！？\n])\s*', full_text)

    for fig_no in figure_numbers:
        # Extract the numeric part
        num_match = re.search(r'(\d+)', fig_no)
        if not num_match:
            continue
        fig_num = num_match.group(1)

        found = []
        for sent in sentences:
            sent_clean = sent.strip()
            if not sent_clean or len(sent_clean) < 5:
                continue

            # Check if this sentence references this figure number
            # (using the raw number, as "Fig. 3" or "图3")
            for pat in _IN_TEXT_MENTION_PATTERNS:
                m = pat.search(sent_clean)
                if m and m.group(1) == fig_num:
                    found.append(sent_clean)
                    break
            else:
                # Fallback: simple substring check for the figure number
                if fig_no in sent_clean or f"Fig.{fig_num}" in sent_clean or f"Fig. {fig_num}" in sent_clean:
                    found.append(sent_clean)

        if found:
            mentions[fig_no] = found

    return mentions


# ==========================================================================
# Post-processing enrichment
# ==========================================================================

def enrich_extracted_images(
    images: list[ExtractedImage],
    full_text: str = "",
    doc: fitz.Document | None = None,
    pdf_path: str = "",
) -> list[ExtractedImage]:
    """Enrich a list of ExtractedImage objects with additional metadata.

    For each image, extracts:
    - figure_number: from caption text
    - before_text / after_text: surrounding text on the page
    - section_title: nearest section heading above the image
    - mentioned_by: in-text reference sentences from full_text

    Args:
        images: List of ExtractedImage objects from extract_images().
        full_text: Complete paper text (for in-text mention detection).
        doc: Optional already-opened fitz.Document (avoids re-opening PDF).
        pdf_path: Path to PDF (used if doc is not provided).

    Returns the same list (mutated in-place, also returned for convenience).
    """
    if not images:
        return images

    # Open PDF if needed for before/after text and section extraction
    should_close = False
    if doc is None and pdf_path:
        try:
            doc = fitz.open(pdf_path)
            should_close = True
        except Exception:
            doc = None

    # Step 1: Extract figure numbers from captions
    for img in images:
        img.figure_number = _extract_figure_number(img.caption_text or img.all_caption_context)
        if not img.figure_number:
            # Try from filename as last resort (never reliable, skip)
            pass

    # Step 2: Collect all figure numbers for mention detection
    fig_nums = [img.figure_number for img in images if img.figure_number]
    mentions_map: dict[str, list[str]] = {}
    if full_text and fig_nums:
        mentions_map = _find_in_text_mentions(full_text, fig_nums)

    # Step 3: Per-page enrichment (surrounding text + section title)
    for img in images:
        # In-text mentions
        if img.figure_number and img.figure_number in mentions_map:
            img.mentioned_by = mentions_map[img.figure_number]

        # Surrounding text and section title (need PDF access)
        if doc is not None and img.page_num <= doc.page_count:
            try:
                page = doc[img.page_num - 1]  # 0-indexed
                img_list = page.get_images(full=True)

                # Find this image's bbox
                for img_info in img_list:
                    xref = img_info[0]
                    try:
                        base = doc.extract_image(xref)
                    except Exception:
                        continue
                    if hashlib.md5(base["image"]).hexdigest() == img.img_hash:
                        rects = page.get_image_rects(img_info)
                        if rects:
                            bbox = (rects[0].x0, rects[0].y0, rects[0].x1, rects[0].y1)
                            img.bbox = bbox

                            # Surrounding text
                            before, after = _extract_surrounding_text(page, bbox)
                            img.before_text = before
                            img.after_text = after

                            # Section title
                            img.section_title = _find_section_title(page, bbox)
                        break
            except Exception:
                pass

    if should_close and doc is not None:
        doc.close()

    return images



# ===========================================================================
# Caption-group merging
# ===========================================================================

def _rect_area(rect: tuple[float, float, float, float] | None) -> float:
    if not rect:
        return 0.0
    x0, y0, x1, y1 = rect
    return max(0.0, x1 - x0) * max(0.0, y1 - y0)


def _rect_contains(outer: tuple[float, float, float, float], inner: tuple[float, float, float, float], tol: float = 2.0) -> bool:
    return (
        outer[0] <= inner[0] + tol and
        outer[1] <= inner[1] + tol and
        outer[2] >= inner[2] - tol and
        outer[3] >= inner[3] - tol
    )


def _union_rect(rects: list[tuple[float, float, float, float]]) -> tuple[float, float, float, float] | None:
    rects = [r for r in rects if r]
    if not rects:
        return None
    return (
        min(r[0] for r in rects),
        min(r[1] for r in rects),
        max(r[2] for r in rects),
        max(r[3] for r in rects),
    )


def _normalize_caption_key(caption: str) -> str:
    return re.sub(r'\s+', ' ', str(caption or '').strip()).lower()


def _merge_caption_matched_images(
    images: list[ExtractedImage],
    doc: fitz.Document,
    output_dir: str,
) -> list[ExtractedImage]:
    """Merge/suppress fragmented PDF XObjects that share one real caption.

    Many journal PDFs store one visible figure as several low-level image
    XObjects.  If each fragment is matched to the same caption, the old pipeline
    could insert only a fragment (for example half of a research-framework
    diagram).  This step groups images by ``page + figure number + caption`` and
    keeps the complete object when one bbox covers the whole group; otherwise it
    renders the union of the grouped bboxes as a single page crop.
    """
    if not images or doc is None:
        return images

    groups: dict[tuple[int, str, str], list[ExtractedImage]] = {}
    passthrough: list[ExtractedImage] = []
    for img in images:
        caption = img.caption_text or img.caption_text_below or img.caption_text_above or ''
        fig_no = img.figure_number or _extract_figure_number(caption)
        if caption and fig_no and img.bbox:
            groups.setdefault((img.page_num, fig_no, _normalize_caption_key(caption)), []).append(img)
        else:
            passthrough.append(img)

    merged: list[ExtractedImage] = list(passthrough)
    for (page_num, fig_no, _caption_key), group in groups.items():
        if len(group) == 1:
            merged.append(group[0])
            continue

        rects = [img.bbox for img in group if img.bbox]
        union = _union_rect(rects)  # type: ignore[arg-type]
        if union is None or page_num > doc.page_count:
            merged.extend(group)
            continue

        # Prefer an existing full object if it already covers the whole figure;
        # this preserves the PDF's native resolution.
        best = max(group, key=lambda img: (_rect_area(img.bbox), img.area))
        if best.bbox and _rect_contains(best.bbox, union):
            best.bbox = union
            if not best.figure_number:
                best.figure_number = fig_no
            merged.append(best)
            continue

        # Otherwise render a single crop covering all fragments.
        try:
            page = doc[page_num - 1]
            page_rect = page.rect
            clip = fitz.Rect(union)
            clip.x0 = max(page_rect.x0, clip.x0 - 2)
            clip.y0 = max(page_rect.y0, clip.y0 - 2)
            clip.x1 = min(page_rect.x1, clip.x1 + 2)
            clip.y1 = min(page_rect.y1, clip.y1 + 2)
            pix = page.get_pixmap(matrix=fitz.Matrix(4, 4), clip=clip, alpha=False)
            image_bytes = pix.tobytes('png')
            img_hash = hashlib.md5(image_bytes).hexdigest()
            safe_no = re.sub(r'[^0-9A-Za-z一-鿿]+', '', fig_no) or 'figure'
            filename = f"page{page_num:02d}_{safe_no}_merged_{img_hash[:8]}.png"
            filepath = os.path.join(output_dir, filename)
            with open(filepath, 'wb') as f:
                f.write(image_bytes)

            rep = max(group, key=lambda img: len(img.caption_text or img.all_caption_context))
            before, after = _extract_surrounding_text(page, tuple(clip))
            merged_img = ExtractedImage(
                path=filepath,
                page_num=page_num,
                width=pix.width,
                height=pix.height,
                img_hash=img_hash,
                ext='png',
                caption_text=rep.caption_text,
                caption_text_below=rep.caption_text_below,
                caption_text_above=rep.caption_text_above,
                figure_number=fig_no,
                section_title=_find_section_title(page, tuple(clip)),
                before_text=before,
                after_text=after,
                mentioned_by=list(rep.mentioned_by),
                bbox=(clip.x0, clip.y0, clip.x1, clip.y1),
            )
            merged.append(merged_img)
        except Exception as exc:
            print(f"[image_extractor] Could not merge {fig_no} on page {page_num}: {exc}")
            merged.append(best)

    merged.sort(key=lambda img: (img.page_num, img.bbox[1] if img.bbox else 0, Path(img.path).name))
    return merged

# ==========================================================================
# Main extraction function
# ==========================================================================

def extract_images(
    pdf_path: str,
    output_dir: str,
    min_area: int = MIN_IMAGE_AREA_PX,
) -> list[ExtractedImage]:
    """Extract all images from a PDF file.

    - Deduplicates by md5 hash
    - Filters out images smaller than min_area (pixels²)
    - Captures nearby text as figure captions for classification
    - Extracts enhanced metadata (figure number, section, surrounding text)
    - Saves images to output_dir

    Args:
        pdf_path: Path to the PDF file.
        output_dir: Directory to save extracted images.
        min_area: Minimum pixel area to keep (default 5000).

    Returns:
        List of ExtractedImage objects sorted by page_num.
    """
    os.makedirs(output_dir, exist_ok=True)

    seen_hashes: set[str] = set()
    images: list[ExtractedImage] = []
    duplicate_count = 0
    filtered_count = 0

    try:
        doc = fitz.open(pdf_path)
    except Exception as e:
        print(f"[image_extractor] Cannot open PDF: {e}")
        return []

    # Extract full text for later enrichment
    full_text_parts = []
    for page_num in range(doc.page_count):
        full_text_parts.append(doc[page_num].get_text())
    full_text = "\n".join(full_text_parts)

    try:
        for page_num in range(doc.page_count):
            page = doc[page_num]
            img_list = page.get_images(full=True)

            # Get page text for caption extraction
            page_text = page.get_text()

            for img_index, img_info in enumerate(img_list):
                xref = img_info[0]

                try:
                    base_image = doc.extract_image(xref)
                except Exception:
                    continue

                image_bytes = base_image["image"]
                w, h = base_image["width"], base_image["height"]

                # Deduplicate by md5
                img_hash = hashlib.md5(image_bytes).hexdigest()
                if img_hash in seen_hashes:
                    duplicate_count += 1
                    continue
                seen_hashes.add(img_hash)

                # Filter by minimum area
                if w * h < min_area:
                    filtered_count += 1
                    continue

                # Determine extension
                ext = base_image["ext"]
                if ext not in ("png", "jpeg", "jpg"):
                    ext = "png"

                filename = f"page{page_num + 1:02d}_img{img_index:02d}_{img_hash[:8]}.{ext}"
                filepath = os.path.join(output_dir, filename)

                with open(filepath, "wb") as f:
                    f.write(image_bytes)

                # --- Extract figure caption from surrounding text ---
                img_rect = page.get_image_rects(img_info)
                bbox = None
                if img_rect:
                    bbox = (img_rect[0].x0, img_rect[0].y0, img_rect[0].x1, img_rect[0].y1)
                    cap_best, cap_below, cap_above = _extract_image_captions(
                        page, bbox, page_text,
                    )
                else:
                    cap_best, cap_below, cap_above = "", "", ""

                # --- Build ExtractedImage with basic metadata ---
                img_obj = ExtractedImage(
                    path=filepath,
                    page_num=page_num + 1,
                    width=w,
                    height=h,
                    img_hash=img_hash,
                    ext=ext,
                    caption_text=cap_best,
                    caption_text_below=cap_below,
                    caption_text_above=cap_above,
                    bbox=bbox,
                )

                # --- Enhanced metadata (inline for efficiency) ---
                img_obj.figure_number = _extract_figure_number(
                    cap_best or cap_below or cap_above
                )
                if bbox:
                    before, after = _extract_surrounding_text(page, bbox)
                    img_obj.before_text = before
                    img_obj.after_text = after
                    img_obj.section_title = _find_section_title(page, bbox)

                images.append(img_obj)

    except Exception as e:
        print(f"[image_extractor] Error during extraction: {e}")

    # --- Post-extraction: caption-bbox figure number assignment ---
    # Never infer figure identity from arbitrary full-page mentions.
    _assign_figure_numbers_by_bbox(images, doc)

    # Merge/suppress fragmented XObjects that were matched to the same caption,
    # so the inserted figure is complete rather than a partial PDF fragment.
    images = _merge_caption_matched_images(images, doc, output_dir)

    # --- Post-extraction: in-text mention detection ---
    fig_nums = [img.figure_number for img in images if img.figure_number]
    if full_text and fig_nums:
        mentions_map = _find_in_text_mentions(full_text, fig_nums)
        for img in images:
            if img.figure_number and img.figure_number in mentions_map:
                img.mentioned_by = mentions_map[img.figure_number]

    doc.close()

    if duplicate_count or filtered_count:
        print(f"[image_extractor] {len(images)} images kept, "
              f"{duplicate_count} duplicates removed, "
              f"{filtered_count} too-small filtered")

    # Sort by page number, then by image position
    images.sort(key=lambda img: (img.page_num, Path(img.path).name))

    return images


def get_image_preview_info(images: list[ExtractedImage]) -> str:
    """Generate a text summary of extracted images for LLM context."""
    lines = []
    for img in images:
        fname = os.path.basename(img.path)
        parts = [f"[{fname}] Page {img.page_num}, {img.width}×{img.height}px"]
        if img.figure_number:
            parts.append(f"{img.figure_number}")
        if img.caption_text:
            cap = img.caption_text[:80].replace("\n", " ")
            parts.append(f'caption="{cap}"')
        if img.section_title:
            parts.append(f'section="{img.section_title}"')
        lines.append("  - " + ", ".join(parts))
    return "\n".join(lines)
