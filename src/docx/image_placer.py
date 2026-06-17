"""
Image placement: inserts classified images into the docx near relevant sections.
Uses body-children reordering for reliable placement (avoids addnext reparenting bugs).
"""
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Inches, Pt, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pathlib import Path
from PIL import Image

from src.llm.image_classifier import ClassifiedImage, CATEGORY_TO_SECTION


# Maximum width for inserted images (in inches, A4 page with margins)
MAX_IMAGE_WIDTH_INCHES = 5.5


def _find_best_paragraph(
    doc: Document,
    target_section: str,
    category: str,
) -> int:
    """Find the best paragraph index to insert an image near.

    Returns the paragraph index AFTER which to insert the image.
    """
    section_keywords = {
        "数据来源与处理": ["数据来源", "数据处理", "研究数据", "数据采集"],
        "研究框架": ["研究框架", "分析框架", "概念模型", "Framework"],
        "技术路线": ["技术路线", "技术流程", "流程图", "技术"],
        "模型构建": ["模型构建", "Model", "XGBoost", "Bayesian", "FLUS", "神经网络"],
        "结果分析": ["结果分析", "分析结果", "模拟结果", "精度验证", "Result"],
    }

    # Collect keyword candidates
    keywords = section_keywords.get(target_section, [target_section])

    # First pass: exact match on first meaningful keyword
    primary_kw = keywords[0] if keywords else target_section
    for i, para in enumerate(doc.paragraphs):
        text = para.text
        if primary_kw in text and len(text.strip()) > 5:
            return i

    # Second pass: try other keywords
    for kw in keywords[1:]:
        for i, para in enumerate(doc.paragraphs):
            text = para.text
            if kw in text and len(text.strip()) > 3:
                return i

    # Fallback: find section anchors
    section_anchor_texts = {
        "数据来源与处理": "四、核心内容分析",
        "研究框架": "四、核心内容分析",
        "技术路线": "四、核心内容分析",
        "模型构建": "四、核心内容分析",
        "结果分析": "五、结论与讨论",
    }
    anchor_text = section_anchor_texts.get(target_section, "四、核心内容分析")
    for i, para in enumerate(doc.paragraphs):
        if anchor_text in para.text:
            return i + 1

    # Absolute fallback
    return 58


def insert_images(
    doc: Document,
    classified_images: list[ClassifiedImage],
) -> Document:
    """Insert classified images into the document near relevant sections.

    Strategy:
    1. Create image paragraphs at the end of the document using doc.add_paragraph()
       (this properly handles image embedding via python-docx's API).
    2. Reorder document body children to place images at correct positions.

    This avoids the fragile add-then-move pattern that can cause images to
    disappear from the saved document.
    """
    if not classified_images:
        return doc

    # Sort images: put framework/roadmap first, results later
    priority_order = {
        "study_area_map": 0,
        "research_framework": 1,
        "technical_roadmap": 2,
        "model_structure": 3,
        "core_result": 4,
        "other": 5,
    }
    sorted_images = sorted(
        classified_images,
        key=lambda c: (priority_order.get(c.category, 99), c.filename),
    )

    # === Phase 1: Create image paragraphs at end of document ===
    # Track: (ref_paragraph_element, [image_paragraph_element, caption_paragraph_element])
    insertion_plan: list[tuple, list] = []
    created_image_elems = set()
    inserted_count = 0

    for class_img in sorted_images:
        if not class_img.is_keep and class_img.category != "other":
            continue

        image_path = Path(class_img.image_path)
        if not image_path.exists():
            print(f"[image_placer] Image not found: {image_path}")
            continue

        # Determine target position
        section = class_img.target_section or CATEGORY_TO_SECTION.get(
            class_img.category, "核心内容分析"
        )
        after_idx = _find_best_paragraph(doc, section, class_img.category)

        try:
            ref_elem = doc.paragraphs[after_idx]._element

            # Prepare image: convert to proper PNG for embedding
            img = Image.open(str(image_path))
            w_px, h_px = img.size
            if img.mode not in ('RGB', 'RGBA'):
                img = img.convert('RGB')

            # Resize very large images
            max_px = 2000
            if w_px > max_px or h_px > max_px:
                ratio = min(max_px / w_px, max_px / h_px)
                new_w, new_h = int(w_px * ratio), int(h_px * ratio)
                img = img.resize((new_w, new_h), Image.LANCZOS)

            # Save as temp PNG for embedding
            png_path = str(image_path).rsplit('.', 1)[0] + '_embed.png'
            img.save(png_path, 'PNG')

            # Create image paragraph at end of document
            img_para = doc.add_paragraph()
            img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = img_para.add_run()
            run.add_picture(
                png_path,
                width=Inches(MAX_IMAGE_WIDTH_INCHES),
            )

            # Clean up temp file
            if Path(png_path).exists():
                Path(png_path).unlink()

            created_image_elems.add(img_para._element)

            # Create caption paragraph if available
            cap_elem = None
            if class_img.caption:
                caption_text = class_img.caption.strip()
                # Clean up caption (remove journal headers, page numbers, etc.)
                if len(caption_text) > 200:
                    caption_text = caption_text[:200]

                cap_para = doc.add_paragraph()
                cap_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cap_run = cap_para.add_run(f"图 {caption_text}")
                cap_run.font.size = Pt(9)
                cap_run.font.italic = True
                cap_elem = cap_para._element
                created_image_elems.add(cap_elem)

            # Store plan
            elems = [img_para._element]
            if cap_elem is not None:
                elems.append(cap_elem)
            insertion_plan.append((ref_elem, elems))
            inserted_count += 1

        except Exception as e:
            print(f"[image_placer] Error inserting image {image_path.name}: {e}")
            continue

    # === Phase 2: Reorder body children ===
    if insertion_plan:
        body = doc.element.body
        children = list(body)

        # Build lookup: ref_element -> [elements to insert after it]
        insert_after: dict = {}
        for ref_elem, elems in insertion_plan:
            if ref_elem not in insert_after:
                insert_after[ref_elem] = []
            insert_after[ref_elem].extend(elems)

        # Rebuild children list in correct order
        new_children = []
        for child in children:
            if child in created_image_elems:
                # Skip image paragraphs (they were added at the end),
                # we'll insert them at the right places
                continue
            new_children.append(child)
            # Insert any images that should follow this paragraph
            if child in insert_after:
                new_children.extend(insert_after[child])

        # Apply new order
        body[:] = new_children

    if inserted_count > 0:
        print(f"[image_placer] Inserted {inserted_count} images into document")

    return doc


def get_section_image_map(
    classified_images: list[ClassifiedImage],
) -> dict[str, list[ClassifiedImage]]:
    """Group classified images by their target section."""
    section_map: dict[str, list[ClassifiedImage]] = {}
    for c in classified_images:
        section = c.target_section or "其他"
        if section not in section_map:
            section_map[section] = []
        section_map[section].append(c)
    return section_map
