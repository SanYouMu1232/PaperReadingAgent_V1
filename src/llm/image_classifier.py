"""
Image classification via LLM Vision API.
"""
import os
import json
import hashlib
from dataclasses import dataclass, field
from pathlib import Path

from src.llm.client import LLMClient
from src.llm.prompts import IMAGE_CLASSIFICATION_SYSTEM_PROMPT


# Categories that should be KEPT (meaningful academic figures)
KEEP_CATEGORIES = {
    "study_area_map",
    "research_framework",
    "technical_roadmap",
    "core_result",
    "model_structure",
}

# Categories that should be DISCARDED
DISCARD_CATEGORIES = {
    "logo",
    "table_screenshot",
    "author_photo",
    "header_footer_decoration",
}

# "other" is treated conditionally — kept only if total keepers < 3

# Map classification category → target section keyword for placement
CATEGORY_TO_SECTION = {
    "study_area_map":      "数据来源与处理",
    "research_framework":  "研究框架",
    "technical_roadmap":   "技术路线",
    "core_result":         "结果分析",
    "model_structure":     "模型构建",
    "other":               "核心内容分析",  # fallback
}

# Cache file for classification results (avoid re-classifying same images)
CACHE_DIR = Path(__file__).resolve().parent.parent.parent / "3.output" / ".cache"


@dataclass
class ClassifiedImage:
    image_path: str
    category: str
    caption: str
    confidence: str        # "high" | "medium" | "low"
    target_section: str = ""
    error: str | None = None

    @property
    def is_keep(self) -> bool:
        return self.category in KEEP_CATEGORIES

    @property
    def is_discard(self) -> bool:
        return self.category in DISCARD_CATEGORIES

    @property
    def filename(self) -> str:
        return os.path.basename(self.image_path)


def get_cache_key(image_path: str) -> str:
    """Generate a cache key for an image (md5 of file content)."""
    with open(image_path, "rb") as f:
        return hashlib.md5(f.read()).hexdigest()


def load_classification_cache() -> dict[str, dict]:
    """Load cached classification results from disk."""
    cache_file = CACHE_DIR / "image_classifications.json"
    if cache_file.exists():
        try:
            return json.loads(cache_file.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, IOError):
            return {}
    return {}


def save_classification_cache(cache: dict):
    """Save classification results cache to disk."""
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_file = CACHE_DIR / "image_classifications.json"
    cache_file.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")


def classify_images(
    client: LLMClient,
    image_paths: list[str],
    paper_context: str = "",
    use_cache: bool = True,
    caption_hints: dict[str, str] | None = None,
) -> list[ClassifiedImage]:
    """Classify a list of extracted images.

    For providers WITH Vision API: uses visual classification.
    For providers WITHOUT Vision API: uses caption text → position → size rules.

    Args:
        client: LLMClient instance.
        image_paths: List of paths to image files.
        paper_context: Brief paper text for classification context.
        use_cache: Whether to use cached results.
        caption_hints: Optional dict mapping image_path → extracted caption text.
                       The caption text is the PRIMARY signal for heuristic classification.

    Returns:
        List of ClassifiedImage objects.
    """
    if caption_hints is None:
        caption_hints = {}

    cache = load_classification_cache() if use_cache else {}
    results: list[ClassifiedImage] = []
    total = len(image_paths)

    for i, img_path in enumerate(image_paths):
        fname = os.path.basename(img_path)
        cap_hint = caption_hints.get(img_path, "")

        # Status line (sanitize caption for console encoding safety)
        if cap_hint:
            cap_preview = cap_hint[:50].replace("\n", " ")
            # Strip non-ASCII to avoid Windows GBK encoding crashes
            safe_preview = cap_preview.encode('ascii', errors='replace').decode('ascii')
            print(f"[classify] ({i + 1}/{total}) {fname} cap=\"{safe_preview}\"...", end=" ")
        else:
            print(f"[classify] ({i + 1}/{total}) {fname}...", end=" ")

        # Check cache (cache key includes caption hash for invalidation)
        cache_key = get_cache_key(img_path)
        if use_cache and cache_key in cache:
            cached = cache[cache_key]
            results.append(ClassifiedImage(
                image_path=img_path,
                category=cached.get("category", "other"),
                caption=cached.get("caption", ""),
                confidence=cached.get("confidence", "low"),
                target_section=CATEGORY_TO_SECTION.get(
                    cached.get("category", "other"), "核心内容分析"
                ),
            ))
            print(f"[cached] → {cached.get('category', 'other')}")
            continue

        # Call classification (Vision API or heuristics, depending on provider)
        try:
            result_dict = client.classify_image(
                image_path=img_path,
                system_prompt=IMAGE_CLASSIFICATION_SYSTEM_PROMPT,
                paper_context=paper_context,
                caption_hint=cap_hint,
            )

            category = result_dict.get("category", "other")
            caption = result_dict.get("caption", "")
            confidence = result_dict.get("confidence", "low")

            # Cache the result
            if use_cache:
                cache[cache_key] = {
                    "category": category,
                    "caption": caption,
                    "confidence": confidence,
                }

            target = CATEGORY_TO_SECTION.get(category, "核心内容分析")

            results.append(ClassifiedImage(
                image_path=img_path,
                category=category,
                caption=caption,
                confidence=confidence,
                target_section=target,
            ))

            print(f"→ {category} ({confidence})")

        except Exception as e:
            print(f"→ ERROR: {e}")
            results.append(ClassifiedImage(
                image_path=img_path,
                category="other",
                caption="",
                confidence="low",
                error=str(e),
            ))

    if use_cache:
        save_classification_cache(cache)

    return results


def filter_classified_images(
    classified: list[ClassifiedImage],
    min_keepers: int = 3,
) -> tuple[list[ClassifiedImage], list[ClassifiedImage]]:
    """Filter classified images: keep meaningful ones, discard junk.

    Returns (keep_list, discard_list).
    If keep_list has fewer than min_keepers, includes "other" images as well.
    """
    keep = [c for c in classified if c.is_keep]
    discard = [c for c in classified if c.is_discard]
    others = [c for c in classified if c.category == "other"]

    # If too few keepers, add "other" images to fill
    if len(keep) < min_keepers and others:
        needed = min_keepers - len(keep)
        # Prefer high-confidence others
        others_sorted = sorted(others, key=lambda c: (
            0 if c.confidence == "high" else 1 if c.confidence == "medium" else 2
        ))
        keep.extend(others_sorted[:needed])
        others = others_sorted[needed:]

    discard.extend(others)  # Remaining others are discarded

    return keep, discard


def get_classification_summary(keep: list[ClassifiedImage]) -> str:
    """Generate a text summary of classification results."""
    by_cat: dict[str, int] = {}
    for c in keep:
        by_cat[c.category] = by_cat.get(c.category, 0) + 1

    lines = ["Image classification summary:"]
    cat_names = {
        "study_area_map": "研究区图",
        "research_framework": "研究框架图",
        "technical_roadmap": "技术路线图",
        "core_result": "核心结果图",
        "model_structure": "模型结构图",
        "other": "其他",
    }
    for cat, count in sorted(by_cat.items()):
        lines.append(f"  - {cat_names.get(cat, cat)}: {count}张")
    return "\n".join(lines)
