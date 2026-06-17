"""Reading-note word-count control.

The setting only targets the final reading note.  It is injected into the
structured extraction prompt so the long fields used by the reading note are
expanded or compressed consistently.  Group meeting report generation is not
asked to follow these length targets.
"""
from __future__ import annotations

import os
import re


def _env_first(*names: str) -> str:
    for name in names:
        value = os.getenv(name, "").strip()
        if value:
            return value
    return ""


def normalize_mode(value: str) -> str:
    """Normalize UI/CLI length mode names."""
    text = (value or "").strip().lower()
    mapping = {
        "compact": "compact",
        "short": "compact",
        "精简": "compact",
        "精简版": "compact",
        "1200-2500": "compact",
        "1200—2500": "compact",
        "standard": "standard",
        "normal": "standard",
        "标准": "standard",
        "标准版": "standard",
        "2500-4500": "standard",
        "2500—4500": "standard",
        "detailed": "detailed",
        "long": "detailed",
        "detail": "detailed",
        "详细": "detailed",
        "详细版": "detailed",
        "4500-9000": "detailed",
        "4500—9000": "detailed",
        "custom": "custom",
        "自定义": "custom",
        "自定义字数": "custom",
    }
    return mapping.get(text, text or "standard")


def _parse_int(value: str, default: int = 0) -> int:
    if not value:
        return default
    m = re.search(r"\d{3,5}", str(value))
    if not m:
        return default
    try:
        return int(m.group(0))
    except Exception:
        return default


def clamp_custom_words(value: int | None, default: int = 3500) -> int:
    """Clamp custom reading-note target words to the supported range."""
    try:
        n = int(value if value is not None else default)
    except Exception:
        n = default
    return max(1200, min(9000, n))


def get_length_bounds(mode: str | None = None, custom_words: int | None = None) -> tuple[int, int, int]:
    """Return (low, target, high) for the final visible reading-note scale."""
    if mode is None:
        mode, env_custom = get_wordcount_settings()
        if custom_words is None:
            custom_words = env_custom
    mode = normalize_mode(mode or "standard")
    if mode == "compact":
        return 1200, 1800, 2500
    if mode == "detailed":
        return 4500, 6500, 9000
    if mode == "custom":
        n = clamp_custom_words(custom_words, 3500)
        return max(1200, int(n * 0.85)), n, min(9000, int(n * 1.15))
    return 2500, 3500, 4500


def _char_count(text: str) -> int:
    """Approximate visible Chinese/academic word scale."""
    if not text:
        return 0
    text = str(text)
    cjk = re.findall(r"[\u4e00-\u9fff]", text)
    alnum_tokens = re.findall(r"[A-Za-z0-9][A-Za-z0-9_\-\.]*", text)
    return len(cjk) + sum(max(1, min(8, len(t) // 4 + 1)) for t in alnum_tokens)


def _as_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, dict):
        return "\n".join(f"{k}：{_as_text(v)}" for k, v in value.items())
    if isinstance(value, list):
        return "\n".join(_as_text(v) for v in value)
    return str(value)


def _visible_structure_text(value) -> str:
    """Approximate how structure_parts are rendered in content_filler.py."""
    if not isinstance(value, list):
        return _as_text(value)
    out: list[str] = []
    for i, part in enumerate(value):
        if not isinstance(part, dict):
            out.append(_as_text(part))
            continue
        label = part.get("label", f"第{i+1}部分")
        title = part.get("title", "")
        out.append(f"{label} {title}".strip())
        subs = part.get("subsections", [])
        if isinstance(subs, list) and subs:
            out.extend(_as_text(x) for x in subs)
        else:
            out.append(str(part.get("summary", "")))
    return "\n".join(x for x in out if str(x).strip())


def estimate_reading_note_chars(extraction) -> int:
    """Estimate final visible reading-note length from fields actually written.

    The estimate mirrors ``content_filler.fill_reading_note``: it counts basic
    info, article summary, visible structure subsections, and Part 4 conclusion
    fields. Fields used only for image/report context are intentionally excluded
    so the audit does not falsely believe a detailed note is long enough.
    """
    get = extraction.get if hasattr(extraction, "get") else lambda k, d="": extraction.get(k, d) if isinstance(extraction, dict) else d
    fields = [
        "title", "journal_name", "journal_intro", "authors", "affiliations",
        "keywords", "data_sources", "analysis_methods", "main_content",
        "research_background", "research_significance", "research_methods",
        "research_findings", "core_conclusions", "theoretical_contributions",
        "practical_contributions", "policy_suggestions", "limitations", "future_outlook",
    ]
    total = 0
    for f in fields:
        total += _char_count(_as_text(get(f, "")))
    total += _char_count(_visible_structure_text(get("structure_parts", [])))
    return total


def should_adjust_extraction(extraction, tolerance: float = 0.08) -> tuple[bool, str, int, int, int]:
    """Return whether extraction should be expanded/compressed before Word export."""
    mode, custom_words = get_wordcount_settings()
    low, target, high = get_length_bounds(mode, custom_words)
    n = estimate_reading_note_chars(extraction)
    if n < int(low * (1 - tolerance)):
        return True, "expand", n, low, high
    if n > int(high * (1 + tolerance)):
        return True, "compress", n, low, high
    return False, "ok", n, low, high


def build_length_repair_prompt(extraction, paper_text: str, action: str, current_chars: int) -> str:
    """Prompt used for a second pass when the first JSON misses the target range."""
    import json
    mode, custom_words = get_wordcount_settings()
    low, target, high = get_length_bounds(mode, custom_words)
    current_json = extraction.to_dict() if hasattr(extraction, "to_dict") else dict(extraction)
    if action == "expand":
        direction = (
            f"当前预计只有约{current_chars}字，低于{low}—{high}字要求。"
            f"请扩写到约{target}字，至少达到{low}字。"
        )
        focus = (
            "重点扩写 research_background、research_significance、research_findings、"
            "structure_parts 各部分 summary/subsections、core_conclusions、limitations、"
            "future_outlook。每个小节要补足论文中的背景、数据、方法步骤、关键结果、"
            "机制解释和局限，不要只增加套话。"
        )
    else:
        direction = (
            f"当前预计约{current_chars}字，高于{low}—{high}字要求。"
            f"请压缩到约{target}字，但保留核心数据和结论。"
        )
        focus = "压缩重复背景、泛泛讨论和过长条目，保留关键数据、方法和结论。"

    return f"""你正在修正一份论文阅读笔记的结构化 JSON，使最终 Word【阅读笔记】符合字数档位。

## 字数要求
{direction}
允许范围：{low}—{high}字。这里只控制阅读笔记，不控制组会汇报。

## 修改重点
{focus}

## 重要规则
1. 必须输出完整 VALID JSON，字段结构与原 JSON 保持一致，不要输出 Markdown 代码块之外的解释。
2. 不要编造论文没有的信息；可以基于论文原文把已有内容讲完整、讲具体。
3. 英文论文的可见内容继续翻译为中文；期刊名和作者可保留原文。
4. 不要只扩写标题、关键词、作者单位等短字段；必须主要调整正文长字段。
5. structure_parts 必须保持第一部分到第四部分，每部分保留 label/title/summary/subsections。

## 论文原文片段
{paper_text[:16000]}

## 当前 JSON
{json.dumps(current_json, ensure_ascii=False, indent=2)}
"""


def get_wordcount_settings() -> tuple[str, int | None]:
    """Read word-count settings from environment.

    Several variable names are accepted for backward compatibility, but the
    official names used by the web UI and CLI are:
      - PRA_NOTE_LENGTH_MODE
      - PRA_NOTE_CUSTOM_WORDS
    """
    mode = normalize_mode(_env_first(
        "PRA_NOTE_LENGTH_MODE",
        "PAPER_NOTE_LENGTH_MODE",
        "PAPER_NOTE_WORDCOUNT_MODE",
        "READING_NOTE_LENGTH_MODE",
        "NOTE_LENGTH_MODE",
    ))
    custom_raw = _env_first(
        "PRA_NOTE_CUSTOM_WORDS",
        "PAPER_NOTE_CUSTOM_WORDS",
        "PAPER_NOTE_WORDCOUNT_CUSTOM",
        "READING_NOTE_CUSTOM_WORDS",
        "NOTE_CUSTOM_WORDS",
    )
    custom = _parse_int(custom_raw, 0) or None
    if mode == "custom":
        custom = clamp_custom_words(custom)
    return mode, custom


def build_wordcount_instruction(mode: str | None = None, custom_words: int | None = None) -> str:
    """Build a strong instruction for reading-note length control.

    "字数" means the visible Chinese-body scale in the final Word reading note,
    not JSON token count.  This override is needed because older base prompts
    contain many small per-field limits such as ≤120字.
    """
    if mode is None:
        mode, env_custom = get_wordcount_settings()
        if custom_words is None:
            custom_words = env_custom
    mode = normalize_mode(mode or "standard")

    if mode == "compact":
        target = "1200—2500字"
        profile = (
            "精简版：总字数控制在1200—2500字；只保留论文最核心的信息。"
            "文章概要每项约50—90字；三、文章结构每部分2—3个小标题，"
            "每个小标题正文约40—80字；核心结论3条左右。"
        )
    elif mode == "detailed":
        target = "4500—9000字"
        profile = (
            "详细版：总字数必须至少达到4500字，建议约6500字，最高不超过9000字；"
            "需要充分展开研究背景、数据来源、方法路径、结果解释、机制讨论、贡献、局限和展望。"
            "文章概要每项约160—300字；三、文章结构每部分4—7个小标题，"
            "每个小标题正文约160—320字；核心结论、研究发现、局限展望要写得更完整，"
            "尽量保留关键数据、模型参数、空间/时间差异和机制解释。"
        )
    elif mode == "custom":
        n = clamp_custom_words(custom_words, 3500)
        low = max(1200, int(n * 0.85))
        high = min(9000, int(n * 1.15))
        target = f"约{n}字（允许范围{low}—{high}字）"
        profile = (
            f"自定义版：最终阅读笔记目标为约{n}字，允许范围{low}—{high}字。"
            "请根据目标字数整体调节各字段详略：字数较少时压缩背景和讨论，"
            "字数较多时扩展文章结构、研究发现、核心结论与局限展望。"
        )
    else:
        target = "2500—4500字"
        profile = (
            "标准版：总字数控制在2500—4500字；内容应完整但不过度铺陈。"
            "文章概要每项约80—150字；三、文章结构每部分3—4个小标题，"
            "每个小标题正文约70—140字；核心结论3—5条。"
        )

    return f"""

## 阅读笔记字数控制（最高优先级，覆盖前文所有旧的字数限制）

本次选择的阅读笔记长度为：{target}。
{profile}

执行要求：
1. 这里的字数只约束最终 Word【阅读笔记】中可见中文正文的大致规模，不要求组会汇报按此字数生成。
2. 不要只改 `one_sentence_summary`、关键词或标题；必须通过 `research_background`、`research_significance`、`research_methods`、`research_findings`、`structure_parts`、`core_conclusions`、`limitations`、`future_outlook` 等长字段整体扩写或压缩。
3. 前文 schema 中出现的“≤80字”“≤120字”“50—100字”“目标3000—5000字”等旧限制，在本次任务中全部服从这里的长度档位。
4. 如果选择详细版，第一次输出就必须按详细版扩写，不得停留在标准版约3000—4000字。
5. 仍然必须保持 JSON 有效、编号层级正确、不要编造论文没有的信息。
6. 英文论文除期刊名和作者外，最终可见内容仍应翻译成中文；专业缩写可保留英文并配中文解释。
""".strip()


def apply_wordcount_env(mode: str | None = None, custom_words: int | None = None) -> None:
    """Apply CLI/UI word-count options to environment variables."""
    if mode:
        os.environ["PRA_NOTE_LENGTH_MODE"] = normalize_mode(mode)
    elif not os.getenv("PRA_NOTE_LENGTH_MODE"):
        os.environ["PRA_NOTE_LENGTH_MODE"] = "standard"

    active_mode = normalize_mode(os.getenv("PRA_NOTE_LENGTH_MODE", "standard"))
    if active_mode == "custom":
        os.environ["PRA_NOTE_CUSTOM_WORDS"] = str(clamp_custom_words(custom_words, 3500))
    elif custom_words is not None:
        # Keep the value available for callers that switch to custom later, but
        # do not let it affect compact/standard/detailed modes.
        os.environ["PRA_NOTE_CUSTOM_WORDS"] = str(clamp_custom_words(custom_words, 3500))


def enable_wordcount_control() -> None:
    """Patch DeepSeek/OpenAI-compatible structured extraction once."""
    from src.llm import client as client_mod

    original = getattr(client_mod, "extract_structured_info", None)
    if original is None or getattr(original, "_pra_wordcount_patched", False):
        return

    def wrapped_extract_structured_info(client, paper_text: str, system_prompt: str, *args, **kwargs):
        mode, custom_words = get_wordcount_settings()
        instruction = build_wordcount_instruction(mode, custom_words)
        enhanced_system_prompt = f"{system_prompt}\n\n{instruction}" if system_prompt else instruction
        enhanced_paper_text = (
            f"【本次阅读笔记长度要求】\n{instruction}\n\n"
            f"【论文原文】\n{paper_text}"
        )
        return original(client, enhanced_paper_text, enhanced_system_prompt, *args, **kwargs)

    wrapped_extract_structured_info._pra_wordcount_patched = True  # type: ignore[attr-defined]
    client_mod.extract_structured_info = wrapped_extract_structured_info
