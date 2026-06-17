"""
Text utilities: language detection, cleaning, truncation.
"""
import re


def is_chinese(text: str) -> bool:
    """Check if text is predominantly Chinese."""
    chinese_chars = len(re.findall(r'[一-鿿]', text))
    total_chars = len(re.sub(r'\s', '', text))
    if total_chars == 0:
        return False
    return chinese_chars / total_chars > 0.3


def detect_paper_language(text: str) -> str:
    """Detect paper language: 'zh' or 'en'."""
    return "zh" if is_chinese(text) else "en"


def clean_text(text: str) -> str:
    """Clean extracted PDF text: normalize whitespace, remove garbage."""
    # Replace multiple newlines with at most double newline
    text = re.sub(r'\n{3,}', '\n\n', text)
    # Remove non-printable characters except common whitespace
    text = re.sub(r'[^\S\n\r]', ' ', text)
    # Fix common PDF extraction artifacts
    text = re.sub(r'-\n(\w)', r'\1', text)  # Dehyphenate line-break words
    # Normalize spaces
    text = re.sub(r' {2,}', ' ', text)
    # Remove page number artifacts (simple heuristic)
    text = re.sub(r'\n\s*\d{1,4}\s*\n', '\n', text)
    return text.strip()


def truncate_for_context(text: str, max_chars: int = 80000) -> str:
    """Truncate paper text to fit LLM context window.
    Prioritizes keeping: Abstract, Introduction, Methods, Results,
    AND especially Discussion/Conclusion (which contain limitations).
    Strategy: keep head (70%) + tail (30%) when truncation is needed.
    """
    if len(text) <= max_chars:
        return text

    # Key sections to prioritize (both Chinese and English)
    priority_markers = [
        "abstract", "introduction", "method", "result", "discussion", "conclusion",
        "摘要", "引言", "绪论", "方法", "结果", "讨论", "结论",
        "研究区", "数据", "模型", "分析",
    ]
    # High-priority tail markers (discussion/conclusion — must preserve)
    tail_markers = [
        "discussion", "conclusion", "limitation", "outlook", "future",
        "讨论", "结论", "局限", "不足", "展望", "建议",
    ]

    # Find section boundaries
    lines = text.split('\n')
    sections: dict[str, list[str]] = {}
    current_section = "preamble"
    sections[current_section] = []

    for line in lines:
        line_lower = line.lower().strip()
        matched = False
        for marker in priority_markers + tail_markers:
            if marker in line_lower and len(line.strip()) < 80:
                current_section = line.strip()
                if current_section not in sections:
                    sections[current_section] = []
                matched = True
                break
        sections[current_section].append(line)

    # Separate head (preamble + key sections) and tail (discussion/conclusion)
    head_sections = []
    tail_sections = []
    for sec_name, sec_lines in sections.items():
        sec_text = '\n'.join(sec_lines)
        is_tail = any(m in sec_name.lower() for m in tail_markers)
        if is_tail:
            tail_sections.append(sec_text)
        else:
            head_sections.append(sec_text)

    # Allocate: ~70% to head, ~30% to tail (but tail gets at least 5000 chars)
    tail_budget = max(5000, int(max_chars * 0.30))
    head_budget = max_chars - tail_budget

    result = '\n\n'.join(head_sections)
    if len(result) > head_budget:
        # Trim head sections proportionally from the middle
        result = result[:head_budget]

    tail_text = '\n\n'.join(tail_sections)
    if len(tail_text) > tail_budget:
        # Trim tail from the beginning (keep the end — closest to limitations)
        tail_text = tail_text[-tail_budget:]

    result += '\n\n' + tail_text

    return result[:max_chars]


def remove_references_section(text: str) -> str:
    """Attempt to remove the References/Bibliography section to save context."""
    # Common reference section headers
    ref_markers = [
        r'\nreferences?\s*\n', r'\nbibliography\s*\n',
        r'\n参考文献\s*\n', r'\n【参考文献】\s*\n',
        r'\nREFERENCES\s*\n', r'\nBibliography\s*\n',
    ]
    for marker in ref_markers:
        match = re.search(marker, text, re.IGNORECASE)
        if match:
            text = text[:match.start()]
            break
    return text
