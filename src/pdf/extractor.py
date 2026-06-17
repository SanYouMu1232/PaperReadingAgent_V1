"""
PDF text extraction using PyMuPDF (fitz).
"""
import fitz
from dataclasses import dataclass, field
from src.utils.text_utils import clean_text


@dataclass
class PageText:
    page_num: int
    text: str


@dataclass
class PaperText:
    """Structured text extracted from a PDF paper."""
    filename: str
    pages: list[PageText] = field(default_factory=list)
    full_text: str = ""
    char_count: int = 0
    error: str | None = None

    @property
    def page_count(self) -> int:
        return len(self.pages)


def extract_pdf_text(pdf_path: str) -> PaperText:
    """Extract all text from a PDF file, page by page.

    Returns PaperText with structured page data and combined full_text.
    Handles both Chinese and English PDFs.
    """
    result = PaperText(filename=pdf_path)

    try:
        doc = fitz.open(pdf_path)
    except fitz.FileDataError as e:
        result.error = f"Cannot open PDF (corrupted or encrypted): {e}"
        return result
    except Exception as e:
        result.error = f"Unexpected error opening PDF: {e}"
        return result

    try:
        for page_num in range(doc.page_count):
            page = doc[page_num]
            raw_text = page.get_text(sort=True)  # sort=True for reading order
            cleaned = clean_text(raw_text)
            if cleaned:
                result.pages.append(PageText(page_num=page_num + 1, text=cleaned))

        doc.close()

    except Exception as e:
        result.error = f"Error during PDF text extraction: {e}"
        return result

    result.full_text = "\n\n".join(p.text for p in result.pages)
    result.char_count = len(result.full_text)

    if result.char_count < 100:
        result.error = (
            f"Very little extractable text ({result.char_count} chars). "
            "The PDF may be a scanned document (OCR required)."
        )

    return result


def extract_key_sections(text: str) -> dict[str, str]:
    """Attempt to split paper text into key sections for targeted LLM prompting.

    Returns dict with section names as keys and section text as values.
    """
    sections = {}
    # Common section patterns
    patterns = [
        (r'(?i)(abstract|摘要)[\s\n]+', 'abstract'),
        (r'(?i)(introduction|引言|绪论)[\s\n]+', 'introduction'),
        (r'(?i)(method|方法|研究方法|数据与方法)[\s\n]+', 'methods'),
        (r'(?i)(result|结果|结果与分析)[\s\n]+', 'results'),
        (r'(?i)(discussion|讨论)[\s\n]+', 'discussion'),
        (r'(?i)(conclusion|结论)[\s\n]+', 'conclusion'),
    ]

    import re
    for pattern, name in patterns:
        match = re.search(pattern, text)
        if match:
            sections[name] = match.group()

    return sections
