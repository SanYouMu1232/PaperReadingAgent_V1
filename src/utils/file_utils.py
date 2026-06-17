"""
File utilities: path helpers, safe filename generation.
"""
import os
import re


def safe_filename(name: str, max_len: int = 80) -> str:
    """Convert a string to a safe filename."""
    # Remove/replace unsafe characters
    name = re.sub(r'[\\/:*?"<>|]', '_', name)
    # Collapse whitespace
    name = re.sub(r'\s+', '_', name)
    # Trim
    if len(name) > max_len:
        stem, ext = os.path.splitext(name)
        stem = stem[:max_len - len(ext)]
        name = stem + ext
    return name


def get_paper_stem(pdf_path: str) -> str:
    """Get paper name stem from PDF file path (without .pdf extension)."""
    return os.path.splitext(os.path.basename(pdf_path))[0]


def list_pdfs(directory: str) -> list[str]:
    """List all PDF files in a directory (non-recursive)."""
    pdfs = []
    for f in sorted(os.listdir(directory)):
        if f.lower().endswith('.pdf'):
            pdfs.append(os.path.join(directory, f))
    return pdfs
