"""
Template handler: clone, clear, analyze, and refill the docx template.
Uses label-based paragraph identification for robust content filling.
"""
import shutil
import copy
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn

from src.config import EXPECTED_STYLES


class TemplateHandler:
    """Handles template cloning, clearing, and label-based paragraph access."""

    def __init__(self, template_path: str | Path):
        self.template_path = Path(template_path)
        if not self.template_path.exists():
            raise FileNotFoundError(f"Template not found: {template_path}")
        self._label_map: dict[str, int] = {}   # label text → paragraph index
        self._heading_map: dict[str, int] = {}  # heading pattern → paragraph index
        self._original_para_count = 0
        self.doc: Document | None = None

    def clone_and_clear(self, output_path: str | Path) -> Document:
        """Clone template to output path and clear content text (not headings).

        Also builds a label→paragraph-index map for robust content filling.
        """
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)

        shutil.copy2(self.template_path, output_path)
        self.doc = Document(str(output_path))
        self._original_para_count = len(self.doc.paragraphs)

        # --- Build label map and save heading texts BEFORE clearing ---
        self._build_label_map()
        self._save_heading_texts()

        # Clear ONLY Normal paragraph text — preserve headings and list labels
        # Use style_id for robustness (ids: 1=Heading1, 2=Heading2, 3=Heading3)
        protected_ids = {"1", "2", "3"}  # Heading style IDs
        for para in self.doc.paragraphs:
            if para.style.style_id not in protected_ids and para.style.name not in {"List Paragraph"}:
                for run in para.runs:
                    run.text = ""

        # Remove inline images from XML
        for para in self.doc.paragraphs:
            for run in para.runs:
                drawings = run._r.findall(qn('w:drawing'))
                for d in drawings:
                    d.getparent().remove(d)
                picts = run._r.findall(qn('w:pict'))
                for p in picts:
                    p.getparent().remove(p)

        # Remove all image relationships
        rels_to_remove = []
        for r_id, rel in list(self.doc.part.rels.items()):
            if "image" in str(rel.reltype):
                rels_to_remove.append(r_id)
        for r_id in rels_to_remove:
            del self.doc.part.rels[r_id]

        # Remove tables
        for table in self.doc.tables:
            tbl = table._tbl
            tbl.getparent().remove(tbl)

        return self.doc

    def _build_label_map(self):
        """Scan original template paragraphs and map label texts to indices."""
        label_patterns = [
            ("阅读人：", "reader_name"),
            ("阅读时间：", "reading_date"),
            ("期刊信息：", "journal_name"),
            ("期刊介绍：", "journal_intro"),
            ("文章作者：", "authors"),
            ("作者单位：", "affiliations_label"),
            ("关键词：", "keywords"),
            ("数据来源：", "data_sources_label"),
            ("主要分析方法：", "analysis_methods"),
            ("主要内容：", "main_content"),
            ("研究背景：", "research_background"),
            ("研究意义：", "research_significance"),
            ("研究方法：", "research_methods_label"),
            ("研究发现：", "research_findings_label"),
            ("第一部分", "struct_part1"),
            ("第二部分", "struct_part2"),
            ("第三部分", "struct_part3"),
            ("第四部分", "struct_part4"),
        ]

        heading_patterns = [
            "一、文章基本信息",
            "二、文章概要",
            "三、文章结构",
        ]

        for i, para in enumerate(self.doc.paragraphs):
            text = para.text.strip()
            if not text:
                continue
            for pattern, key in label_patterns:
                if pattern in text:
                    self._label_map[key] = i
                    break
            for pattern in heading_patterns:
                if pattern in text:
                    self._heading_map[pattern] = i
                    break

        print(f"[template] Label map: {len(self._label_map)} labels, "
              f"{len(self._heading_map)} headings found")

    def _save_heading_texts(self):
        """Save heading paragraph texts for later restoration."""
        self._heading_texts = {}
        for i, para in enumerate(self.doc.paragraphs):
            sid = para.style.style_id
            if sid in {"1", "2", "3"}:  # Heading 1, 2, 3
                text = para.text.strip()
                if text:
                    self._heading_texts[i] = text

    def restore_headings(self, doc: Document):
        """Restore heading texts if they were cleared during processing."""
        restored = 0
        for i, para in enumerate(doc.paragraphs):
            sid = para.style.style_id
            if sid in {"1", "2", "3"}:
                if not para.text.strip():
                    # Try to find this heading's text from nearby context
                    # or from the saved heading texts
                    if i in self._heading_texts:
                        txt = self._heading_texts[i]
                    else:
                        # Find by proximity — check surrounding text
                        txt = self._guess_heading_text(doc, i)
                    if txt:
                        if para.runs:
                            para.runs[0].text = txt
                        else:
                            para.add_run(txt)
                        restored += 1
        if restored:
            print(f"[template] Restored {restored} heading texts")

    def _guess_heading_text(self, doc, idx):
        """Guess heading text from surrounding content."""
        if idx + 1 < len(doc.paragraphs):
            next_text = doc.paragraphs[idx + 1].text.strip()
            if "第一部分" in next_text:
                return "三、文章结构"
            if "主要内容：" in next_text:
                return "二、文章概要"
        if idx >= 2:
            prev_text = doc.paragraphs[idx - 1].text.strip()
            if "阅读时间" in prev_text:
                return "一、文章基本信息"
        return ""

    def get_para(self, label_key: str) -> int | None:
        """Get paragraph index for a label key."""
        return self._label_map.get(label_key)

    def get_heading(self, heading_text: str) -> int | None:
        """Get paragraph index for a heading pattern."""
        return self._heading_map.get(heading_text)

    @property
    def label_map(self) -> dict:
        return dict(self._label_map)

    @property
    def paragraph_count(self) -> int:
        return len(self.doc.paragraphs) if self.doc else 0


def analyze_template(template_path: str | Path) -> dict:
    """Analyze template structure and return paragraph index map."""
    doc = Document(str(template_path))
    result = {
        "total_paragraphs": len(doc.paragraphs),
        "headings": [],
        "labeled_paragraphs": [],
        "tables": len(doc.tables),
        "images": 0,
    }

    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if para.style.name.startswith("Heading"):
            result["headings"].append({
                "index": i,
                "style": para.style.name,
                "text": text[:100],
            })
        if text and len(text) < 100:
            result["labeled_paragraphs"].append({
                "index": i,
                "style": para.style.name,
                "text": text[:100],
            })

    for rel in doc.part.rels.values():
        if "image" in str(rel.reltype):
            result["images"] += 1

    return result
