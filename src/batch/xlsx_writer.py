"""
Batch summary Excel writer: generates 文献总表.xlsx from multiple paper extractions.
"""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


def create_summary_xlsx(
    extractions: list[dict],
    output_path: str | Path,
) -> Workbook:
    """Create a summary Excel file from multiple paper extractions.

    Args:
        extractions: List of dicts, each containing extraction fields for one paper.
        output_path: Path to save the .xlsx file.

    Returns:
        The Workbook object.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "文献总表"

    # Column headers (in order)
    headers = [
        "论文标题",
        "作者",
        "年份",
        "期刊",
        "关键词",
        "研究对象",
        "数据来源",
        "研究方法",
        "核心结论",
        "创新点",
        "局限性",
    ]

    # Field mapping: header → extraction field(s)
    field_map = {
        "论文标题": "title",
        "作者": "authors",
        "年份": "year",
        "期刊": "journal_name",
        "关键词": "keywords",
        "研究对象": "main_content",
        "数据来源": "data_sources",
        "研究方法": "analysis_methods",
        "核心结论": "core_conclusions",
        "创新点": "innovations",
        "局限性": "limitations",
    }

    # Styles
    header_font = Font(name='微软雅黑', bold=True, size=11, color='FFFFFF')
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    cell_font = Font(name='宋体', size=10)
    cell_alignment = Alignment(wrap_text=True, vertical='top')
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin'),
    )

    # Write headers
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border

    # Write data rows
    for row_idx, extraction in enumerate(extractions, 2):
        for col, header in enumerate(headers, 1):
            field = field_map[header]
            value = extraction.get(field, "") if isinstance(extraction, dict) else ""

            # Handle list values
            if isinstance(value, list):
                value = "；".join(str(v) for v in value)

            cell = ws.cell(row=row_idx, column=col, value=str(value) if value else "")
            cell.font = cell_font
            cell.alignment = cell_alignment
            cell.border = thin_border

    # Set column widths (approximate)
    col_widths = {
        1: 40,  # 论文标题
        2: 20,  # 作者
        3: 8,   # 年份
        4: 20,  # 期刊
        5: 25,  # 关键词
        6: 30,  # 研究对象
        7: 30,  # 数据来源
        8: 30,  # 研究方法
        9: 40,  # 核心结论
        10: 25, # 创新点
        11: 25, # 局限性
    }
    for col, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    # Freeze header row
    ws.freeze_panes = 'A2'

    # Auto-filter
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(extractions) + 1}"

    # Save
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))

    print(f"[xlsx] Summary written to {output_path} ({len(extractions)} papers)")
    return wb


def extraction_to_row_dict(extraction) -> dict:
    """Convert a StructuredExtractionResult to a flat dict for the xlsx row."""
    # Attempt to parse year from the extraction
    year = ""
    title = extraction.title if hasattr(extraction, 'title') else extraction.get('title', '')
    journal = extraction.journal_name if hasattr(extraction, 'journal_name') else extraction.get('journal_name', '')

    # Simple year extraction from title or journal
    import re
    year_match = re.search(r'(20\d{2})', title + journal)
    if year_match:
        year = year_match.group(1)

    def get_val(field, default=""):
        if hasattr(extraction, field):
            return getattr(extraction, field) or default
        elif isinstance(extraction, dict):
            return extraction.get(field, default)
        return default

    return {
        "title": get_val("title"),
        "authors": get_val("authors"),
        "year": year,
        "journal_name": get_val("journal_name"),
        "keywords": get_val("keywords"),
        "main_content": get_val("main_content"),
        "data_sources": get_val("data_sources"),
        "analysis_methods": get_val("analysis_methods"),
        "core_conclusions": get_val("core_conclusions"),
        "innovations": get_val("innovations") or get_val("weaknesses", ""),
        "limitations": get_val("limitations"),
    }
