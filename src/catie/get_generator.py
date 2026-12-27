"""Create a new GET workbook from Word notes without changing the source document."""

from pathlib import Path
import re

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from openpyxl import Workbook

from .excel_io import validate_excel, save_excel


def _attribute(element, child, name):
    if element is None:
        return None
    node = element.find(qn(child))
    return node.get(qn(name)) if node is not None else None


def _grid_cells(tr):
    column = int(_attribute(tr.trPr, "w:gridBefore", "w:val") or 0) + 1
    for tc in tr.tc_lst:
        span = int(_attribute(tc.tcPr, "w:gridSpan", "w:val") or 1)
        if span < 1:
            raise ValueError("Word 表格的横向合并宽度无效")
        yield column, tc, span
        column += span


def _vertical_state(tc):
    props = tc.tcPr
    node = props.find(qn("w:vMerge")) if props is not None else None
    return node.get(qn("w:val"), "continue") if node is not None else None


def transfer_table(table, worksheet):
    """Use Word grid positions, including continuation cells, for exact Excel coordinates."""
    rows = list(table._tbl.tr_lst)
    occupied = set()
    for row_index, tr in enumerate(rows, 1):
        for column, tc, width in _grid_cells(tr):
            if _vertical_state(tc) == "continue":
                continue
            height = 1
            if _vertical_state(tc) == "restart":
                for next_tr in rows[row_index:]:
                    continuation = next((candidate for col, candidate, span in _grid_cells(next_tr)
                                         if col == column and span == width), None)
                    if continuation is None or _vertical_state(continuation) != "continue":
                        break
                    height += 1
            cells = {(r, c) for r in range(row_index, row_index + height)
                     for c in range(column, column + width)}
            if cells & occupied:
                raise ValueError(f"Word 表格合并区域重叠: 第 {row_index} 行第 {column} 列")
            occupied.update(cells)
            worksheet.cell(row_index, column, _Cell(tc, table).text.strip())
            if width > 1 or height > 1:
                worksheet.merge_cells(start_row=row_index, start_column=column,
                                      end_row=row_index + height - 1, end_column=column + width - 1)


def _sheet_name(item, label, used):
    title = f"{item}_{label}" if item and label and item not in label else label or item or "附注表"
    title = re.sub(r"[\\/*?:\[\]]", "_", title).strip(" _：") or "附注表"
    title = title[:31]
    candidate = title
    number = 2
    while candidate in used:
        suffix = f"_{number}"
        candidate = title[:31 - len(suffix)] + suffix
        number += 1
    used.add(candidate)
    return candidate


def generate_get(word_path, output_path):
    source, output = Path(word_path).resolve(), Path(output_path).resolve()
    if source.suffix.lower() != ".docx" or not source.is_file():
        raise ValueError("请选择现有 Word .docx 模板")
    validate_excel(output, existing=False)
    if output.exists():
        raise ValueError("输出须为尚不存在的 Excel 文件")
    document = Document(source)
    book = Workbook()
    book.remove(book.active)
    used = set()
    mappings = []
    note_started = False
    item = ""
    label = ""
    table_index = 0
    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            paragraph = Paragraph(child, document)
            text = paragraph.text.strip()
            compact = re.sub(r"\s+", "", text)
            if re.search(r"财务报表(?:附注|注释)$", compact):
                note_started = True
            elif note_started and text and len(text) <= 55:
                if re.match(r"^(?:[一二三四五六七八九十]+[、.]|[（(][一二三四五六七八九十]+[）)]|\d+[、.])", compact):
                    item = text
                label = text
        elif child.tag == qn("w:tbl"):
            table_index += 1
            if not note_started:
                continue
            table = Table(child, document)
            name = _sheet_name(item, label, used)
            ws = book.create_sheet(name)
            transfer_table(table, ws)
            mappings.append((name, table_index, label, item))
            label = ""
    if not mappings:
        raise ValueError("未找到财务报表附注标题后的 Word 表格")
    mapping = book.create_sheet("_JaaayiiWordMap")
    mapping.sheet_state = "veryHidden"
    mapping.append(("CATIE Word table map v2",))
    mapping.append((str(source),))
    mapping.append(())
    mapping.append(("Excel sheet", "Word table index", "Word table label", "Report item"))
    for entry in mappings:
        mapping.append(entry)
    output.parent.mkdir(parents=True, exist_ok=True)
    try:
        save_excel(book, output)
    finally:
        book.close()
    return output, len(mappings)
