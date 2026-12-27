from docx import Document
from openpyxl import load_workbook
import pytest

from catie.get_generator import generate_get


@pytest.mark.parametrize("extension", [".xlsx", ".xlsm", ".xltx", ".xltm"])
def test_word_grid_spans_and_multilevel_header(tmp_path, extension):
    word = tmp_path / "notes.docx"
    doc = Document()
    doc.add_paragraph("财务报表附注")
    doc.add_paragraph("一、存货")
    doc.add_paragraph("存货分类")
    table = doc.add_table(rows=4, cols=4)
    table.cell(0, 0).merge(table.cell(1, 0)).text = "项目"
    table.cell(0, 1).merge(table.cell(0, 2)).text = "期末"
    table.cell(0, 3).text = "期初"
    table.cell(1, 1).text = "账面余额"
    table.cell(1, 2).text = "跌价准备"
    table.cell(1, 3).text = "账面余额"
    table.cell(2, 0).text = "原材料"
    table.cell(2, 1).text = "100"
    table.cell(2, 2).text = "10"
    table.cell(2, 3).text = "90"
    table.cell(3, 0).text = "合计"
    table.cell(3, 1).text = "100"
    doc.save(word)
    output, count = generate_get(word, tmp_path / ("new_get" + extension))
    assert count == 1
    book = load_workbook(output)
    ws = book[book.sheetnames[0]]
    assert "存货" in ws.title
    assert ws["A1"].value == "项目"
    assert ws["B1"].value == "期末"
    assert ws["B2"].value == "账面余额"
    assert ws["C2"].value == "跌价准备"
    assert ws["D2"].value == "账面余额"
    assert ws["B3"].value == "100"
    assert {str(item) for item in ws.merged_cells.ranges} == {"A1:A2", "B1:C1"}
    mapping = book["_JaaayiiWordMap"]
    assert "存货" in mapping["D5"].value
    book.close()
