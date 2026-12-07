"""Create synthetic, non-client Word and Excel checker fixtures."""

from pathlib import Path

from docx import Document
from openpyxl import Workbook

from catie.config import HEADERS


def generate(folder: Path) -> tuple[Path, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    word, config = folder / "synthetic_report.docx", folder / "synthetic_config.xlsx"
    if word.exists() or config.exists():
        raise FileExistsError("合成样例已存在，拒绝覆盖")
    document = Document()
    document.add_heading("余额表", 1)
    table = document.add_table(rows=0, cols=6)
    for values in (
        ("项目", "期初", "增加", "减少", "期末", "比例"),
        ("分组", "", "", "", "", ""),
        ("甲", "100", "20", "10", "110", "50%"),
        ("其中：甲明细", "100", "20", "10", "110", "50%"),
        ("乙", "(20)", "5", "-", "-15", "50%"),
        ("合计", "80", "25", "10", "195", "100%"),
    ):
        cells = table.add_row().cells
        for cell, value in zip(cells, values):
            cell.text = value
        if values[0] == "分组":
            cells[0].merge(cells[5])
    document.add_paragraph("其他披露表")
    unknown = document.add_table(rows=2, cols=2)
    unknown.cell(0, 0).text, unknown.cell(0, 1).text = "项目", "金额"
    unknown.cell(1, 0).text, unknown.cell(1, 1).text = "未知", "3"
    document.save(word)
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name, headers in HEADERS.items():
        sheet = workbook.create_sheet(name)
        sheet.append([*headers, "horizontal_rules"] if name == "TableRules" else headers)
    workbook["Project"].append(["tolerance", "0.01"])
    workbook["TableRules"].append(["BAL", "余额表", "项目;期初;增加;减少;期末", "甲;乙", "合计",
                                   "期初;增加;减少;期末", "SKIP", "期末=期初+增加-减少"])
    workbook.save(config)
    return word, config


if __name__ == "__main__":
    generate(Path(__file__).parent)
