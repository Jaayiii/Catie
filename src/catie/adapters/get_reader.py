"""Read-only structural verification of generated GET workbook mappings."""

from pathlib import Path
from pathlib import PureWindowsPath
import re

from openpyxl import load_workbook

from catie.models import CheckResult, DocumentSnapshot


def _normalize(value: object) -> str:
    return re.sub(r"\s+", "", str(value or ""))


def check_get_mapping(snapshot: DocumentSnapshot, path: Path) -> list[CheckResult]:
    """Check sheet-to-original-Word-table coordinates, not financial equivalence."""
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        if "_JaaayiiWordMap" not in workbook.sheetnames:
            raise ValueError("GET 工作簿缺少 _JaaayiiWordMap")
        mapping = workbook["_JaaayiiWordMap"]
        if mapping["A1"].value != "Jaaayii Word table map v1":
            raise ValueError("GET 映射版本不受支持")
        mapped_source = mapping["A2"].value
        if mapped_source and PureWindowsPath(str(mapped_source)).name != snapshot.path.name:
            raise ValueError("GET 映射来源文档名与输入 Word 不一致")
        results = []
        seen_sheets, seen_tables = set(), set()
        for map_row, values in enumerate(mapping.iter_rows(min_row=5, values_only=True), 5):
            if all(value is None for value in values):
                continue
            sheet_name = str(values[0] or "").strip()
            index = values[1] if len(values) > 1 else None
            reason = ""
            if not sheet_name or not isinstance(index, int) or index < 1 or index > len(snapshot.tables):
                reason = "工作表名或 Word 原始表序号无效"
            elif sheet_name in seen_sheets or index in seen_tables:
                reason = "映射工作表或 Word 表序号重复"
            elif sheet_name not in workbook.sheetnames:
                reason = "映射工作表缺失"
            else:
                sheet = workbook[sheet_name]
                word_cell = snapshot.tables[index - 1].rows[0][0] if snapshot.tables[index - 1].rows else None
                first_word = word_cell.text if word_cell is not None else ""
                first_excel = sheet["A1"].value
                if _normalize(first_word) != _normalize(first_excel):
                    reason = "GET 表头与 Word 原始表不一致；可能已编辑或映射失效"
            seen_sheets.add(sheet_name)
            if isinstance(index, int):
                seen_tables.add(index)
            results.append(CheckResult(f"GET_MAP:{map_row}", "SOURCE_MAP", "REVIEW" if reason else "PASS",
                                       sheet_name, index if isinstance(index, int) else 0,
                                       reason=reason, coordinates=(f"_JaaayiiWordMap!A{map_row}:C{map_row}",)))
        if not results:
            raise ValueError("GET 映射表为空")
        for sheet_name in workbook.sheetnames:
            if sheet_name not in seen_sheets and sheet_name != "_JaaayiiWordMap":
                results.append(CheckResult(f"GET_UNMAPPED:{sheet_name}", "SOURCE_MAP", "REVIEW",
                                           sheet_name, 0, reason="GET 工作表未列入映射"))
        return results
    finally:
        workbook.close()
