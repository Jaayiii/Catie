"""Isolated Microsoft Office automation for explicitly configured bindings."""

from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Iterable

from catie.money import parse_money


@dataclass(frozen=True)
class ExcelBinding:
    binding_id: str
    fact_code: str
    sheet: str
    locator_type: str
    locator: str
    expected_label: str
    required: bool


@dataclass(frozen=True)
class WriteBinding:
    binding_id: str
    fact_code: str
    locator_type: str
    locator: str
    expected_label: str
    number_format: str
    required: bool


def _office_app(prog_id: str):
    try:
        from win32com.client import DispatchEx
    except ImportError as error:
        raise RuntimeError("需要 Windows Office 和 pywin32") from error
    try:
        return DispatchEx(prog_id)
    except Exception as error:
        raise RuntimeError(f"无法创建 {prog_id} 独立 COM 实例: {error}") from error


def read_excel_facts(path: Path, bindings: Iterable[ExcelBinding]) -> dict[str, Decimal]:
    """Read recalculated values in a private Excel instance; reject stale/error cells."""
    app = _office_app("Excel.Application")
    book = None
    facts = {}
    try:
        app.Visible = False
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        book = app.Workbooks.Open(str(Path(path).resolve()), UpdateLinks=0, ReadOnly=True)
        app.CalculateFullRebuild()
        if app.CalculationState != 0:  # xlDone
            raise ValueError("Excel 重算尚未完成")
        for binding in bindings:
            if binding.locator_type == "excel_name":
                target = book.Names(binding.locator).RefersToRange
            elif binding.locator_type == "cell":
                target = book.Worksheets(binding.sheet).Range(binding.locator)
            else:
                raise ValueError(f"{binding.binding_id}: 不支持的 Excel 定位方式")
            if target.Count != 1:
                raise ValueError(f"{binding.binding_id}: Excel 目标不是单个单元格")
            if binding.expected_label:
                if str(target.Offset(0, -1).Value or "").strip() != binding.expected_label:
                    raise ValueError(f"{binding.binding_id}: Excel 标签不匹配")
            value = target.Value2
            if isinstance(value, bool) or str(target.Text).strip().startswith("#"):
                raise ValueError(f"{binding.binding_id}: Excel 公式错误或非金额")
            amount = parse_money(value)
            if amount is None:
                if binding.required:
                    raise ValueError(f"{binding.binding_id}: Excel 必需金额缺失")
                continue
            facts[binding.fact_code] = amount
        return facts
    finally:
        if book is not None:
            book.Close(SaveChanges=False)
        app.Quit()


def _word_range(document, binding: WriteBinding):
    if binding.locator_type == "content_control":
        matches = [item for item in document.ContentControls if item.Tag == binding.locator]
        if len(matches) != 1:
            raise ValueError(f"{binding.binding_id}: Word Tag 缺失或重复")
        return matches[0].Range
    if binding.locator_type == "bookmark":
        if not document.Bookmarks.Exists(binding.locator):
            raise ValueError(f"{binding.binding_id}: Word 书签缺失")
        return document.Bookmarks(binding.locator).Range
    if binding.locator_type == "table_cell":
        parts = [part.strip() for part in binding.locator.split(";")]
        if len(parts) != 3 or any(not part for part in parts):
            raise ValueError(f"{binding.binding_id}: 表格定位须为 标题;行标签;列标签")
        heading, row_label, column_label = parts
        candidates = []
        for table in document.Tables:
            # A table's preceding paragraph is the explicit heading in this binding.
            preceding = document.Range(0, table.Range.Start).Paragraphs.Last.Range.Text.strip()
            if preceding != heading:
                continue
            for row in range(1, table.Rows.Count + 1):
                if table.Cell(row, 1).Range.Text.rstrip("\r\x07").strip() != row_label:
                    continue
                for col in range(1, table.Columns.Count + 1):
                    if table.Cell(1, col).Range.Text.rstrip("\r\x07").strip() == column_label:
                        candidates.append(table.Cell(row, col).Range)
        if len(candidates) != 1:
            raise ValueError(f"{binding.binding_id}: Word 表格目标缺失或重复")
        target = candidates[0]
        target.End -= 1  # preserve the cell end marker
        return target
    raise ValueError(f"{binding.binding_id}: 不支持的 Word 定位方式")


def update_word(template: Path, output: Path, facts: dict[str, Decimal],
                bindings: Iterable[WriteBinding]) -> dict[str, str]:
    """Update a copy, reopen it, and independently verify every written amount."""
    app = _office_app("Word.Application")
    document = None
    bindings = tuple(bindings)
    rendered = {}
    try:
        app.Visible = False
        app.DisplayAlerts = 0
        app.AutomationSecurity = 3
        document = app.Documents.Open(str(Path(template).resolve()), ReadOnly=True, AddToRecentFiles=False)
        for binding in bindings:
            if binding.fact_code not in facts:
                if binding.required:
                    raise ValueError(f"{binding.binding_id}: 必需金额缺失")
                continue
            target = _word_range(document, binding)
            if binding.expected_label and binding.locator_type == "table_cell":
                if binding.expected_label != binding.locator.split(";")[1].strip():
                    raise ValueError(f"{binding.binding_id}: 预期标签不匹配")
            decimals = 2 if not binding.number_format else len(binding.number_format.partition(".")[2])
            if decimals > 8 or any(char not in "#,0." for char in binding.number_format):
                raise ValueError(f"{binding.binding_id}: 数字格式无效")
            rounded = facts[binding.fact_code].quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
            value = f"{rounded:,.{decimals}f}"
            target.Text = value
            if binding.locator_type == "bookmark":
                document.Bookmarks.Add(binding.locator, target)
            rendered[binding.binding_id] = value
        output = Path(output).resolve()
        document.SaveAs2(str(output), FileFormat=16)  # wdFormatXMLDocument
        document.Close(SaveChanges=False)
        document = None
        document = app.Documents.Open(str(output), ReadOnly=True, AddToRecentFiles=False)
        for binding in bindings:
            if binding.binding_id not in rendered:
                continue
            actual = _word_range(document, binding).Text.rstrip("\r\x07").strip()
            decimals = 2 if not binding.number_format else len(binding.number_format.partition(".")[2])
            expected = facts[binding.fact_code].quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
            if parse_money(actual) != expected:
                raise ValueError(f"{binding.binding_id}: 二次读取金额不一致")
        return rendered
    finally:
        if document is not None:
            document.Close(SaveChanges=False)
        app.Quit()
