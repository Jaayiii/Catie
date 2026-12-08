"""Write validated statement facts into a copy of an .xlsx template."""

from decimal import Decimal
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import range_boundaries

from catie.money import parse_money


def _target(book, binding):
    binding_id, sheet, _code, locator_type, locator, expected_label, _status, _reason = binding
    if locator_type == "cell":
        target_sheet, address = sheet, locator
    elif locator_type == "excel_name":
        defined = book.defined_names.get(locator)
        if defined is None:
            raise ValueError(f"{binding_id}: Excel 定义名称缺失")
        destinations = list(defined.destinations)
        if len(destinations) != 1:
            raise ValueError(f"{binding_id}: Excel 定义名称目标不唯一")
        target_sheet, address = destinations[0]
        if target_sheet != sheet:
            raise ValueError(f"{binding_id}: 定义名称工作表不匹配")
    else:
        raise ValueError(f"{binding_id}: 未支持的定位方式")
    if target_sheet not in book:
        raise ValueError(f"{binding_id}: 目标工作表缺失")
    try:
        min_col, min_row, max_col, max_row = range_boundaries(address)
    except ValueError as error:
        raise ValueError(f"{binding_id}: 单元格地址无效") from error
    if None in (min_col, min_row, max_col, max_row) or min_col != max_col or min_row != max_row:
        raise ValueError(f"{binding_id}: 目标须为单个单元格")
    cell = book[target_sheet].cell(min_row, min_col)
    if isinstance(cell, MergedCell):
        raise ValueError(f"{binding_id}: 目标是合并格的非首格")
    if cell.data_type == "f":
        raise ValueError(f"{binding_id}: 禁止覆盖公式")
    if expected_label:
        if min_col < 2 or str(book[target_sheet].cell(min_row, min_col - 1).value or "").strip() != expected_label:
            raise ValueError(f"{binding_id}: 目标左侧标签不匹配")
    return cell


def write_statement_template(template: Path, output: Path, bindings: tuple[tuple, ...],
                             facts: dict[str, Decimal]) -> tuple[tuple[str, ...], bool]:
    """Write only complete binding sets; reopen the saved file to check each value."""
    if not bindings or any(binding[6] != "READY" for binding in bindings):
        raise ValueError("四表绑定仍有缺失金额，不能发布模板副本")
    template = Path(template).resolve()
    output = Path(output).resolve()
    if template == output:
        raise ValueError("输出不能覆盖模板")
    book = load_workbook(template)
    expected = {}
    try:
        if book._external_links:
            raise ValueError("模板含外部链接，需先批准刷新策略")
        has_formulas = any(cell.data_type == "f" for sheet in book for row in sheet for cell in row)
        targets = []
        for binding in bindings:
            cell = _target(book, binding)
            code = binding[2]
            if code not in facts:
                raise ValueError(f"{binding[0]}: 金额来源缺失")
            targets.append((binding, cell))
            expected[binding[0]] = facts[code]
        for binding, cell in targets:
            value = expected[binding[0]]
            if len(value.as_tuple().digits) > 15:
                raise ValueError(f"{binding[0]}: 金额超出 Excel 数值精度，须人工处理")
            cell.value = float(value)
        if has_formulas:
            book.calculation.fullCalcOnLoad = True
            book.calculation.forceFullCalc = True
            book.calculation.calcMode = "auto"
        with NamedTemporaryFile(suffix=".xlsx", dir=output.parent, delete=False) as handle:
            temporary = Path(handle.name)
        try:
            book.save(temporary)
            reopened = load_workbook(temporary, read_only=False, data_only=False)
            try:
                for binding in bindings:
                    actual = parse_money(_target(reopened, binding).value)
                    if actual != expected[binding[0]]:
                        raise ValueError(f"{binding[0]}: 二次读取金额不一致")
            finally:
                reopened.close()
            temporary.replace(output)
        finally:
            temporary.unlink(missing_ok=True)
        return tuple(expected), has_formulas
    finally:
        book.close()
