"""Independent, explicitly bound Excel-to-Word amount checks."""

from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

from catie.models import CheckResult, DocumentSnapshot, CheckConfig
from catie.money import parse_money
from .tiein import _bind


def _cell(book, sheet: str, locator_type: str, locator: str):
    if locator_type == "excel_name":
        named = book.defined_names.get(locator)
        if named is None:
            raise ValueError("定义名称缺失")
        locations = list(named.destinations)
        if len(locations) != 1:
            raise ValueError("定义名称目标不唯一")
        resolved_sheet, locator = locations[0]
        if resolved_sheet != sheet:
            raise ValueError("定义名称工作表与配置不符")
        sheet = resolved_sheet
    elif locator_type != "cell":
        raise ValueError("不支持的定位方式")
    if sheet not in book:
        raise ValueError("工作表缺失")
    try:
        left, top, right, bottom = range_boundaries(locator)
    except ValueError as error:
        raise ValueError("单元格地址无效") from error
    if None in (left, top, right, bottom) or left != right or top != bottom:
        raise ValueError("目标不是单个单元格")
    return book[sheet].cell(top, left), sheet, locator


def check_excel_sources(snapshot: DocumentSnapshot, config: CheckConfig, config_path: Path,
                        sources: dict[str, Path]) -> list[CheckResult]:
    """Check plain numeric Excel cells; formula cells require Office recalculation."""
    rules = load_workbook(config_path, read_only=True, data_only=True)
    results = []
    try:
        if "ExcelBindings" not in rules:
            return [CheckResult("EXCEL_BINDINGS", "TIE_IN", "REVIEW", "", 0,
                                reason="配置缺少 ExcelBindings")]
        values = rules["ExcelBindings"].iter_rows(values_only=True)
        headers = [str(value or "").strip() for value in next(values, ())]
        required_columns = {"binding_id", "direction", "fact_code", "sheet", "locator_type", "locator", "expected_label", "required"}
        if not required_columns <= set(headers):
            raise ValueError("ExcelBindings: 缺少必需列")
        bindings = {binding.fact_code: binding for binding in config.word_bindings}
        count = {kind: 0 for kind in sources}
        for no, raw in enumerate(values, 2):
            if not any(value is not None for value in raw):
                continue
            row = {name: raw[headers.index(name)] if headers.index(name) < len(raw) else None for name in headers if name}
            kind = str(row.get("direction") or "").strip().upper()
            if kind not in sources:
                continue
            count[kind] += 1
            rule_id = str(row.get("binding_id") or f"ExcelBindings!{no}")
            fact_code = str(row.get("fact_code") or "").strip()
            word_binding = bindings.get(fact_code)
            if word_binding is None:
                results.append(CheckResult(rule_id, "TIE_IN", "REVIEW", "", 0,
                                           reason="Excel 金额缺少对应 Word 绑定"))
                continue
            word_amount, word_coord, reason = _bind(snapshot, word_binding)
            if reason:
                results.append(CheckResult(rule_id, "TIE_IN", "REVIEW", "", 0,
                                           reason=reason, coordinates=(word_coord,) if word_coord else ()))
                continue
            unit = str(row.get("unit") or "").strip()
            scope = str(row.get("scope") or "").strip()
            period = str(row.get("period") or "").strip()
            if unit not in {"元", "万元"} or scope != word_binding.scope or period != word_binding.period:
                results.append(CheckResult(rule_id, "TIE_IN", "REVIEW", "", 0,
                                           reason="Excel 金额的单位、范围或期间未明确匹配 Word",
                                           coordinates=(word_coord,)))
                continue
            path = sources[kind]
            formula_book = load_workbook(path, read_only=False, data_only=False)
            value_book = load_workbook(path, read_only=False, data_only=True)
            try:
                sheet = str(row.get("sheet") or "").strip()
                locator_type = str(row.get("locator_type") or "").strip()
                locator = str(row.get("locator") or "").strip()
                formula_cell, actual_sheet, actual_locator = _cell(formula_book, sheet, locator_type, locator)
                value_cell, _, _ = _cell(value_book, sheet, locator_type, locator)
                coordinate = f"{path.name}:{actual_sheet}!{actual_locator}"
                if formula_cell.data_type == "f":
                    raise ValueError("Excel 目标为公式，须经 Office 重算验证")
                expected_label = str(row.get("expected_label") or "").strip()
                if expected_label:
                    if formula_cell.column < 2 or str(formula_book[actual_sheet].cell(formula_cell.row, formula_cell.column - 1).value or "").strip() != expected_label:
                        raise ValueError("Excel 标签不匹配")
                excel_amount = parse_money(value_cell.value)
                if excel_amount is None:
                    raise ValueError("Excel 金额缺失")
                left = word_amount * (Decimal("10000") if word_binding.unit == "万元" else Decimal("1"))
                right = excel_amount * (Decimal("10000") if unit == "万元" else Decimal("1"))
                difference = left - right
                results.append(CheckResult(rule_id, "TIE_IN", "PASS" if abs(difference) <= config.tolerance else "FAIL",
                                           "", 0, left=left, right=right, difference=difference,
                                           tolerance=config.tolerance, coordinates=(word_coord, coordinate), unit="元", period=period))
            except ValueError as error:
                results.append(CheckResult(rule_id, "TIE_IN", "REVIEW", "", 0,
                                           reason=str(error), coordinates=(word_coord,)))
            finally:
                formula_book.close()
                value_book.close()
        for kind, quantity in count.items():
            if not quantity:
                results.append(CheckResult(f"EXCEL_{kind}", "TIE_IN", "REVIEW", "", 0,
                                           reason=f"未配置 {kind} Excel 核对绑定"))
        return results
    finally:
        rules.close()
