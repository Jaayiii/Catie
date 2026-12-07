"""Load and validate the P0 configuration workbook."""

from pathlib import Path
import re

from openpyxl import load_workbook

from .models import CheckConfig, ExpressionRule, TableRule, WordFactBinding
from .money import parse_money
from .engines.expression import dependencies


HEADERS = {
    "Project": ("key", "value"),
    "TBColumns": ("canonical_name", "source_header", "required"),
    "AccountMap": ("rule_id", "prefix", "dimension_filter", "item_code", "measure", "factor", "priority"),
    "StatementRules": ("item_code", "period", "expression", "required"),
    "NoteRules": ("note_code", "row_code", "column_code", "fact_code", "source_type", "selector", "expression", "required"),
    "ExcelBindings": ("binding_id", "direction", "fact_code", "sheet", "locator_type", "locator", "expected_label", "required"),
    "WordBindings": ("binding_id", "fact_code", "document", "locator_type", "locator", "expected_label", "format", "required"),
    "CheckRules": ("rule_id", "category", "left_expr", "right_expr", "tolerance", "unit", "severity", "enabled"),
    "TableRules": ("table_id", "heading", "header_signature", "detail_rows", "total_row", "amount_columns", "blank_policy"),
}


def _list(value: str) -> tuple[str, ...]:
    return tuple(part.strip() for part in value.split(";") if part.strip())


def _flag(value: object, location: str) -> bool:
    normalized = str(value).strip().lower() if value is not None else ""
    if normalized in {"true", "yes", "1", "是"}:
        return True
    if normalized in {"false", "no", "0", "否", ""}:
        return False
    raise ValueError(f"{location}: 布尔值无效")


def _records(sheet, required):
    headings = [str(c.value).strip() if c.value is not None else "" for c in next(sheet.rows)]
    for row_no, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), 2):
        if all(value is None for value in row):
            continue
        yield row_no, {key: row[headings.index(key)] if headings.index(key) < len(row) else None for key in required}


def _horizontal(raw: str, sheet_row: int) -> tuple[tuple[str, tuple[tuple[int, str], ...]], ...]:
    """Parse `期末=期初+增加-减少` rules separated by semicolons."""
    if not raw:
        return ()
    rules = []
    for expression in _list(raw):
        parts = expression.split("=", 1)
        if len(parts) != 2 or not parts[0].strip():
            raise ValueError(f"TableRules!{sheet_row}: 横向规则格式错误")
        target = parts[0].strip()
        tokens = re.findall(r"[+-]?[^+-]+", parts[1].replace(" ", ""))
        if not tokens or "".join(tokens) != parts[1].replace(" ", ""):
            raise ValueError(f"TableRules!{sheet_row}: 横向规则格式错误")
        terms = tuple((-1 if token.startswith("-") else 1, token.lstrip("+-")) for token in tokens)
        if any(not name for _, name in terms):
            raise ValueError(f"TableRules!{sheet_row}: 横向规则格式错误")
        rules.append((target, terms))
    return tuple(rules)


def load_config(path: Path) -> CheckConfig:
    """Validate workbook shape and P0 table rules with sheet/row errors."""
    path = Path(path)
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        missing = set(HEADERS) - set(book.sheetnames)
        if missing:
            raise ValueError(f"缺少配置工作表: {', '.join(sorted(missing))}")
        for name, required in HEADERS.items():
            first = next(book[name].iter_rows(min_row=1, max_row=1), None)
            header = [str(c.value).strip() if c.value is not None else "" for c in first] if first else []
            absent = set(required) - set(header)
            if absent:
                raise ValueError(f"{name}!1: 缺少列 {', '.join(sorted(absent))}")
            if len([value for value in header if value]) != len(set(value for value in header if value)):
                raise ValueError(f"{name}!1: 列名重复")
            if name not in {"Project", "TableRules"}:
                key_fields = {"StatementRules": ("item_code", "period"),
                              "NoteRules": ("note_code", "row_code", "column_code")}.get(name, (required[0],))
                key_indexes = tuple(header.index(field) for field in key_fields)
                known = set()
                for row_no, row in enumerate(book[name].iter_rows(min_row=2, values_only=True), 2):
                    if all(value is None for value in row):
                        continue
                    code = tuple("" if index >= len(row) or row[index] is None else str(row[index]).strip()
                                 for index in key_indexes)
                    if any(not part for part in code) or code in known:
                        raise ValueError(f"{name}!{row_no}: 空或重复主键")
                    known.add(code)
        project = {}
        for row_no, row in enumerate(book["Project"].iter_rows(min_row=2, values_only=True), 2):
            key = str(row[0]).strip() if row[0] is not None else ""
            if not key or key in project:
                raise ValueError(f"Project!{row_no}: 空或重复 key")
            project[key] = "" if row[1] is None else str(row[1]).strip()
        tolerance = parse_money(project.get("tolerance", "0.01"))
        if tolerance is None or tolerance < 0:
            raise ValueError("Project: tolerance 必须为非负金额")
        sheet = book["TableRules"]
        headings = [str(c.value).strip() if c.value is not None else "" for c in next(sheet.rows)]
        rules = []
        seen = set()
        for row_no, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), 2):
            if all(value is None for value in row):
                continue
            values = {key: "" if headings.index(key) >= len(row) or row[headings.index(key)] is None else str(row[headings.index(key)]).strip() for key in HEADERS["TableRules"]}
            table_id = values["table_id"]
            if not table_id or table_id in seen:
                raise ValueError(f"TableRules!{row_no}: 空或重复 table_id")
            seen.add(table_id)
            if not values["heading"] or not values["header_signature"]:
                raise ValueError(f"TableRules!{row_no}: heading/header_signature 必填")
            details, columns = _list(values["detail_rows"]), _list(values["amount_columns"])
            if not details or not values["total_row"] or not columns:
                raise ValueError(f"TableRules!{row_no}: 明细、合计行和金额列必填")
            if len(set(details)) != len(details) or len(set(columns)) != len(columns) or values["total_row"] in details:
                raise ValueError(f"TableRules!{row_no}: 行列标签重复")
            policy = values["blank_policy"].upper()
            if policy != "SKIP":
                raise ValueError(f"TableRules!{row_no}: P0 仅支持 SKIP，缺失金额不能视作零")
            h_col = headings.index("horizontal_rules") if "horizontal_rules" in headings else None
            raw_h = "" if h_col is None or h_col >= len(row) or row[h_col] is None else str(row[h_col]).strip()
            horizontal = _horizontal(raw_h, row_no)
            for target, terms in horizontal:
                if target not in columns or any(name not in columns for _, name in terms):
                    raise ValueError(f"TableRules!{row_no}: 横向规则引用未知金额列")
            rules.append(TableRule(table_id, values["heading"], _list(values["header_signature"]), details,
                                   values["total_row"], columns, policy, horizontal))
        if not rules:
            raise ValueError("TableRules!2: 至少需要一条表格规则")
        bindings = []
        seen_facts = set()
        word_sheet = book["WordBindings"]
        word_header = [str(c.value).strip() if c.value is not None else "" for c in next(word_sheet.rows)]
        for row_no, row in _records(word_sheet, HEADERS["WordBindings"]):
            if str(row["locator_type"]).strip() != "table_cell":
                raise ValueError(f"WordBindings!{row_no}: P0-3 仅支持 table_cell")
            locator = _list(str(row["locator"] or ""))
            if len(locator) != 3:
                raise ValueError(f"WordBindings!{row_no}: locator 须为 标题;行标签;列标签")
            fact = str(row["fact_code"] or "").strip()
            if not fact.isidentifier() or fact in seen_facts:
                raise ValueError(f"WordBindings!{row_no}: fact_code 非法或重复")
            seen_facts.add(fact)
            raw_values = [cell.value for cell in word_sheet[row_no]]
            extras = {name: str(raw_values[word_header.index(name)] or "").strip()
                      if name in word_header and word_header.index(name) < len(raw_values) else ""
                      for name in ("scope", "period", "unit")}
            bindings.append(WordFactBinding(str(row["binding_id"]).strip(), fact,
                                            str(row["document"] or "").strip(), *locator,
                                            str(row["expected_label"] or "").strip(),
                                            _flag(row["required"], f"WordBindings!{row_no}"),
                                            extras["scope"], extras["period"], extras["unit"]))
        checks = []
        for row_no, row in _records(book["CheckRules"], HEADERS["CheckRules"]):
            enabled = _flag(row["enabled"], f"CheckRules!{row_no}")
            if not enabled:
                checks.append(ExpressionRule(str(row["rule_id"]).strip(),
                                            str(row["category"] or "").strip().upper(),
                                            str(row["left_expr"] or ""), str(row["right_expr"] or ""),
                                            tolerance, str(row["unit"] or ""),
                                            str(row["severity"] or "").strip().upper(), False))
                continue
            category = str(row["category"] or "").strip().upper()
            if category not in {"TIE_IN", "CROSS_PERIOD", "TEXT"}:
                raise ValueError(f"CheckRules!{row_no}: P0-3 不支持该类别")
            left = str(row["left_expr"] or "").strip()
            right = str(row["right_expr"] or "").strip()
            if not left or (category in {"TIE_IN", "CROSS_PERIOD"} and not right):
                raise ValueError(f"CheckRules!{row_no}: 检查表达式缺失")
            if category in {"TIE_IN", "CROSS_PERIOD"}:
                unknown = (dependencies(left) | dependencies(right)) - seen_facts
                if unknown:
                    raise ValueError(f"CheckRules!{row_no}: 未绑定金额 {', '.join(sorted(unknown))}")
                if any(not all((binding.scope, binding.period, binding.unit))
                       for binding in bindings if binding.fact_code in dependencies(left) | dependencies(right)):
                    raise ValueError(f"CheckRules!{row_no}: 跨表金额绑定须明确范围、期间和单位")
                if any(binding.unit not in {"元", "万元"} for binding in bindings
                       if binding.fact_code in dependencies(left) | dependencies(right)):
                    raise ValueError(f"CheckRules!{row_no}: 金额单位仅支持元/万元")
            rule_tolerance = parse_money(row["tolerance"])
            if rule_tolerance is None or rule_tolerance < 0:
                raise ValueError(f"CheckRules!{row_no}: 容差必须为非负金额")
            severity = str(row["severity"] or "").strip().upper()
            if severity not in {"INFO", "WARNING", "ERROR"}:
                raise ValueError(f"CheckRules!{row_no}: severity 无效")
            unit = str(row["unit"] or "").strip()
            if category in {"TIE_IN", "CROSS_PERIOD"} and unit != "元":
                raise ValueError(f"CheckRules!{row_no}: 比较单位须为元")
            checks.append(ExpressionRule(str(row["rule_id"]).strip(), category, left, right,
                                         rule_tolerance, unit, severity))
        return CheckConfig(tuple(rules), tolerance, project, tuple(bindings), tuple(checks))
    finally:
        book.close()
