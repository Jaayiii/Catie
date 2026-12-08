"""Read-only Excel GET/report checker driven by CATIE检查规则.xlsx."""

import ast
from dataclasses import dataclass
from decimal import Decimal
from hashlib import sha256
from pathlib import Path
import re
import shutil
from tempfile import TemporaryDirectory
from uuid import uuid4

from openpyxl import Workbook, load_workbook
from openpyxl.utils.cell import range_boundaries

from .money import parse_money


SHEETS = ("01_基础参数", "02_数据定位", "03_纵横向检查", "04_勾稽检查", "05_自动识别")
PASS, FAIL, SKIP, NA = "通过", "异常", "无法检查", "不适用"


@dataclass(frozen=True)
class Source:
    kind: str
    path: Path
    sheet: str
    address: str

    def label(self):
        return f"{self.kind}:{self.path.name}:{self.sheet}!{self.address}"


@dataclass(frozen=True)
class Result:
    rule_id: str
    category: str
    status: str
    expression: str = ""
    left: Decimal | None = None
    right: Decimal | None = None
    difference: Decimal | None = None
    reason: str = ""
    sources: tuple[Source, ...] = ()


class Unavailable(ValueError):
    pass


def _rows(book, sheet):
    values = book[sheet].iter_rows(values_only=True)
    header = [str(value or "").strip() for value in next(values, ())]
    if len(set(header)) != len(header):
        raise ValueError(f"{sheet}: 重复表头")
    for no, raw in enumerate(values, 2):
        if any(value is not None for value in raw):
            yield no, {name: raw[index] if index < len(raw) else None for index, name in enumerate(header)}


def _text(value):
    return str(value).strip() if value is not None else ""


def _enabled(value):
    return _text(value).lower() in {"是", "yes", "true", "1"}


def _unit(value):
    if value == "元":
        return Decimal(1)
    if value == "万元":
        return Decimal(10000)
    if value == "千元":
        return Decimal(1000)
    raise Unavailable("金额单位未确认")


def _number(value):
    if isinstance(value, str) and ("%" in value or "％" in value):
        value = value.strip().replace("％", "%")
        if value.startswith("(") and value.endswith(")"):
            value = "-" + value[1:-1]
        if not value.endswith("%"):
            raise ValueError("百分比格式无效")
        amount = parse_money(value[:-1])
        return amount / 100 if amount is not None else None
    return parse_money(value)


def load_rules(path: Path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if any(sheet not in book for sheet in SHEETS):
            raise ValueError("规则文件缺少五张规定工作表")
        params = {_text(row["参数"]): _text(row["参数值"]) for _, row in _rows(book, SHEETS[0])}
        locations = {}
        for no, row in _rows(book, SHEETS[1]):
            code = _text(row.get("数据编码"))
            if not code or code in locations:
                raise ValueError(f"02_数据定位!{no}: 数据编码为空或重复")
            row["__row__"] = no
            locations[code] = row
        checks = []
        for sheet in SHEETS[2:4]:
            known = set()
            for no, row in _rows(book, sheet):
                code = _text(row.get("规则编号"))
                if not code or code in known:
                    raise ValueError(f"{sheet}!{no}: 规则编号为空或重复")
                known.add(code)
                checks.append((sheet, no, row))
        auto = tuple(_rows(book, SHEETS[4]))
        return params, locations, tuple(checks), auto
    finally:
        book.close()


def _recalculate_copy(path: Path, temp: Path):
    """Recalculate only the temporary copy in a private Excel process."""
    shutil.copy2(path, temp)
    try:
        import pythoncom
        from win32com.client import DispatchEx
        pythoncom.CoInitialize()
        app = DispatchEx("Excel.Application")
    except Exception as error:
        if "pythoncom" in locals():
            pythoncom.CoUninitialize()
        return False, f"Excel COM 不可用: {error}"
    book = None
    try:
        app.Visible = False
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.AutomationSecurity = 3
        book = app.Workbooks.Open(str(temp.resolve()), UpdateLinks=0, ReadOnly=False)
        app.CalculateFullRebuild()
        if app.CalculationState != 0:
            return False, "Excel 重算未完成"
        book.Save()
        return True, ""
    except Exception as error:
        return False, f"Excel 重算失败: {error}"
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
        finally:
            try:
                app.Quit()
            finally:
                pythoncom.CoUninitialize()


class ExcelSource:
    def __init__(self, kind: str, original: Path, readable: Path, recalculated: bool, recalc_error: str):
        self.kind, self.original = kind, original
        self.formulas = load_workbook(readable, data_only=False, read_only=False)
        self.values = load_workbook(readable, data_only=True, read_only=False)
        self.recalculated, self.recalc_error = recalculated, recalc_error

    def close(self):
        self.formulas.close()
        self.values.close()

    def is_percent(self, source: Source):
        cell = self.formulas[source.sheet][source.address]
        return "%" in cell.number_format or isinstance(cell.value, str) and cell.value.strip().endswith(("%", "％"))

    def cell(self, sheet: str, address: str, unit: Decimal):
        if sheet not in self.formulas:
            raise Unavailable(f"工作表不存在: {sheet}")
        try:
            left, top, right, bottom = range_boundaries(address)
        except ValueError as error:
            raise Unavailable(f"单元格地址无效: {address}") from error
        if None in (left, top, right, bottom) or left != right or top != bottom:
            raise Unavailable("定位目标不是单个单元格")
        formula = self.formulas[sheet].cell(top, left)
        value = self.values[sheet].cell(top, left)
        if formula.data_type == "f" and not self.recalculated:
            raise Unavailable(self.recalc_error or "公式尚未经 Excel COM 重算")
        try:
            amount = _number(value.value)
        except ValueError as error:
            raise Unavailable(f"金额无效 {sheet}!{address}: {error}") from error
        if amount is None:
            raise Unavailable(f"金额缺失: {sheet}!{address}")
        is_ratio = (isinstance(value.value, str) and value.value.strip().endswith(("%", "％"))) or "%" in formula.number_format
        return amount * (Decimal(1) if is_ratio else unit), Source(self.kind, self.original, sheet, address)


def _locate(source: ExcelSource, row, search_limit=10000):
    sheet = _text(row.get("工作表"))
    if sheet not in source.formulas:
        raise Unavailable(f"工作表不存在: {sheet}")
    status = _text(row.get("定位状态"))
    if status in {"待绑定", "不适用"}:
        raise Unavailable(f"定位状态: {status}")
    address = _text(row.get("单元格"))
    if address:
        return sheet, address
    ws = source.formulas[sheet]
    area = _text(row.get("搜索范围"))
    if area:
        try:
            left, top, right, bottom = range_boundaries(area)
        except ValueError as error:
            raise Unavailable("搜索范围无效") from error
    else:
        left, top, right, bottom = 1, 1, min(ws.max_column, 100), min(ws.max_row, search_limit)
    if None in (left, top, right, bottom) or (bottom - top + 1) * (right - left + 1) > 200000:
        raise Unavailable("搜索范围过大或无效")
    title = _text(row.get("表格标题"))
    if title and title != sheet:
        title_rows = [cell.row for cells in ws.iter_rows(min_row=top, max_row=bottom, min_col=left, max_col=right)
                      for cell in cells if _text(cell.value) == title]
        if not title_rows:
            raise Unavailable("表格标题缺失")
        if len(title_rows) > 1:
            raise Unavailable("表格标题重复匹配")
        top = title_rows[0] + 1
    row_key, col_key = _text(row.get("行关键词")), _text(row.get("列关键词"))
    if not row_key or not col_key:
        raise Unavailable("缺少固定地址或行列关键词")
    rows = sorted({cell.row for cells in ws.iter_rows(min_row=top, max_row=bottom, min_col=left, max_col=min(left + 2, right))
                   for cell in cells if _text(cell.value) == row_key})
    if not rows:
        raise Unavailable("行关键词缺失")
    if len(rows) > 1:
        raise Unavailable("行关键词重复匹配")
    if rows[0] <= top:
        raise Unavailable("目标行上方缺少列标题")
    cols = [cell.column for cells in ws.iter_rows(min_row=top, max_row=rows[0] - 1, min_col=left, max_col=right)
            for cell in cells if _text(cell.value) == col_key]
    if not cols:
        raise Unavailable("列关键词缺失")
    if len(cols) > 1:
        raise Unavailable("列关键词重复匹配")
    return sheet, ws.cell(rows[0], cols[0]).coordinate


_SUM = re.compile(r"SUM\(\s*((?:[^():+*/\s]+!)?\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)\s*\)", re.I)


def _expression(expression: str, facts, sources, default_kind: str, default_sheet: str, units):
    if len(expression) > 512:
        raise Unavailable("表达式过长")
    prepared = _SUM.sub(lambda match: f'SUM_RANGE("{match.group(1)}")', expression)
    try:
        tree = ast.parse(prepared, mode="eval")
    except SyntaxError as error:
        raise Unavailable("表达式语法错误") from error
    if len(list(ast.walk(tree))) > 96:
        raise Unavailable("表达式过于复杂")
    traces = []

    def visit(node):
        if isinstance(node, ast.Constant) and type(node.value) in (int, float):
            return Decimal(str(node.value))
        if isinstance(node, ast.Name):
            if node.id not in facts:
                raise Unavailable(f"缺少数据编码: {node.id}")
            value, source = facts[node.id]
            traces.append(source)
            return value
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
            value = visit(node.operand)
            return value if isinstance(node.op, ast.UAdd) else -value
        if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
            left, right = visit(node.left), visit(node.right)
            if isinstance(node.op, ast.Add):
                return left + right
            if isinstance(node.op, ast.Sub):
                return left - right
            if isinstance(node.op, ast.Mult):
                return left * right
            if right == 0:
                raise Unavailable("表达式除零")
            return left / right
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "SUM_RANGE" and not node.keywords and len(node.args) == 1 and isinstance(node.args[0], ast.Constant) and isinstance(node.args[0].value, str):
            reference = node.args[0].value
            if "!" in reference:
                sheet, area = reference.rsplit("!", 1)
                sheet = sheet.strip("'")
            else:
                sheet, area = default_sheet, reference
            source = sources[default_kind]
            if units[default_kind] is None:
                raise Unavailable("金额单位未确认")
            if sheet not in source.formulas:
                raise Unavailable(f"SUM 工作表不存在: {sheet}")
            left, top, right, bottom = range_boundaries(area.replace("$", ""))
            if None in (left, top, right, bottom) or (right - left + 1) * (bottom - top + 1) > 5000:
                raise Unavailable("SUM 区间无效或过大")
            total = Decimal(0)
            for row in range(top, bottom + 1):
                label = _text(source.formulas[sheet].cell(row, max(1, left - 1)).value)
                if "其中" in label:
                    continue
                if "小计" in label or "合计" in label or "总计" in label:
                    raise Unavailable("SUM 区间包含小计/合计，须明确明细范围")
                for col in range(left, right + 1):
                    cell = source.formulas[sheet].cell(row, col)
                    if cell.value is None:
                        raise Unavailable(f"SUM 明细金额为空: {sheet}!{cell.coordinate}")
                    value, origin = source.cell(sheet, cell.coordinate, units[default_kind])
                    total += -abs(value) if label.startswith("减") else value
                    traces.append(origin)
            return total
        raise Unavailable("表达式含不允许的运算")

    result = visit(tree.body)
    if not result.is_finite() or len(result.as_tuple().digits) > 40:
        raise Unavailable("表达式结果无效")
    return result, tuple(dict.fromkeys(traces))


def _auto_cast(source: ExcelSource, sheet: str, unit: Decimal | None, tolerance: Decimal):
    """Check only unambiguous contiguous detail blocks; never guess nested totals."""
    ws = source.formulas[sheet]
    results = []
    if ws.max_row > 10000 or ws.max_column > 100:
        return [Result(f"AUTO:{sheet}", "自动纵向加计", SKIP, reason="工作表过大，须配置检查范围")]
    for row in range(2, ws.max_row + 1):
        label = _text(ws.cell(row, 1).value)
        if not any(word in label for word in ("合计", "小计", "总计")):
            continue
        for col in range(2, min(ws.max_column, 20) + 1):
            target = ws.cell(row, col)
            if target.value is None:
                continue
            rule_id = f"AUTO:{sheet}!{target.coordinate}"
            header = _text(ws.cell(1, col).value)
            if not header or unit is None:
                results.append(Result(rule_id, "自动纵向加计", SKIP, reason="列标题或金额单位未确认"))
                continue
            start = row - 1
            while start > 1 and _text(ws.cell(start, 1).value) and ws.cell(start, col).value is not None:
                start -= 1
            start += 1
            labels = [_text(ws.cell(index, 1).value) for index in range(start, row)]
            if not labels or any(any(word in text for word in ("小计", "合计", "总计")) for text in labels):
                results.append(Result(rule_id, "自动纵向加计", SKIP, reason="明细区间为空或含嵌套小计，须配置规则"))
                continue
            total = Decimal(0)
            origins = []
            try:
                for index, detail_label in zip(range(start, row), labels):
                    if "其中" in detail_label:
                        continue
                    value, origin = source.cell(sheet, ws.cell(index, col).coordinate, unit)
                    total += -abs(value) if detail_label.startswith("减") else value
                    origins.append(origin)
                actual, origin = source.cell(sheet, target.coordinate, unit)
                results.append(Result(rule_id, "自动纵向加计", PASS if abs(total - actual) <= tolerance else FAIL,
                                      f"{sheet}!{ws.cell(start, col).coordinate}:{ws.cell(row - 1, col).coordinate} = {target.coordinate}",
                                      total, actual, total - actual, sources=tuple((*origins, origin))))
            except Unavailable as error:
                results.append(Result(rule_id, "自动纵向加计", SKIP, reason=str(error)))
    return results


def _scope_allowed(row, params, report_scope):
    selected = _text(report_scope)
    configured = _text(row.get("报表范围"))
    base = _text(params.get("报表范围"))
    if selected and configured:
        return selected == configured
    if selected and base and base != "待确认":
        return selected == base
    if base == "待确认":
        return bool(selected and configured == selected)
    if configured:
        return bool(selected and configured == selected)
    return True


def _issue_status(reason):
    if "待绑定" in reason:
        return "待绑定"
    if "重复" in reason:
        return "重复匹配"
    if "公式" in reason or "Excel COM" in reason:
        return "公式问题"
    if "金额缺失" in reason or "金额无效" in reason:
        return "金额问题"
    if "单位" in reason or "口径" in reason or "报表范围" in reason:
        return "口径未确认"
    return "定位失败"


def _run_rules(params, locations, rules, auto, sources, tolerance, scope, report_scope):
    results = []
    facts = {}
    failures = {}
    units = {}
    for kind in sources:
        try:
            units[kind] = _unit(params.get("GET表金额单位" if kind == "GET" else "财务报表金额单位"))
        except Unavailable as error:
            units[kind] = None
            failures[f"UNIT_{kind}"] = str(error)
    for code, row in locations.items():
        kind = _text(row.get("文件类型")).upper()
        if kind not in sources:
            failures[code] = "文件类型未配置或输入文件缺失"
            continue
        try:
            if not _scope_allowed(row, params, report_scope):
                raise Unavailable("报表范围未确认或与本次检查口径不一致")
            if units[kind] is None:
                raise Unavailable("金额单位未确认")
            sheet, address = _locate(sources[kind], row)
            facts[code] = sources[kind].cell(sheet, address, units[kind])
        except Unavailable as error:
            failures[code] = str(error)
    for sheet_name, no, rule in rules:
        category = "纵向加计" if sheet_name == SHEETS[2] and _text(rule.get("检查类型")) == "纵向" else "横向加计" if sheet_name == SHEETS[2] else "勾稽"
        if scope != "全部" and scope not in {category, "附注检查" if category in {"纵向加计", "横向加计"} else category}:
            continue
        rule_id = _text(rule.get("规则编号"))
        if sheet_name == SHEETS[2] and _text(rule.get("检查类型")) not in {"纵向", "横向"}:
            results.append(Result(rule_id, category, SKIP, reason="检查类型须为纵向或横向"))
            continue
        if not _enabled(rule.get("启用")):
            results.append(Result(rule_id, category, NA, reason="规则未启用"))
            continue
        rule_scope = _text(rule.get("报表范围"))
        if rule_scope and rule_scope != _text(report_scope):
            results.append(Result(rule_id, category, NA, reason="规则报表范围与本次检查口径不一致"))
            continue
        condition = _text(rule.get("适用条件"))
        if condition in {"否", "不适用"}:
            results.append(Result(rule_id, category, NA, reason=f"适用条件: {condition}"))
            continue
        if condition and condition not in {"是", "适用"}:
            results.append(Result(rule_id, category, SKIP, reason="适用条件须人工确认；当前仅支持 是/否/适用/不适用"))
            continue
        expression = _text(rule.get("计算表达式") if sheet_name == SHEETS[2] else rule.get("左侧表达式"))
        target = _text(rule.get("目标数据编码") or rule.get("目标单元格")) if sheet_name == SHEETS[2] else _text(rule.get("右侧表达式"))
        if not expression or not target:
            results.append(Result(rule_id, category, SKIP, reason="规则表达式或目标缺失"))
            continue
        default_kind = "GET" if category != "勾稽" else "REPORT"
        default_sheet = _text(rule.get("工作表"))
        if sheet_name == SHEETS[2] and target in locations:
            default_kind = _text(locations[target].get("文件类型")).upper()
            default_sheet = _text(locations[target].get("工作表"))
        try:
            left, left_sources = _expression(expression, facts, sources, default_kind, default_sheet, units)
            if sheet_name == SHEETS[2] and re.fullmatch(r"\$?[A-Z]{1,3}\$?\d+", target, re.I):
                if units[default_kind] is None:
                    raise Unavailable("金额单位未确认")
                right, origin = sources[default_kind].cell(default_sheet, target.replace("$", ""), units[default_kind])
                right_sources = (origin,)
            elif target in facts:
                right, right_sources = facts[target][0], (facts[target][1],)
            else:
                right, right_sources = _expression(target, facts, sources, default_kind, default_sheet, units)
            origins = tuple(dict.fromkeys((*left_sources, *right_sources)))
            is_ratio = any(sources[origin.kind].is_percent(origin) for origin in origins)
            specific = _number(rule.get("容差")) if sheet_name == SHEETS[3] else None
            rule_tolerance = specific if specific is not None else _number(params.get("比例检查容差")) if is_ratio else tolerance
            if rule_tolerance is None or rule_tolerance < 0:
                raise Unavailable("容差无效")
            diff = left - right
            results.append(Result(rule_id, category, PASS if abs(diff) <= rule_tolerance else FAIL,
                                  f"{expression} → {left}; {target} → {right}", left, right, diff,
                                  sources=origins))
        except (Unavailable, ValueError, KeyError, ZeroDivisionError) as error:
            reasons = "; ".join(f"{code}: {reason}" for code, reason in failures.items()
                           if code in expression or code in target)
            results.append(Result(rule_id, category, SKIP, f"{expression} = {target}",
                                  reason=(str(error) + ("; " + reasons if reasons else ""))))
    coverage = []
    for kind, source in sources.items():
        if kind != "GET":
            continue
        configured = {_text(row.get("工作表")) for row in locations.values() if _text(row.get("文件类型")).upper() == kind}
        for sheet in source.formulas.sheetnames:
            if sheet.startswith("_") or source.formulas[sheet].sheet_state != "visible":
                continue
            coverage.append((sheet, "已配置" if sheet in configured else "未配置", "" if sheet in configured else "未设置数据定位"))
    for code, reason in failures.items():
        coverage.append((code, _issue_status(reason), reason))
    active_auto = [row for _, row in auto if _enabled(row.get("启用"))
                   and _text(row.get("识别类型")) in {"合计行", "未配置附注"}]
    if active_auto:
        for sheet, status, _ in coverage:
            applicable = any(_text(row.get("识别类型")) == "合计行" or
                             any(part in sheet for part in _text(row.get("关键词")).split("|") if part)
                             for row in active_auto)
            if status == "未配置" and applicable:
                detected = _auto_cast(sources["GET"], sheet, units["GET"], tolerance)
                results.extend(detected or [Result(f"AUTO:{sheet}", "自动识别候选", SKIP,
                                                   reason="未识别到可安全加计的明细表；须配置规则")])
    return results, coverage


def check(get_path: Path, report_path: Path, rules_path: Path, out: Path,
          *, scope="全部", report_scope: str | None = None,
          tolerance: Decimal | None = None, recalculate: bool | None = None):
    inputs = tuple(Path(path).resolve() for path in (get_path, report_path, rules_path))
    if any(path.suffix.lower() != ".xlsx" or not path.is_file() for path in inputs):
        raise ValueError("输入须为现有 .xlsx 文件")
    params, locations, rules, auto = load_rules(rules_path)
    if tolerance is None:
        tolerance = _number(params.get("金额检查容差"))
    if tolerance is None or tolerance < 0:
        raise ValueError("金额容差须为非负数")
    if scope not in {"全部", "附注检查", "纵向加计", "横向加计", "勾稽"}:
        raise ValueError("检查范围无效")
    if report_scope not in {None, "合并", "母公司"}:
        raise ValueError("报表口径须为合并或母公司")
    if recalculate is None:
        recalculate = _enabled(params.get("是否重新计算Excel"))
    with TemporaryDirectory(prefix="catie-") as directory:
        sources = {}
        for kind, path in (("GET", inputs[0]), ("REPORT", inputs[1])):
            readable = path
            recalculated, error = False, "公式尚未经 Excel COM 重算"
            if recalculate:
                readable = Path(directory) / f"{kind}.xlsx"
                recalculated, error = _recalculate_copy(path, readable)
            sources[kind] = ExcelSource(kind, path, readable, recalculated, error)
        try:
            results, coverage = _run_rules(params, locations, rules, auto, sources,
                                           tolerance, scope, report_scope)
        finally:
            for source in sources.values():
                source.close()
    output = Path(out).resolve()
    if any(output == path.resolve() or output in path.resolve().parents for path in inputs):
        raise ValueError("输出目录不能覆盖输入")
    destination = output / uuid4().hex
    destination.mkdir(parents=True, exist_ok=False)
    target = destination / "checks.xlsx"
    _export(target, results, coverage, inputs, tolerance)
    return target, results


def _export(path, results, coverage, inputs, tolerance):
    book = Workbook()
    summary = book.active
    summary.title = "Summary"
    summary.append(("状态", "数量"))
    for status in (PASS, FAIL, SKIP, NA):
        summary.append((status, sum(item.status == status for item in results)))
    summary.append(("金额容差（元）", str(tolerance)))
    sheet = book.create_sheet("Results")
    sheet.append(("规则编号", "类型", "状态", "计算过程", "左侧金额（元）", "右侧金额（元）", "差异（元）", "原因", "来源", "跳转"))
    for item in results:
        source_text = "; ".join(source.label() for source in item.sources)
        sheet.append((item.rule_id, item.category, item.status, item.expression,
                      str(item.left) if item.left is not None else None,
                      str(item.right) if item.right is not None else None,
                      str(item.difference) if item.difference is not None else None,
                      item.reason, source_text, "打开源单元格" if item.sources else None))
        if item.sources:
            target_source = item.sources[-1]
            sheet.cell(sheet.max_row, 10).hyperlink = f"file:///{target_source.path.as_posix()}#'{target_source.sheet}'!{target_source.address}"
            sheet.cell(sheet.max_row, 10).style = "Hyperlink"
    coverage_sheet = book.create_sheet("Coverage")
    coverage_sheet.append(("工作表或编码", "覆盖状态", "原因"))
    for item in coverage:
        coverage_sheet.append(item)
    info = book.create_sheet("RunInfo")
    for label, source in (("GET", inputs[0]), ("REPORT", inputs[1]), ("RULES", inputs[2])):
        info.append((label + "_path", str(source.resolve())))
        info.append((label + "_sha256", sha256(source.read_bytes()).hexdigest()))
    book.save(path)
    book.close()
