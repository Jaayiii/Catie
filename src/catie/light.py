"""Read-only Excel GET/report checker driven by CATIE检查规则.xlsx."""

import ast
from contextlib import ExitStack
from dataclasses import dataclass, replace
from decimal import Decimal
from hashlib import sha256
from pathlib import Path
import re
import shutil
from tempfile import TemporaryDirectory
from uuid import uuid4

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import range_boundaries

from .money import parse_money
from .excel_io import open_excel, readable_excel, validate_excel, convert_copy


SHEETS = ("01_基础参数", "02_数据定位", "03_纵横向检查", "04_勾稽检查", "05_自动识别")
PASS, FAIL, SKIP, UNFILLED, NA, PENDING = "通过", "异常", "无法检查", "未填写/待确认", "不适用", "待确认/未启用"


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
    object_name: str = ""
    logic: str = ""
    left_meaning: str = ""
    right_meaning: str = ""
    edit_location: str = ""
    source_location: str = ""
    suggestion: str = ""
    current_amount: Decimal | None = None
    expected_amount: Decimal | None = None
    internal_type: str = ""
    feedback: str = ""


class Unavailable(ValueError):
    pass


class MissingValue(Unavailable):
    def __init__(self, source):
        self.source = source
        super().__init__(f"金额缺失: {source.label()}")


def _truly_blank(sources, origin):
    source = sources[origin.kind]
    formula = source.formulas[origin.sheet][origin.address]
    value = source.values[origin.sheet][origin.address].value
    if formula.data_type == "f" and value is None:
        return False  # A missing formula cache is not evidence of an empty amount.
    return value is None or isinstance(value, str) and not value.strip()


def _pending_feedback(rule, locations, referenced, params, report_scope, is_cast):
    unbound = [code for code in referenced if _text(locations[code].get("定位状态")) == "待绑定"]
    if unbound:
        names = list(dict.fromkeys(_text(locations[code].get("数据名称")) or code for code in unbound))
        label = "、".join(name[:24] for name in names[:2])
        return f"待绑定：{label}" + (f"等 {len(unbound)} 处" if len(unbound) > 2 else "")
    if any(not _scope_allowed(locations[code], params, report_scope) for code in referenced):
        return "待确认报表口径"
    return "待确认加计范围并启用" if is_cast else "待确认勾稽关系并启用"


def _feedback(item):
    if item.feedback:
        return item.feedback
    if item.status == PASS:
        return "核对通过"
    if item.status == FAIL:
        return "金额存在差异，需复核"
    if item.status == NA:
        if "全空不适用" in item.reason:
            return "明细及合计均为空，本项不适用"
        if "报表范围" in item.reason:
            return "不属于本次报表口径"
        return "规则适用条件不成立"
    if item.status == PENDING:
        return "待确认规则是否启用"
    if item.status == UNFILLED:
        return "待确认附注是否需填列"
    for word, summary in (("报表范围", "待确认报表口径"), ("待绑定", "待绑定取数位置"),
                          ("公式缓存", "待重算公式缓存"), ("工作表不存在", "待核对工作表名称"),
                          ("金额无效", "待核对金额格式"), ("附注数据缺失", "报表有金额，待补充附注"),
                          ("列示合计缺失", "明细有金额，待补充合计"),
                          ("合并区域", "待改正合并单元格定位"),
                          ("关键词", "待确认行列定位"), ("表达式", "待确认计算公式")):
        if word in item.reason:
            return summary
    return "待核对取数配置或计算条件"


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
    with open_excel(path, read_only=True, data_only=True) as book:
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


def _recalculate_copy(path: Path, temp: Path):
    """Recalculate only the temporary copy in a private Excel process."""
    shutil.copy2(path, temp)
    try:
        convert_copy(path, temp, recalculate=True)
        return True, ""
    except RuntimeError as error:
        return False, str(error)


class ExcelSource:
    def __init__(self, kind: str, original: Path, readable: Path, recalculated: bool, recalc_error: str):
        self.kind, self.original = kind, original
        self.formulas = load_workbook(readable, data_only=False, read_only=False)
        try:
            self.values = load_workbook(readable, data_only=True, read_only=False)
        except Exception:
            self.formulas.close()
            raise
        self.recalculated, self.recalc_error = recalculated, recalc_error

    def close(self):
        self.formulas.close()
        self.values.close()

    def is_percent(self, source: Source):
        cell = self.formulas[source.sheet][source.address]
        return "%" in cell.number_format or isinstance(cell.value, str) and cell.value.strip().endswith(("%", "％"))

    def cell(self, sheet: str, address: str, unit: Decimal, *, blank_zero=False):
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
        origin = Source(self.kind, self.original, sheet, address)
        if isinstance(formula, MergedCell):
            raise Unavailable(f"定位指向合并区域的非首单元格: {origin.label()}")
        if formula.data_type == "f" and value.value is None:
            raise Unavailable(f"公式缓存缺失: {origin.label()}; {self.recalc_error}")
        try:
            amount = _number(value.value)
        except ValueError as error:
            raise Unavailable(f"金额无效 {sheet}!{address}: {error}") from error
        if amount is None:
            if blank_zero:
                return Decimal(0), origin
            raise MissingValue(origin)
        is_ratio = (isinstance(value.value, str) and value.value.strip().endswith(("%", "％"))) or "%" in formula.number_format
        return amount * (Decimal(1) if is_ratio else unit), origin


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


_SUM = re.compile(r"SUM\(\s*(((?:(?:GET|REPORT)!)?(?:'[^']+'|[^!: +*/\s]+)!)?\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)\s*\)", re.I)


def _expression(expression: str, facts, sources, default_kind: str, default_sheet: str, units,
                *, blank_zero=False):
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
            if re.fullmatch(r"[A-Z]{1,3}\d+", node.id, re.I):
                if units[default_kind] is None:
                    raise Unavailable("金额单位未确认")
                value, origin = sources[default_kind].cell(default_sheet, node.id.upper(),
                                                            units[default_kind], blank_zero=blank_zero)
                traces.append(origin)
                return value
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
            kind = default_kind
            if sheet.startswith(("GET!", "REPORT!")):
                kind, sheet = sheet.split("!", 1)
                sheet = sheet.strip("'")
            source = sources[kind]
            if units[kind] is None:
                raise Unavailable("金额单位未确认")
            if sheet not in source.formulas:
                raise Unavailable(f"SUM 工作表不存在: {sheet}")
            left, top, right, bottom = range_boundaries(area.replace("$", ""))
            if None in (left, top, right, bottom) or (right - left + 1) * (bottom - top + 1) > 5000:
                raise Unavailable("SUM 区间无效或过大")
            total = Decimal(0)
            for row in range(top, bottom + 1):
                label = ""
                # Period columns share a label column. The adjacent column may
                # be another amount (including numeric text), not a row label.
                for label_col in range(left - 1, 0, -1):
                    label_cell = source.formulas[sheet].cell(row, label_col)
                    if label_cell.data_type == "f" or not isinstance(label_cell.value, str):
                        continue
                    try:
                        _number(label_cell.value)
                    except ValueError:
                        label = re.sub(r"\s+", "", _text(label_cell.value))
                        break
                if "其中" in label:
                    continue
                if "小计" in label or "合计" in label or "总计" in label:
                    raise Unavailable("SUM 区间包含小计/合计，须明确明细范围")
                for col in range(left, right + 1):
                    cell = source.formulas[sheet].cell(row, col)
                    value, origin = source.cell(sheet, cell.coordinate, units[kind], blank_zero=blank_zero)
                    total += -abs(value) if label.startswith("减") else value
                    traces.append(origin)
            return total
        if (isinstance(node, ast.Call) and isinstance(node.func, ast.Name)
                and node.func.id == "CELL" and not node.keywords and len(node.args) == 3
                and all(isinstance(arg, ast.Constant) and isinstance(arg.value, str) for arg in node.args)):
            kind, sheet, address = (arg.value for arg in node.args)
            if kind not in sources or units[kind] is None:
                raise Unavailable("CELL 文件类型或金额单位无效")
            value, origin = sources[kind].cell(sheet, address, units[kind], blank_zero=blank_zero)
            traces.append(origin)
            return value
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
    canonical = lambda value: "母公司" if _text(value) == "单体" else _text(value)
    selected = canonical(report_scope)
    configured = canonical(row.get("报表范围"))
    base = canonical(params.get("报表范围"))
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
    if "金额缺失" in reason:
        return UNFILLED
    if "金额无效" in reason:
        return "金额问题"
    if "单位" in reason or "口径" in reason or "报表范围" in reason:
        return "口径未确认"
    return "定位失败"


def _position(row):
    if not row:
        return ""
    sheet, cell = _text(row.get("工作表")), _text(row.get("单元格"))
    return f"{sheet}!{cell}" if sheet and cell else ""


def _describe_result(item, sheet_name, rule, locations, related_items):
    """Attach reviewer-facing text without changing calculation or status."""
    is_cast = sheet_name == SHEETS[2]
    target = _text(rule.get("目标数据编码") or rule.get("目标单元格")) if is_cast else _text(rule.get("右侧表达式"))
    target_row = locations.get(target)
    linked = related_items.get(target, "") if is_cast else ""
    if is_cast:
        period = next((word for word in ("期末", "期初", "本期", "上期") if word in linked), "")
        subject = linked.replace(" ", "").replace(period, "") if linked else ""
        object_name = f"{subject}附注{period}合计" if subject and period else f"{_text(rule.get('工作表'))}合计"
        logic = (f"合计应等于各明细项目{period}金额之和" if item.category == "纵向加计" else
                 "期末金额应与期初、增加及减少等变动项目按规则勾稽")
        left_meaning, right_meaning = "明细项目计算金额", "附注列示合计金额"
    else:
        object_name = _text(rule.get("检查事项")) or item.rule_id
        logic = "同一项目及期间的报表与附注金额应一致"
        left_code = _text(rule.get("左侧表达式"))
        left_row = locations.get(left_code)
        left_meaning = (_text(left_row.get("数据名称")) if left_row else "左侧表达式计算金额")
        right_meaning = (_text(target_row.get("数据名称")) if target_row else "右侧表达式计算金额")
    edit_location = (_text(rule.get("目标位置")) or _position(target_row) or
                     (f"{_text(rule.get('工作表'))}!{_text(rule.get('目标单元格'))}"
                      if is_cast and _text(rule.get("目标单元格")) else ""))
    if not edit_location and item.sources:
        chosen = next((source for source in reversed(item.sources) if source.kind == "GET"), item.sources[-1])
        edit_location = f"{chosen.sheet}!{chosen.address}"
    actual_sources = "; ".join(source.label() for source in item.sources)
    configured_source = _text(rule.get("来源位置"))
    source_location = (f"{configured_source}（实际取数：{actual_sources}）"
                       if configured_source and actual_sources else configured_source or actual_sources)
    if item.status == PASS:
        suggestion = "核对通过，无需修改"
    elif item.status == FAIL:
        suggestion = f"复核明细与列示口径，并检查 {edit_location or '目标单元格'} 的金额或公式"
    elif item.status == UNFILLED:
        suggestion = f"确认项目是否适用；核实后填写 {edit_location or '目标单元格'}"
    elif item.status == SKIP:
        suggestion = (f"补充 {edit_location or '附注目标单元格'} 的金额后重新检查"
                      if "附注数据缺失" in item.reason else
                      f"核实 {edit_location or '规则定位'} 及取数原因后重新检查")
    elif item.status == NA:
        suggestion = "本次不适用，无需执行本规则"
    else:
        suggestion = _feedback(item)
    return replace(item,
                   object_name=_text(rule.get("核对对象")) or object_name,
                   logic=_text(rule.get("规则说明")) or logic,
                   left_meaning=_text(rule.get("左侧含义")) or left_meaning,
                   right_meaning=_text(rule.get("右侧含义")) or right_meaning,
                   edit_location=edit_location,
                   source_location=source_location,
                   suggestion=suggestion if item.status in {NA, PENDING} else _text(rule.get("修改建议")) or suggestion,
                   current_amount=item.right,
                   expected_amount=item.left,
                   feedback=_feedback(item))


def _run_rules(params, locations, rules, auto, sources, tolerance, scope, report_scope):
    results = []
    facts = {}
    failures = {}
    missing = {}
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
        except MissingValue as error:
            missing[code] = error.source
            failures[code] = str(error)
        except Unavailable as error:
            failures[code] = str(error)
    for sheet_name, no, rule in rules:
        rule_id = _text(rule.get("规则编号"))
        is_cross_note = sheet_name == SHEETS[3] and (rule_id.startswith("XN") or _text(rule.get("检查类型")) in {"附注之间勾稽", "CROSS_NOTE"})
        category = ("纵向加计" if sheet_name == SHEETS[2] and _text(rule.get("检查类型")) == "纵向" else
                    "横向加计" if sheet_name == SHEETS[2] else
                    "附注之间勾稽检查" if is_cross_note else "勾稽")
        if scope != "全部" and scope not in {category, "勾稽" if is_cross_note else "附注检查" if category in {"纵向加计", "横向加计"} else category}:
            continue
        expression = _text(rule.get("计算表达式") if sheet_name == SHEETS[2] else rule.get("左侧表达式"))
        target = _text(rule.get("目标数据编码") or rule.get("目标单元格")) if sheet_name == SHEETS[2] else _text(rule.get("右侧表达式"))
        referenced_codes = [code for code in locations
                            if re.search(rf"(?<!\w){re.escape(code)}(?!\w)", expression + " " + target)]
        report_blanks = [missing[code] for code in referenced_codes if code in missing
                         and missing[code].kind == "REPORT" and _truly_blank(sources, missing[code])]
        report_errors = [code for code in referenced_codes if code in failures and code not in missing
                         and _text(locations[code].get("文件类型")).upper() == "REPORT"]
        # CELL references can be used without a location code. Check them even
        # when an earlier GET term would otherwise stop expression evaluation.
        for text in (expression, target):
            try:
                if len(text) > 512:
                    continue
                tree = ast.parse(_SUM.sub(lambda m: f'SUM_RANGE("{m.group(1)}")', text), mode="eval")
                if len(list(ast.walk(tree))) > 96:
                    continue
                for node in ast.walk(tree):
                    if (isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "CELL"
                            and len(node.args) == 3 and not node.keywords
                            and all(isinstance(arg, ast.Constant) and isinstance(arg.value, str) for arg in node.args)
                            and node.args[0].value == "REPORT"):
                        try:
                            sources["REPORT"].cell(node.args[1].value, node.args[2].value, Decimal(1))
                        except MissingValue as error:
                            if _truly_blank(sources, error.source):
                                report_blanks.append(error.source)
                        except (Unavailable, ValueError, KeyError):
                            report_errors.append("CELL")
            except (SyntaxError, ValueError):
                pass
        if expression and target and report_blanks and not report_errors:
            origins = tuple(dict.fromkeys(report_blanks))
            results.append(Result(rule_id, category, NA, f"{expression} = {target}",
                                  reason="报表金额为空，本项不适用", sources=origins,
                                  feedback="报表金额为空，本项不适用"))
            continue
        if sheet_name == SHEETS[2] and _text(rule.get("检查类型")) not in {"纵向", "横向"}:
            results.append(Result(rule_id, category, SKIP, reason="检查类型须为纵向或横向"))
            continue
        if not _enabled(rule.get("启用")):
            summary = _pending_feedback(rule, locations, referenced_codes, params, report_scope, sheet_name == SHEETS[2])
            positions = "；".join(f"{code}: {_position(locations[code])}" for code in referenced_codes)
            reason = summary + "；规则未启用" + ("；配置位置：" + positions if positions else "")
            results.append(Result(rule_id, category, PENDING, reason=reason, feedback=summary))
            continue
        rule_scope = _text(rule.get("报表范围"))
        if rule_scope and rule_scope != _text(report_scope):
            results.append(Result(rule_id, category, NA, reason="规则报表范围与本次检查口径不一致"))
            continue
        condition = _text(rule.get("适用条件"))
        if condition in {"否", "不适用"}:
            results.append(Result(rule_id, category, NA, reason=f"适用条件: {condition}"))
            continue
        if not expression or not target:
            results.append(Result(rule_id, category, SKIP, reason="规则表达式或目标缺失"))
            continue
        default_kind = "GET" if category != "勾稽" else "REPORT"
        default_sheet = _text(rule.get("工作表"))
        if sheet_name == SHEETS[2] and target in locations:
            default_kind = _text(locations[target].get("文件类型")).upper()
            default_sheet = _text(locations[target].get("工作表"))
        blank_zero = (_text(rule.get("空白明细处理") or rule.get("空白按零") or
                            rule.get("空白单元格处理")) in {"按零", "是", "0"} or
                      sheet_name == SHEETS[2] and target in facts and "目标有值时空白明细按零" in condition)
        left = right = None
        left_sources = right_sources = ()
        blocked = [(code, failures[code]) for code in referenced_codes
                   if code in failures and code not in missing]
        if blocked:
            # Configuration failures take precedence over blank detail cells. In
            # particular, an incompatible scope must never look like missing data.
            origins = tuple(Source(_text(locations[code].get("文件类型")).upper(),
                                   sources[_text(locations[code].get("文件类型")).upper()].original,
                                   _text(locations[code].get("工作表")), _text(locations[code].get("单元格")))
                            for code, _ in blocked
                            if _text(locations[code].get("文件类型")).upper() in sources
                            and _text(locations[code].get("单元格")))
            results.append(Result(rule_id, category, SKIP, f"{expression} = {target}",
                                  reason="取数配置不匹配: " + "; ".join(f"{code}: {reason}" for code, reason in blocked),
                                  sources=origins))
            continue
        if sheet_name == SHEETS[2] and "全空不适用" in condition:
            # Honour this explicit rule option only when every referenced amount
            # is truly blank. Zero amounts, formulas without caches and failed
            # locations cannot establish non-applicability.
            probe_facts = {**facts, **{code: (Decimal(0), origin) for code, origin in missing.items()}}
            try:
                _, probe_left = _expression(expression, probe_facts, sources, default_kind, default_sheet,
                                             units, blank_zero=True)
                _, probe_right = _expression(target, probe_facts, sources, default_kind, default_sheet,
                                              units, blank_zero=True)
                probe_origins = tuple(dict.fromkeys((*probe_left, *probe_right)))
                if probe_origins and all(
                    sources[o.kind].formulas[o.sheet][o.address].data_type != "f"
                    and not _text(sources[o.kind].values[o.sheet][o.address].value)
                    for o in probe_origins
                ):
                    results.append(Result(rule_id, category, NA, f"{expression} = {target}",
                                          reason="规则明确全空不适用：合计及全部参与明细均为空", sources=probe_origins))
                    continue
            except (Unavailable, ValueError, KeyError, ZeroDivisionError):
                pass
        try:
            left, left_sources = _expression(expression, facts, sources, default_kind, default_sheet,
                                             units, blank_zero=blank_zero)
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
            operator = _text(rule.get("运算符") or rule.get("规则类型") or rule.get("比较方式")) or "EQ"
            if operator == "EQ" and _text(rule.get("检查类型")) in {"EQ", "LE", "GE", "RATIO", "CONDITIONAL"}:
                operator = _text(rule.get("检查类型"))
            if operator == "RATIO":
                specific = _number(rule.get("比例容差"))
                configured = _number(params.get("比例检查容差"))
                rule_tolerance = specific if specific is not None else configured if configured is not None else Decimal(0)
            else:
                specific = _number(rule.get("容差")) if sheet_name == SHEETS[3] else None
                rule_tolerance = specific if specific is not None else _number(params.get("比例检查容差")) if is_ratio else tolerance
            if rule_tolerance is None or rule_tolerance < 0:
                raise Unavailable("容差无效")
            diff = left - right
            if operator not in {"EQ", "LE", "GE", "RATIO", "CONDITIONAL"}:
                raise Unavailable(f"不支持的规则运算符: {operator}")
            if operator == "LE":
                passed = diff <= rule_tolerance
            elif operator == "GE":
                passed = diff >= -rule_tolerance
            elif operator == "RATIO":
                if right == 0:
                    raise Unavailable("比例规则分母为零")
                ratio = left / right
                lower = _number(rule.get("比例下限"))
                upper = _number(rule.get("比例上限"))
                if lower is None and upper is None:
                    raise Unavailable("比例规则须配置比例下限或比例上限")
                passed = (lower is None or ratio >= lower - rule_tolerance) and (upper is None or ratio <= upper + rule_tolerance)
            elif operator == "CONDITIONAL":
                condition_expr = _text(rule.get("条件表达式"))
                if not condition_expr:
                    raise Unavailable("条件规则缺少条件表达式")
                condition_value, condition_sources = _expression(condition_expr, facts, sources, default_kind, default_sheet, units)
                if condition_value == 0:
                    results.append(Result(rule_id, category, NA, f"{condition_expr} = 0", left, right, diff,
                                          "条件不成立", tuple(dict.fromkeys((*origins, *condition_sources)))))
                    continue
                comparison = _text(rule.get("条件成立比较")) or "EQ"
                if comparison not in {"EQ", "LE", "GE"}:
                    raise Unavailable("条件成立比较须为 EQ、LE 或 GE")
                passed = (abs(diff) <= rule_tolerance if comparison == "EQ" else
                          diff <= rule_tolerance if comparison == "LE" else diff >= -rule_tolerance)
            else:
                passed = abs(diff) <= rule_tolerance
            process = f"{expression} → {left}; {target} → {right}"
            if operator == "RATIO":
                process += f"; 比例 → {ratio}"
            results.append(Result(rule_id, category, PASS if passed else FAIL,
                                  process, left, right, diff,
                                  sources=origins))
        except (Unavailable, ValueError, KeyError, ZeroDivisionError) as error:
            reasons = "; ".join(f"{code}: {reason}" for code, reason in failures.items()
                           if code in expression or code in target)
            referenced = [code for code in missing if re.search(rf"(?<!\w){re.escape(code)}(?!\w)",
                                                            expression + " " + target)]
            has_get_blank = any(_text(locations[code].get("文件类型")).upper() == "GET"
                                for code in referenced)
            report_nonzero = any(value != 0 for code, (value, _) in facts.items()
                                 if _text(locations[code].get("文件类型")).upper() == "REPORT"
                                 and re.search(rf"(?<!\w){re.escape(code)}(?!\w)", expression + " " + target))
            missing_input = isinstance(error, MissingValue) or (referenced and "缺少数据编码" in str(error))
            listed_blank_with_detail = (sheet_name == SHEETS[2] and target in missing and
                                        left is not None and left != 0)
            status = (SKIP if (has_get_blank and report_nonzero or listed_blank_with_detail)
                      else UNFILLED) if missing_input else SKIP
            detail = ("报表金额非零，附注数据缺失" if has_get_blank and report_nonzero else
                      "列示合计缺失，明细已有金额" if listed_blank_with_detail else str(error))
            origins = tuple(dict.fromkeys((*left_sources, *right_sources,
                                           *(missing[code] for code in referenced),
                                           *((facts[code][1]) for code in facts if code in expression or code in target))))
            if isinstance(error, MissingValue):
                origins = tuple(dict.fromkeys((*origins, error.source)))
                if error.source.kind == "REPORT" and _truly_blank(sources, error.source):
                    status, detail = NA, "报表金额为空，本项不适用"
            summary = ""
            if status == NA:
                summary = "报表金额为空，本项不适用"
            elif status == UNFILLED:
                positions = list(dict.fromkeys(f"{o.sheet}!{o.address}" for o in origins
                                               if o.kind == "GET" and _truly_blank(sources, o)))
                summary = ("待确认附注填列：" + "、".join(positions[:2]) if positions else
                           "待确认报表填列" if any(o.kind == "REPORT" for o in origins) else
                           "待确认附注是否需填列")
            results.append(Result(rule_id, category, status, f"{expression} = {target}",
                                  left, right, None, detail + ("; " + reasons if reasons else ""), origins,
                                  feedback=summary))
    coverage = []
    active_by_sheet = {}
    for sheet_name, _, rule in rules:
        if not _enabled(rule.get("启用")):
            continue
        if sheet_name == SHEETS[2]:
            name = _text(rule.get("工作表"))
            active_by_sheet[name] = active_by_sheet.get(name, 0) + 1
        else:
            expr = _text(rule.get("左侧表达式")) + " " + _text(rule.get("右侧表达式"))
            for code, row in locations.items():
                if (_text(row.get("文件类型")).upper() == "GET" and
                        re.search(rf"(?<!\w){re.escape(code)}(?!\w)", expr)):
                    name = _text(row.get("工作表"))
                    active_by_sheet[name] = active_by_sheet.get(name, 0) + 1
    for kind, source in sources.items():
        if kind != "GET":
            continue
        configured = {}
        for row in locations.values():
            if _text(row.get("文件类型")).upper() == kind:
                name = _text(row.get("工作表"))
                configured[name] = configured.get(name, 0) + 1
        for sheet in source.formulas.sheetnames:
            if sheet.startswith("_") or source.formulas[sheet].sheet_state != "visible":
                continue
            hints = [name for name, word in (("账龄分组", "账龄"), ("减值分类", "减值"),
                                            ("坏账分类", "坏账"), ("比例列", "比例"),
                                            ("净额列示", "净额")) if word in sheet]
            detail = f"定位 {configured.get(sheet, 0)} 项；启用规则涉及 {active_by_sheet.get(sheet, 0)} 项"
            if hints:
                detail += "；需专项复核: " + "、".join(hints)
            if sheet not in configured:
                detail = "未设置数据定位；" + detail
            coverage.append((sheet, "已配置" if sheet in configured else "未配置", detail))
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
    rule_index = {_text(rule.get("规则编号")): (sheet_name, rule)
                  for sheet_name, _, rule in rules}
    related_items = {_text(rule.get("右侧表达式")): _text(rule.get("检查事项"))
                     for sheet_name, _, rule in rules if sheet_name == SHEETS[3]}
    described = [replace(_describe_result(item, *rule_index[item.rule_id], locations, related_items),
                         internal_type="CROSS_NOTE" if item.rule_id.startswith("XN") else
                         _text(rule_index[item.rule_id][1].get("运算符") or rule_index[item.rule_id][1].get("规则类型")) or "EQ")
                 if item.rule_id in rule_index else item for item in results]
    return [replace(item, feedback=_feedback(item)) for item in described], coverage


def check(get_path: Path, report_path: Path, rules_path: Path, out: Path,
          *, scope="全部", report_scope: str | None = None,
          tolerance: Decimal | None = None, recalculate: bool | None = None):
    inputs = tuple(Path(path).resolve() for path in (get_path, report_path, rules_path))
    for path in inputs:
        validate_excel(path)
    params, locations, rules, auto = load_rules(rules_path)
    if tolerance is None:
        tolerance = _number(params.get("金额检查容差"))
    if tolerance is None or tolerance < 0:
        raise ValueError("金额容差须为非负数")
    if scope not in {"全部", "附注检查", "纵向加计", "横向加计", "勾稽", "附注之间勾稽检查"}:
        raise ValueError("检查范围无效")
    if report_scope not in {None, "合并", "母公司"}:
        raise ValueError("报表口径须为合并或母公司")
    if recalculate is None:
        recalculate = _enabled(params.get("是否重新计算Excel"))
    with TemporaryDirectory(prefix="catie-") as directory, ExitStack() as stack:
        sources = {}
        for kind, path in (("GET", inputs[0]), ("REPORT", inputs[1])):
            readable = stack.enter_context(readable_excel(path))
            recalculated, error = False, "公式尚未经 Excel COM 重算"
            if recalculate:
                cached = Path(directory) / f"{kind}{readable.suffix}"
                recalculated, error = _recalculate_copy(readable, cached)
                readable = cached
            sources[kind] = ExcelSource(kind, path, readable, recalculated, error)
            stack.callback(sources[kind].close)
        results, coverage = _run_rules(params, locations, rules, auto, sources,
                                       tolerance, scope, report_scope)
    output = Path(out).resolve()
    if any(output == path.resolve() or output in path.resolve().parents for path in inputs):
        raise ValueError("输出目录不能覆盖输入")
    destination = output / uuid4().hex
    destination.mkdir(parents=True, exist_ok=False)
    target = destination / "checks.xlsx"
    _export(target, results, coverage, inputs, tolerance,
            report_scope=report_scope, rule_scope=params.get("报表范围"), recalculate=recalculate)
    return target, results


def _export(path, results, coverage, inputs, tolerance, *, report_scope=None, rule_scope=None, recalculate=None):
    book = Workbook()
    summary = book.active
    summary.title = "Summary"
    summary.append(("状态", "数量"))
    for status in (PASS, FAIL, SKIP, UNFILLED, PENDING, NA):
        summary.append((status, sum(item.status == status for item in results)))
    summary.append(("金额容差（元）", str(tolerance)))
    sheet = book.create_sheet("Results")
    sheet.append(("规则编号", "类型", "状态", "计算过程", "左侧金额（元）", "右侧金额（元）", "差异（元）", "原因", "来源", "跳转",
                  "核对对象", "逻辑说明", "左侧含义", "右侧含义", "修改位置", "来源位置", "修改建议", "当前金额（元）", "应有金额（元）", "反馈要点"))
    for item in results:
        source_text = "; ".join(source.label() for source in item.sources)
        sheet.append((item.rule_id, item.category, item.status, item.expression,
                      str(item.left) if item.left is not None else None,
                      str(item.right) if item.right is not None else None,
                      str(item.difference) if item.difference is not None else None,
                      item.reason, source_text, "打开源单元格" if item.sources else None,
                      item.object_name, item.logic, item.left_meaning, item.right_meaning,
                      item.edit_location, item.source_location, item.suggestion,
                      str(item.current_amount) if item.current_amount is not None else None,
                      str(item.expected_amount) if item.expected_amount is not None else None,
                      item.feedback))
        if item.sources:
            target_source = item.sources[-1]
            sheet.cell(sheet.max_row, 10).hyperlink = f"file:///{target_source.path.as_posix()}#'{target_source.sheet}'!{target_source.address}"
            sheet.cell(sheet.max_row, 10).style = "Hyperlink"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.freeze_panes = "A2"
    coverage_sheet = book.create_sheet("Coverage")
    coverage_sheet.append(("工作表或编码", "覆盖状态", "原因"))
    for item in coverage:
        coverage_sheet.append(item)
    coverage_sheet.auto_filter.ref = coverage_sheet.dimensions
    coverage_sheet.freeze_panes = "A2"
    info = book.create_sheet("RunInfo")
    for label, source in (("GET", inputs[0]), ("REPORT", inputs[1]), ("RULES", inputs[2])):
        info.append((label + "_path", str(source.resolve())))
        info.append((label + "_sha256", sha256(source.read_bytes()).hexdigest()))
    info.append(("selected_report_scope", report_scope))
    info.append(("configured_report_scope", rule_scope))
    info.append(("recalculate_requested", recalculate))
    book.save(path)
    book.close()
