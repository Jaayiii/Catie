"""Explicit Word fact bindings and cross-table checks."""

from decimal import Decimal
from pathlib import PureWindowsPath

from catie.models import CheckConfig, CheckResult, DocumentSnapshot, WordFactBinding
from .expression import MissingFact, evaluate


def _bind(snapshot: DocumentSnapshot, binding: WordFactBinding) -> tuple[Decimal | None, str, str]:
    if PureWindowsPath(binding.document).name != snapshot.path.name:
        return None, "", "绑定文档名与输入 Word 不一致"
    candidates = []
    for table in snapshot.tables:
        if table.heading != binding.heading:
            continue
        for header_index, row in enumerate(table.rows):
            columns = [i for i, cell in enumerate(row) if cell is not None and cell.text.strip() == binding.column_label]
            if len(columns) != 1:
                continue
            col = columns[0]
            for row_index in range(header_index + 1, len(table.rows)):
                first = table.rows[row_index][0]
                if first is None or first.text.strip() != binding.row_label:
                    continue
                cell = table.rows[row_index][col]
                if cell is not None:
                    candidates.append((cell.amount, cell.xml_id, first.text.strip()))
    if len(candidates) != 1:
        return None, "", "目标表格或行列标签缺失/重复"
    amount, coordinate, label = candidates[0]
    if binding.expected_label and label != binding.expected_label:
        return None, coordinate, "预期标签不匹配"
    if amount is None:
        return None, coordinate, "金额为空或不是合法数字"
    return amount, coordinate, ""


def execute_tiein(snapshot: DocumentSnapshot, config: CheckConfig) -> list[CheckResult]:
    facts = {}
    coordinates = {}
    results = []
    for binding in config.word_bindings:
        amount, coordinate, reason = _bind(snapshot, binding)
        facts[binding.fact_code] = amount * (Decimal("10000") if binding.unit == "万元" else Decimal("1")) if amount is not None else None
        coordinates[binding.fact_code] = coordinate
        if reason:
            results.append(CheckResult(binding.binding_id, "BINDING", "REVIEW" if not coordinate else "SKIP",
                                       binding.heading, 0, reason=reason, coordinates=(coordinate,) if coordinate else ()))
    body = "\n".join(snapshot.paragraphs)
    for rule in config.check_rules:
        if not rule.enabled:
            results.append(CheckResult(rule.rule_id, rule.category, "N_A", "", 0,
                                       reason="配置禁用，未执行", severity=rule.severity, unit=rule.unit))
            continue
        if rule.category == "TEXT":
            found = rule.left_expr in body
            results.append(CheckResult(rule.rule_id, "TEXT", "PASS" if found else "REVIEW", "", 0,
                                       reason="" if found else "正文未发现预期文本；正文外区域未核对",
                                       severity=rule.severity, unit=rule.unit))
            continue
        from .expression import dependencies
        used = dependencies(rule.left_expr) | dependencies(rule.right_expr)
        sources = tuple(coordinates[name] for name in sorted(used) if coordinates.get(name))
        periods = {binding.period for binding in config.word_bindings if binding.fact_code in used}
        scopes = {binding.scope for binding in config.word_bindings if binding.fact_code in used}
        invalid_periods = (rule.category == "TIE_IN" and len(periods) != 1) or (rule.category == "CROSS_PERIOD" and len(periods) < 2)
        if invalid_periods or len(scopes) != 1:
            results.append(CheckResult(rule.rule_id, rule.category, "REVIEW", "", 0,
                                       reason="金额范围或期间与规则类别不一致", coordinates=sources,
                                       tolerance=rule.tolerance, severity=rule.severity, unit=rule.unit))
            continue
        try:
            left = evaluate(rule.left_expr, facts)
            right = evaluate(rule.right_expr, facts)
        except MissingFact as error:
            results.append(CheckResult(rule.rule_id, rule.category, "SKIP", "", 0,
                                       reason=str(error), coordinates=sources,
                                       tolerance=rule.tolerance, severity=rule.severity, unit=rule.unit))
            continue
        except (ValueError, ZeroDivisionError) as error:
            results.append(CheckResult(rule.rule_id, rule.category, "ERROR", "", 0,
                                       reason=str(error), coordinates=sources,
                                       tolerance=rule.tolerance, severity=rule.severity, unit=rule.unit))
            continue
        difference = left - right
        results.append(CheckResult(rule.rule_id, rule.category,
                                   "PASS" if abs(difference) <= rule.tolerance else "FAIL", "", 0,
                                   left=left, right=right, difference=difference, tolerance=rule.tolerance,
                                   coordinates=sources, severity=rule.severity, unit=rule.unit,
                                   period=";".join(sorted(periods))))
    return results
