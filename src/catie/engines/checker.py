"""Explicit table casting and cross-casting checks."""

from decimal import Decimal

from catie.models import CheckConfig, CheckResult, DocumentSnapshot, TableRule, TableSnapshot


def casting(details: list[Decimal | None], total: Decimal | None,
            tolerance: Decimal = Decimal("0.01")) -> dict:
    if tolerance < 0:
        raise ValueError("容差不能为负")
    if total is None or not details or any(value is None for value in details):
        return {"status": "SKIP", "reason": "缺少金额"}
    actual = sum(details, Decimal("0"))
    difference = actual - total
    return {"status": "PASS" if abs(difference) <= tolerance else "FAIL",
            "actual": actual, "expected": total, "difference": difference}


def _text(table: TableSnapshot, row: int, col: int) -> str:
    if row >= len(table.rows) or col >= len(table.rows[row]):
        return ""
    cell = table.rows[row][col]
    return cell.text.strip() if cell is not None else ""


def _amount(table: TableSnapshot, row: int, col: int, rule: TableRule) -> Decimal | None:
    if row >= len(table.rows) or col >= len(table.rows[row]):
        return None
    cell = table.rows[row][col]
    if cell is None:
        return None
    if cell.amount is not None:
        return cell.amount
    return None


def _locate(table: TableSnapshot, rule: TableRule):
    if table.heading != rule.heading:
        return None
    headers = [i for i, row in enumerate(table.rows) if all(label in [_text(table, i, c) for c in range(len(row))]
                                                   for label in rule.header_signature)]
    if len(headers) != 1:
        return None
    header = headers[0]
    columns = {}
    for label in rule.amount_columns:
        matches = [i for i in range(len(table.rows[header])) if _text(table, header, i) == label]
        if len(matches) != 1:
            return None
        columns[label] = matches[0]
    labels = {}
    for label in (*rule.detail_rows, rule.total_row):
        matches = [i for i in range(header + 1, len(table.rows)) if _text(table, i, 0) == label]
        if len(matches) != 1:
            return None
        labels[label] = matches[0]
    return labels, columns


def execute_checks(snapshot: DocumentSnapshot, config: CheckConfig) -> list[CheckResult]:
    """Check only uniquely identified tables; report every other table for review."""
    results = []
    used = set()
    for rule in config.tables:
        matches = [(table, _locate(table, rule)) for table in snapshot.tables if table.heading == rule.heading]
        valid = [(table, location) for table, location in matches if location is not None]
        if len(valid) != 1 or len(matches) != 1:
            results.append(CheckResult(rule.table_id, "COVERAGE", "REVIEW", rule.table_id, 0,
                                       reason="表格缺失、重复或行列标签不唯一"))
            used.update(table.index for table, _ in matches)
            continue
        table, (labels, columns) = valid[0]
        used.add(table.index)
        for column_name, col in columns.items():
            rows = [labels[label] for label in rule.detail_rows]
            total_row = labels[rule.total_row]
            outcome = casting([_amount(table, row, col, rule) for row in rows],
                              _amount(table, total_row, col, rule), config.tolerance)
            results.append(CheckResult(f"{rule.table_id}:V:{column_name}", "CASTING", outcome["status"],
                                       rule.table_id, table.index, total_row + 1, col + 1,
                                       outcome.get("actual"), outcome.get("expected"), outcome.get("difference"),
                                       config.tolerance, outcome.get("reason", ""),
                                       tuple(f"T{table.index}R{row + 1}C{col + 1}" for row in (*rows, total_row))))
        for target, terms in rule.horizontal_rules:
            for label in (*rule.detail_rows, rule.total_row):
                row = labels[label]
                values = [_amount(table, row, columns[name], rule) for _, name in terms]
                left = _amount(table, row, columns[target], rule)
                if left is None or any(value is None for value in values):
                    status, right, diff, reason = "SKIP", None, None, "缺少金额"
                else:
                    right = sum((sign * value for (sign, _), value in zip(terms, values)), Decimal("0"))
                    diff = left - right
                    status, reason = ("PASS" if abs(diff) <= config.tolerance else "FAIL"), ""
                results.append(CheckResult(f"{rule.table_id}:H:{label}:{target}", "CROSS_CASTING", status,
                                           rule.table_id, table.index, row + 1, columns[target] + 1,
                                           left, right, diff, config.tolerance, reason,
                                           tuple(f"T{table.index}R{row + 1}C{columns[name] + 1}" for _, name in terms)))
    for table in snapshot.tables:
        if table.index not in used:
            results.append(CheckResult(f"UNKNOWN:T{table.index}", "COVERAGE", "REVIEW", "", table.index,
                                       reason="未知表格，未执行加计"))
    for gap in snapshot.unsupported:
        results.append(CheckResult(f"UNSUPPORTED:{gap}", "COVERAGE", "REVIEW", "", 0,
                                   reason=f"未解析区域: {gap}"))
    return results
