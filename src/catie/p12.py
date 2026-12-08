"""Configured P1-2 statement, note, auxiliary and approved report parameters."""

from dataclasses import dataclass
from decimal import Decimal
from hashlib import sha256
from pathlib import Path

from openpyxl import load_workbook

from .engines.expression import MissingFact, dependencies, evaluate
from .money import parse_money
from .studio import AuditedBalance, AdjustmentLine, StatementFact, ZERO, _sheet_rows, _text, _flag


@dataclass(frozen=True)
class P12Row:
    code: str
    amount: Decimal | None
    status: str
    reason: str
    sources: tuple[str, ...] = ()


def _auxiliary(path: Path | None, balances: tuple[AuditedBalance, ...], period: str, scope: str,
               approved_aje_lines: tuple[AdjustmentLine, ...]):
    if path is None:
        return {}, {}, {}
    book = load_workbook(path, read_only=True, data_only=True)
    digest = sha256(path.read_bytes()).hexdigest()
    totals = {}
    categories = {}
    try:
        for no, row in _sheet_rows(book, "Auxiliary", ("account_code", "dimension_id", "category", "amount")):
            account = _text(row["account_code"], f"Auxiliary!{no}")
            dimension = _text(row["dimension_id"], f"Auxiliary!{no}", False)
            category = _text(row["category"], f"Auxiliary!{no}")
            amount = parse_money(row["amount"])
            if amount is None:
                raise ValueError(f"Auxiliary!{no}: 金额缺失")
            key = (account, dimension)
            source = f"{digest}:Auxiliary!{no}"
            totals[key] = totals.get(key, ZERO) + amount
            value, sources = categories.get(category, (ZERO, []))
            categories[category] = (value + amount, [*sources, source])
        approved = {(line.adj_id, line.line_id): line for line in approved_aje_lines}
        used_adjustments = set()
        for no, row in _configured_rows(book, "AuxiliaryAdjustments", ("adj_id", "line_id", "account_code", "dimension_id", "category", "debit", "credit")):
            adj_id = _text(row["adj_id"], f"AuxiliaryAdjustments!{no}")
            line_id = _text(row["line_id"], f"AuxiliaryAdjustments!{no}")
            key = (adj_id, line_id)
            if key in used_adjustments or key not in approved:
                raise ValueError(f"AuxiliaryAdjustments!{no}: 调整行重复或未获批准")
            used_adjustments.add(key)
            line = approved[key]
            account = _text(row["account_code"], f"AuxiliaryAdjustments!{no}")
            dimension = _text(row["dimension_id"], f"AuxiliaryAdjustments!{no}", False)
            category = _text(row["category"], f"AuxiliaryAdjustments!{no}")
            debit = parse_money(row["debit"])
            credit = parse_money(row["credit"])
            if debit is None or credit is None or debit < 0 or credit < 0:
                raise ValueError(f"AuxiliaryAdjustments!{no}: 借贷金额无效")
            if (account, dimension, debit, credit) != (line.account_code, line.dimension_id, line.debit, line.credit):
                raise ValueError(f"AuxiliaryAdjustments!{no}: 与批准 AJE 分录不一致")
            if (account, dimension) not in totals:
                raise ValueError(f"AuxiliaryAdjustments!{no}: 辅助台账缺少对应科目维度")
            delta = debit - credit
            totals[(account, dimension)] += delta
            value, sources = categories.get(category, (ZERO, []))
            categories[category] = (value + delta, [*sources, f"{digest}:AuxiliaryAdjustments!{no}", line.source_id])
        audited = {(balance.account_code, balance.dimension_id): balance for balance in balances}
        issues = {}
        for key, total in totals.items():
            if key not in audited:
                issues[key] = "辅助台账科目及维度未在末级 TB 中找到"
            elif total != audited[key].closing_audited:
                issues[key] = "辅助台账与审定余额不一致，需补充维度调整"
        external = {}
        for no, row in _configured_rows(book, "SourceFacts", ("fact_code", "period", "scope", "amount", "source_type")):
            code = _text(row["fact_code"], f"SourceFacts!{no}")
            source_type = _text(row["source_type"], f"SourceFacts!{no}")
            if code in external or source_type not in {"CASH_FLOW_LEDGER", "EQUITY_LEDGER", "APPROVED_WORKPAPER"}:
                raise ValueError(f"SourceFacts!{no}: 重复金额或来源类型无效")
            if _text(row["period"], f"SourceFacts!{no}") != period or _text(row["scope"], f"SourceFacts!{no}") != scope:
                raise ValueError(f"SourceFacts!{no}: 期间或范围不一致")
            if code.startswith("CF_") and source_type != "CASH_FLOW_LEDGER":
                raise ValueError(f"SourceFacts!{no}: 现金流项目须来自现金流台账")
            if code.startswith("EQ_") and source_type != "EQUITY_LEDGER":
                raise ValueError(f"SourceFacts!{no}: 权益变动项目须来自权益台账")
            amount = parse_money(row["amount"])
            if amount is None:
                raise ValueError(f"SourceFacts!{no}: 金额缺失")
            external[code] = (amount, f"{digest}:SourceFacts!{no}")
        return categories, issues, external
    finally:
        book.close()


def _configured_rows(book, sheet: str, fields: tuple[str, ...]):
    if sheet not in book:
        return ()
    return tuple(_sheet_rows(book, sheet, fields))


def compile_p12(config_path: Path, base: tuple[StatementFact, ...],
                balances: tuple[AuditedBalance, ...], auxiliary_path: Path | None,
                period: str, scope: str, rje_items: dict[str, Decimal],
                approved_aje_lines: tuple[AdjustmentLine, ...] = ()):
    """Return statement/note/parameter rows and explicit coverage issues."""
    book = load_workbook(config_path, read_only=True, data_only=True)
    try:
        if any(fact.item_code.startswith(("CF_", "EQ_")) for fact in base):
            raise ValueError("P1-2: CF/EQ 项目不能仅由 TB 科目映射生成")
        categories, auxiliary_issues, external = _auxiliary(auxiliary_path, balances, period, scope, approved_aje_lines)
        values = {fact.item_code: fact.amount for fact in base}
        sources = {fact.item_code: fact.source_ids for fact in base}
        statement = [P12Row(fact.item_code, fact.amount, "READY", "", fact.source_ids) for fact in base]
        for code, (amount, source) in external.items():
            if code in values:
                raise ValueError(f"SourceFacts: 金额代码重复 {code}")
            values[code] = amount
            sources[code] = (source,)
            statement.append(P12Row(code, amount, "READY", "", (source,)))
        rules = {}
        for no, row in _configured_rows(book, "StatementRules", ("item_code", "period", "expression", "required")):
            code = _text(row["item_code"], f"StatementRules!{no}")
            if code in rules or code in values:
                raise ValueError(f"StatementRules!{no}: 重复报表项目")
            rule_period = _text(row["period"], f"StatementRules!{no}")
            if rule_period != period:
                raise ValueError(f"StatementRules!{no}: 仅支持当前项目期间，比较期须独立来源")
            expression = _text(row["expression"], f"StatementRules!{no}")
            required = _flag(row["required"], f"StatementRules!{no}")
            rules[code] = (expression, required, no)
        pending = dict(rules)
        while pending:
            progressed = False
            for code, (expression, required, no) in list(pending.items()):
                deps = dependencies(expression)
                if deps & pending.keys():
                    continue
                missing = deps - values.keys()
                if missing:
                    statement.append(P12Row(code, None, "SKIP" if required else "N_A",
                                            f"缺少来源: {', '.join(sorted(missing))}"))
                else:
                    try:
                        amount = evaluate(expression, values)
                    except (MissingFact, ValueError, ZeroDivisionError) as error:
                        statement.append(P12Row(code, None, "ERROR", str(error)))
                    else:
                        values[code] = amount
                        combined = tuple(dict.fromkeys(source for dep in sorted(deps) for source in sources[dep]))
                        sources[code] = (*combined, f"StatementRules!{no}")
                        statement.append(P12Row(code, amount, "READY", "", sources[code]))
                del pending[code]
                progressed = True
            if not progressed:
                raise ValueError(f"StatementRules: 循环依赖 {', '.join(sorted(pending))}")
        notes = []
        seen_notes = set()
        for no, row in _configured_rows(book, "NoteRules", ("note_code", "row_code", "column_code", "fact_code", "source_type", "selector", "expression", "required")):
            key = tuple(_text(row[name], f"NoteRules!{no}") for name in ("note_code", "row_code", "column_code"))
            if key in seen_notes:
                raise ValueError(f"NoteRules!{no}: 重复附注单元")
            seen_notes.add(key)
            required = _flag(row["required"], f"NoteRules!{no}")
            source_type = _text(row["source_type"], f"NoteRules!{no}")
            selector = _text(row["selector"], f"NoteRules!{no}", False)
            expression = _text(row["expression"], f"NoteRules!{no}", False)
            fact_code = _text(row["fact_code"], f"NoteRules!{no}", False)
            amount = None
            trace = ()
            reason = ""
            error_status = ""
            if source_type == "FACT":
                amount, trace = values.get(fact_code), sources.get(fact_code, ())
            elif source_type == "TB":
                terms = {}
                for part in selector.split(";"):
                    name, separator, value = part.strip().partition("=")
                    if not separator or name in terms or name not in {"prefix", "measure", "dimension_id"}:
                        raise ValueError(f"NoteRules!{no}: TB selector 无效")
                    terms[name] = value.strip()
                if not terms.get("prefix") or terms.get("measure") not in {"opening", "closing_audited", "adjusted_movement"}:
                    raise ValueError(f"NoteRules!{no}: TB selector 需要 prefix 与有效 measure")
                selected = [item for item in balances if item.account_code.startswith(terms["prefix"])
                            and ("dimension_id" not in terms or item.dimension_id == terms["dimension_id"])]
                if selected:
                    amount = sum((getattr(item, terms["measure"]) for item in selected), ZERO)
                    trace = tuple(dict.fromkeys(source for item in selected for source in item.source_ids))
            elif source_type == "AUX":
                if not selector.startswith("category=") or not selector.partition("=")[2]:
                    raise ValueError(f"NoteRules!{no}: AUX selector 须为 category=值")
                category = selector.partition("=")[2]
                amount, trace = categories.get(category, (None, ()))
                if auxiliary_issues:
                    amount = None
                    reason = "辅助台账与审定余额未核平"
                elif any(delta != ZERO for delta in rje_items.values()):
                    amount = None
                    reason = "存在报表层 RJE，辅助台账与重分类项目尚未衔接"
            elif source_type == "EXPR":
                try:
                    deps = dependencies(expression)
                    amount = evaluate(expression, values)
                    trace = tuple(dict.fromkeys(source for dep in sorted(deps) for source in sources[dep]))
                except MissingFact as error:
                    reason = str(error)
                except (ValueError, ZeroDivisionError) as error:
                    reason = str(error)
                    error_status = "ERROR"
            elif source_type == "EXCEL":
                reason = "EXCEL 附注来源尚未接入；需提供批准后的来源金额"
            else:
                reason = f"未支持附注来源: {source_type}"
            if amount is None and not reason:
                reason = "金额来源缺失"
            status = "READY" if amount is not None else error_status or ("SKIP" if required else "N_A")
            notes.append((key, P12Row(fact_code or ":".join(key), amount,
                                       status,
                                       reason, (*trace, f"NoteRules!{no}"))))
            if amount is not None and fact_code and fact_code not in values:
                values[fact_code] = amount
                sources[fact_code] = trace
        checks = []
        seen_checks = set()
        for no, row in _configured_rows(book, "StudioChecks", ("rule_id", "left_expr", "right_expr", "tolerance", "required")):
            rule_id = _text(row["rule_id"], f"StudioChecks!{no}")
            if rule_id in seen_checks:
                raise ValueError(f"StudioChecks!{no}: 重复规则编号")
            seen_checks.add(rule_id)
            left_expr = _text(row["left_expr"], f"StudioChecks!{no}")
            right_expr = _text(row["right_expr"], f"StudioChecks!{no}")
            tolerance = parse_money(row["tolerance"])
            if tolerance is None or tolerance < 0:
                raise ValueError(f"StudioChecks!{no}: 容差无效")
            required = _flag(row["required"], f"StudioChecks!{no}")
            try:
                deps = dependencies(left_expr) | dependencies(right_expr)
                left = evaluate(left_expr, values)
                right = evaluate(right_expr, values)
            except MissingFact as error:
                checks.append((rule_id, "SKIP" if required else "N_A", None, None, None,
                               str(error), ""))
                continue
            except (ValueError, ZeroDivisionError) as error:
                checks.append((rule_id, "ERROR", None, None, None, str(error), ""))
                continue
            difference = left - right
            trace = ";".join(dict.fromkeys(source for dep in sorted(deps) for source in sources[dep]))
            checks.append((rule_id, "PASS" if abs(difference) <= tolerance else "FAIL",
                           str(left), str(right), str(difference), "", trace))
        params = []
        allowed = {"company_name", "period_start", "period_end", "report_number"}
        seen = set()
        for no, row in _configured_rows(book, "ReportParameters", ("key", "value", "approved")):
            key = _text(row["key"], f"ReportParameters!{no}")
            if key not in allowed or key in seen:
                raise ValueError(f"ReportParameters!{no}: 未授权或重复参数")
            seen.add(key)
            approved = _flag(row["approved"], f"ReportParameters!{no}")
            value = _text(row["value"], f"ReportParameters!{no}", False)
            params.append((key, value if approved else "", "READY" if approved and value else "REVIEW",
                           f"ReportParameters!{no}"))
        bindings = []
        seen_targets = set()
        statement_by_code = {item.code: item for item in statement}
        for no, row in _configured_rows(book, "ExcelBindings", ("binding_id", "direction", "fact_code", "sheet", "locator_type", "locator", "expected_label", "required")):
            if str(row["direction"] or "").strip().lower() != "write":
                continue
            binding_id = _text(row["binding_id"], f"ExcelBindings!{no}")
            code = _text(row["fact_code"], f"ExcelBindings!{no}")
            sheet = _text(row["sheet"], f"ExcelBindings!{no}")
            locator_type = _text(row["locator_type"], f"ExcelBindings!{no}")
            locator = _text(row["locator"], f"ExcelBindings!{no}")
            required = _flag(row["required"], f"ExcelBindings!{no}")
            if sheet not in {"BS", "IS", "CF", "EQ"} or locator_type not in {"cell", "excel_name"}:
                raise ValueError(f"ExcelBindings!{no}: 四表名称或定位方式无效")
            target = (sheet, locator_type, locator)
            if target in seen_targets:
                raise ValueError(f"ExcelBindings!{no}: 目标重复")
            seen_targets.add(target)
            fact = statement_by_code.get(code)
            status = "READY" if fact and fact.status == "READY" else "SKIP" if required else "N_A"
            bindings.append((binding_id, sheet, code, locator_type, locator,
                             _text(row["expected_label"], f"ExcelBindings!{no}", False), status,
                             "" if status == "READY" else "报表金额缺失"))
        return tuple(statement), tuple(notes), tuple(params), auxiliary_issues, tuple(bindings), tuple(checks)
    finally:
        book.close()
