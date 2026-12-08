"""P1-1 trial balance, approved adjustments, and traceable statement facts."""

from dataclasses import dataclass
from decimal import Decimal
from hashlib import sha256
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from uuid import uuid4

from openpyxl import Workbook, load_workbook

from .money import parse_money


ZERO = Decimal("0")
TB_FIELDS = ("account_code", "account_name", "dimension_id", "is_leaf", "opening", "debit_ytd", "credit_ytd", "closing")


@dataclass(frozen=True)
class TBLine:
    account_code: str
    account_name: str
    dimension_id: str
    is_leaf: bool
    opening: Decimal
    debit_ytd: Decimal
    credit_ytd: Decimal
    closing: Decimal
    source_id: str


@dataclass(frozen=True)
class AdjustmentHeader:
    adj_id: str
    kind: str
    status: str
    accepted: bool
    period: str
    reason: str
    source_id: str


@dataclass(frozen=True)
class AdjustmentLine:
    adj_id: str
    line_id: str
    account_code: str
    dimension_id: str
    debit: Decimal
    credit: Decimal
    target_item: str
    source_id: str


@dataclass(frozen=True)
class MappingRule:
    rule_id: str
    prefix: str
    dimension_id: str
    item_code: str
    measure: str
    factor: Decimal
    priority: int


@dataclass(frozen=True)
class AuditedBalance:
    account_code: str
    dimension_id: str
    opening: Decimal
    closing_raw: Decimal
    aje_delta: Decimal
    closing_audited: Decimal
    adjusted_movement: Decimal
    source_ids: tuple[str, ...]


@dataclass(frozen=True)
class StatementFact:
    item_code: str
    amount: Decimal
    source_ids: tuple[str, ...]


def _sheet_rows(book, sheet: str, fields: tuple[str, ...]):
    if sheet not in book:
        raise ValueError(f"缺少工作表 {sheet}")
    values = book[sheet].iter_rows(values_only=True)
    header = [str(value).strip() if value is not None else "" for value in next(values, ())]
    if len(set(name for name in header if name)) != len([name for name in header if name]) or any(name not in header for name in fields):
        raise ValueError(f"{sheet}!1: 表头缺失或重复")
    for row_no, row in enumerate(values, 2):
        if not any(value is not None for value in row):
            continue
        yield row_no, {name: row[header.index(name)] if header.index(name) < len(row) else None for name in fields}


def _text(value, location: str, required: bool = True) -> str:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        raise ValueError(f"{location}: 编码须为文本，防止前导零丢失")
    result = str(value).strip() if value is not None else ""
    if required and not result:
        raise ValueError(f"{location}: 必填值缺失")
    return result


def _flag(value, location: str) -> bool:
    value = str(value).strip().lower() if value is not None else ""
    if value in {"1", "true", "yes", "是"}:
        return True
    if value in {"0", "false", "no", "否"}:
        return False
    raise ValueError(f"{location}: 布尔值无效")


def _amount(value, location: str) -> Decimal:
    result = parse_money(value)
    if result is None:
        raise ValueError(f"{location}: 金额缺失，不能视为零")
    return result


def load_studio_config(path: Path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        project = {}
        for no, row in _sheet_rows(book, "Project", ("key", "value")):
            key = _text(row["key"], f"Project!{no}")
            if key in project:
                raise ValueError(f"Project!{no}: 重复 key")
            project[key] = str(row["value"] or "").strip()
        for key in ("project_id", "entity_id", "scope", "period_id"):
            if not project.get(key):
                raise ValueError(f"Project: 缺少 {key}")
        if not re.fullmatch(r"[A-Za-z0-9_-]+", project["project_id"]):
            raise ValueError("Project: project_id 仅支持字母、数字、下划线和连字符")
        if project["scope"] not in {"单体", "合并"}:
            raise ValueError("Project: scope 仅支持单体或合并")
        if project.get("currency", "CNY") != "CNY":
            raise ValueError("Project: P1-1 仅支持人民币元")
        columns = {}
        for no, row in _sheet_rows(book, "TBColumns", ("canonical_name", "source_header", "required")):
            canonical = _text(row["canonical_name"], f"TBColumns!{no}")
            source = _text(row["source_header"], f"TBColumns!{no}")
            if canonical not in TB_FIELDS or canonical in columns or source in columns.values():
                raise ValueError(f"TBColumns!{no}: 未知或重复列映射")
            if canonical != "dimension_id" and not _flag(row["required"], f"TBColumns!{no}"):
                raise ValueError(f"TBColumns!{no}: 必需字段不能标为可选")
            columns[canonical] = source
        if set(columns) != set(TB_FIELDS):
            raise ValueError("TBColumns: 必须配置全部标准字段")
        mappings = []
        seen = set()
        for no, row in _sheet_rows(book, "AccountMap", ("rule_id", "prefix", "dimension_filter", "item_code", "measure", "factor", "priority")):
            rule_id = _text(row["rule_id"], f"AccountMap!{no}")
            prefix = _text(row["prefix"], f"AccountMap!{no}")
            item = _text(row["item_code"], f"AccountMap!{no}")
            measure = _text(row["measure"], f"AccountMap!{no}")
            raw_filter = _text(row["dimension_filter"], f"AccountMap!{no}", False)
            if raw_filter and not raw_filter.startswith("dimension_id="):
                raise ValueError(f"AccountMap!{no}: 仅支持 dimension_id=值")
            dimension = raw_filter.partition("=")[2]
            if raw_filter and not dimension:
                raise ValueError(f"AccountMap!{no}: 维度值缺失")
            if measure not in {"opening", "closing_audited", "adjusted_ytd", "exclude"}:
                raise ValueError(f"AccountMap!{no}: measure 无效")
            if measure == "adjusted_ytd" and project.get("ytd_excludes_closing_entries") != "yes":
                raise ValueError(f"AccountMap!{no}: adjusted_ytd 需确认已排除损益结转")
            if (item == "EXCLUDE") != (measure == "exclude"):
                raise ValueError(f"AccountMap!{no}: 排除规则须使用 exclude measure")
            if rule_id in seen:
                raise ValueError(f"AccountMap!{no}: 重复 rule_id")
            seen.add(rule_id)
            try:
                priority = int(row["priority"])
            except (TypeError, ValueError) as error:
                raise ValueError(f"AccountMap!{no}: priority 无效") from error
            mappings.append(MappingRule(rule_id, prefix, dimension, item, measure,
                                        _amount(row["factor"], f"AccountMap!{no}"), priority))
        if not mappings:
            raise ValueError("AccountMap: 无映射规则")
        return project, columns, tuple(mappings)
    finally:
        book.close()


def load_tb(path: Path, columns: dict[str, str]) -> tuple[TBLine, ...]:
    book = load_workbook(path, read_only=True, data_only=True)
    digest = sha256(path.read_bytes()).hexdigest()
    try:
        if len(book.sheetnames) != 1:
            raise ValueError("TB: 请提供单工作表工作簿")
        sheet = book.active
        lines = []
        seen = set()
        for no, row in _sheet_rows(book, sheet.title, tuple(columns.values())):
            values = {key: row[source] for key, source in columns.items()}
            code = _text(values["account_code"], f"{sheet.title}!{no}")
            dimension = _text(values["dimension_id"], f"{sheet.title}!{no}", False)
            key = (code, dimension)
            if key in seen:
                raise ValueError(f"{sheet.title}!{no}: 重复科目及维度 {key}")
            seen.add(key)
            opening = _amount(values["opening"], f"{sheet.title}!{no} 期初")
            debit = _amount(values["debit_ytd"], f"{sheet.title}!{no} 借方发生")
            credit = _amount(values["credit_ytd"], f"{sheet.title}!{no} 贷方发生")
            closing = _amount(values["closing"], f"{sheet.title}!{no} 期末")
            if opening + debit - credit != closing:
                raise ValueError(f"{sheet.title}!{no}: 期初+借方-贷方不等于期末")
            lines.append(TBLine(code, _text(values["account_name"], f"{sheet.title}!{no}"), dimension,
                                _flag(values["is_leaf"], f"{sheet.title}!{no}"), opening, debit, credit, closing,
                                f"{digest}:{sheet.title}!{no}"))
        if not lines:
            raise ValueError("TB: 无数据")
        return tuple(lines)
    finally:
        book.close()


def load_adjustments(path: Path) -> tuple[tuple[AdjustmentHeader, ...], tuple[AdjustmentLine, ...]]:
    book = load_workbook(path, read_only=True, data_only=True)
    digest = sha256(path.read_bytes()).hexdigest()
    try:
        headers = []
        seen = set()
        for no, row in _sheet_rows(book, "Adjustments", ("adj_id", "type", "status", "accepted", "period", "reason")):
            adj_id = _text(row["adj_id"], f"Adjustments!{no}")
            if adj_id in seen:
                raise ValueError(f"Adjustments!{no}: 重复调整编号")
            seen.add(adj_id)
            kind = _text(row["type"], f"Adjustments!{no}")
            if kind not in {"AJE", "RJE"}:
                raise ValueError(f"Adjustments!{no}: type 仅支持 AJE/RJE")
            status = _text(row["status"], f"Adjustments!{no}")
            accepted = _flag(row["accepted"], f"Adjustments!{no}")
            if status not in {"DRAFT", "APPROVED", "REJECTED"} or (accepted and status != "APPROVED"):
                raise ValueError(f"Adjustments!{no}: 状态与纳入标记不一致")
            headers.append(AdjustmentHeader(adj_id, kind, status, accepted,
                                            _text(row["period"], f"Adjustments!{no}"),
                                            _text(row["reason"], f"Adjustments!{no}", False),
                                            f"{digest}:Adjustments!{no}"))
        lines = []
        seen = set()
        for no, row in _sheet_rows(book, "AdjustmentLines", ("adj_id", "line_id", "account_code", "dimension_id", "debit", "credit", "target_item")):
            adj_id = _text(row["adj_id"], f"AdjustmentLines!{no}")
            line_id = _text(row["line_id"], f"AdjustmentLines!{no}")
            if (adj_id, line_id) in seen or adj_id not in {h.adj_id for h in headers}:
                raise ValueError(f"AdjustmentLines!{no}: 重复行或未知调整编号")
            seen.add((adj_id, line_id))
            debit = _amount(row["debit"], f"AdjustmentLines!{no} 借方")
            credit = _amount(row["credit"], f"AdjustmentLines!{no} 贷方")
            if debit < 0 or credit < 0 or (debit == 0 and credit == 0) or (debit and credit):
                raise ValueError(f"AdjustmentLines!{no}: 每行须单边正金额")
            lines.append(AdjustmentLine(adj_id, line_id, _text(row["account_code"], f"AdjustmentLines!{no}", False),
                                        _text(row["dimension_id"], f"AdjustmentLines!{no}", False), debit, credit,
                                        _text(row["target_item"], f"AdjustmentLines!{no}", False),
                                        f"{digest}:AdjustmentLines!{no}"))
        return tuple(headers), tuple(lines)
    finally:
        book.close()


def apply_adjustments(tb: tuple[TBLine, ...], headers: tuple[AdjustmentHeader, ...],
                      lines: tuple[AdjustmentLine, ...], period: str):
    """Always start from raw TB; return balances, RJE item deltas and exclusion trace."""
    accounts = {(line.account_code, line.dimension_id): line for line in tb if line.is_leaf}
    active = []
    trace = []
    by_id = {header.adj_id: [line for line in lines if line.adj_id == header.adj_id] for header in headers}
    for header in headers:
        selected = by_id[header.adj_id]
        included = header.status == "APPROVED" and header.accepted
        reason = "已纳入" if included else "未批准或未纳入"
        if included:
            if header.period != period:
                raise ValueError(f"{header.adj_id}: 已批准调整期间与项目期间不符")
            if not selected:
                raise ValueError(f"{header.adj_id}: 已批准调整没有分录")
            debit = sum((line.debit for line in selected), ZERO)
            credit = sum((line.credit for line in selected), ZERO)
            if debit != credit:
                raise ValueError(f"{header.adj_id}: 借贷不平衡")
            for line in selected:
                if header.kind == "AJE" and (line.account_code, line.dimension_id) not in accounts:
                    raise ValueError(f"{line.source_id}: AJE 科目及维度未在末级 TB 中找到")
                if header.kind == "AJE" and line.target_item:
                    raise ValueError(f"{line.source_id}: AJE 不应填写报表项目")
                if header.kind == "RJE" and not line.target_item:
                    raise ValueError(f"{line.source_id}: RJE 缺少报表项目")
            active.append((header, selected))
        trace.append((header.adj_id, header.kind, header.status, header.accepted, header.period, reason,
                      header.reason, header.source_id))
    deltas = {key: ZERO for key in accounts}
    sources = {key: [] for key in accounts}
    rje = {}
    rje_sources = {}
    for header, selected in active:
        for line in selected:
            delta = line.debit - line.credit
            if header.kind == "AJE":
                key = (line.account_code, line.dimension_id)
                deltas[key] += delta
                sources[key].append(line.source_id)
            else:
                rje[line.target_item] = rje.get(line.target_item, ZERO) + delta
                rje_sources.setdefault(line.target_item, []).append(line.source_id)
    balances = []
    for key, line in accounts.items():
        delta = deltas[key]
        balances.append(AuditedBalance(line.account_code, line.dimension_id, line.opening, line.closing,
                                       delta, line.closing + delta, line.debit_ytd - line.credit_ytd + delta,
                                       (line.source_id, *sources[key])))
    return tuple(balances), rje, rje_sources, tuple(trace)


def build_facts(balances: tuple[AuditedBalance, ...], mappings: tuple[MappingRule, ...],
                rje: dict[str, Decimal], rje_sources: dict[str, list[str]]) -> tuple[StatementFact, ...]:
    """Map every leaf once by longest prefix, then explicit priority."""
    values = {}
    provenance = {}
    mapped_items = {rule.item_code for rule in mappings if rule.item_code != "EXCLUDE"}
    for balance in balances:
        matches = [rule for rule in mappings if balance.account_code.startswith(rule.prefix)
                   and (not rule.dimension_id or rule.dimension_id == balance.dimension_id)]
        if not matches:
            raise ValueError(f"未映射末级科目: {balance.account_code}/{balance.dimension_id}")
        best = max((len(rule.prefix), rule.priority) for rule in matches)
        selected = [rule for rule in matches if (len(rule.prefix), rule.priority) == best]
        if len(selected) != 1:
            raise ValueError(f"映射优先级冲突: {balance.account_code}/{balance.dimension_id}")
        rule = selected[0]
        if rule.measure == "exclude":
            continue
        amount = getattr(balance, rule.measure if rule.measure != "adjusted_ytd" else "adjusted_movement") * rule.factor
        values[rule.item_code] = values.get(rule.item_code, ZERO) + amount
        provenance.setdefault(rule.item_code, []).extend((*balance.source_ids, f"AccountMap:{rule.rule_id}"))
    for item, delta in rje.items():
        if item not in mapped_items:
            raise ValueError(f"RJE 报表项目未配置映射: {item}")
        if item not in values:
            raise ValueError(f"RJE 报表项目缺少基础科目金额: {item}")
        values[item] += delta
        provenance[item].extend(rje_sources[item])
    return tuple(StatementFact(item, values[item], tuple(dict.fromkeys(provenance[item]))) for item in sorted(values))


def run_studio(tb_path: Path, adjustments_path: Path, config_path: Path, out: Path,
               *, p12: bool = False, auxiliary_path: Path | None = None,
               statement_template: Path | None = None) -> Path:
    """Calculate once, then publish one independent run workbook."""
    project, columns, mappings = load_studio_config(config_path)
    tb = load_tb(tb_path, columns)
    headers, lines = load_adjustments(adjustments_path)
    balances, rje, rje_sources, trace = apply_adjustments(tb, headers, lines, project["period_id"])
    facts = build_facts(balances, mappings, rje, rje_sources)
    if statement_template and not p12:
        raise ValueError("四表模板须与 P1-2 一起使用")
    run_id = uuid4().hex
    destination = Path(out).resolve() / project["project_id"] / run_id
    destination.mkdir(parents=True, exist_ok=False)
    book = Workbook()
    audited = book.active
    audited.title = "AuditedBalances"
    audited.append(("run_id", "project_id", "entity_id", "scope", "period_id", "account_code", "dimension_id", "opening",
                    "closing_raw", "aje_delta", "closing_audited", "adjusted_movement", "source_ids"))
    for row in balances:
        audited.append((run_id, project["project_id"], project["entity_id"], project["scope"], project["period_id"],
                        row.account_code, row.dimension_id, *(str(x) for x in (row.opening, row.closing_raw,
                        row.aje_delta, row.closing_audited, row.adjusted_movement)), ";".join(row.source_ids)))
    mapped = book.create_sheet("StatementFacts")
    mapped.append(("run_id", "project_id", "entity_id", "scope", "period_id", "item_code", "amount_cny", "source_ids"))
    for fact in facts:
        mapped.append((run_id, project["project_id"], project["entity_id"], project["scope"], project["period_id"],
                       fact.item_code, str(fact.amount), ";".join(fact.source_ids)))
    adjustment_trace = book.create_sheet("AdjustmentTrace")
    adjustment_trace.append(("run_id", "project_id", "entity_id", "scope", "period_id", "adj_id", "type", "status", "accepted", "period", "decision", "reason", "source_id"))
    for row in trace:
        adjustment_trace.append((run_id, project["project_id"], project["entity_id"], project["scope"], project["period_id"], *row))
    if p12:
        from .p12 import compile_p12
        accepted_aje = {header.adj_id for header in headers
                        if header.kind == "AJE" and header.status == "APPROVED" and header.accepted}
        statement, notes, params, auxiliary_issues, bindings, studio_checks = compile_p12(
            config_path, facts, balances, auxiliary_path, project["period_id"], project["scope"], rje,
            tuple(line for line in lines if line.adj_id in accepted_aje))
        coverage = book.create_sheet("P12Coverage")
        coverage.append(("area", "code", "status", "reason"))
        for sheet_name in ("BS", "IS", "CF", "EQ"):
            sheet = book.create_sheet(sheet_name)
            sheet.append(("item_code", "amount_cny", "status", "source_ids"))
            items = [item for item in statement if item.code.startswith(sheet_name + "_")]
            if not items:
                coverage.append(("statement", sheet_name, "REVIEW", "未提供该表的金额来源"))
            for item in items:
                sheet.append((item.code, str(item.amount) if item.amount is not None else None,
                              item.status, ";".join(item.sources)))
                if item.status not in {"READY", "N_A"}:
                    coverage.append(("statement", item.code, item.status, item.reason))
        note_sheet = book.create_sheet("NoteRows")
        note_sheet.append(("note_code", "row_code", "column_code", "fact_code", "amount_cny", "status", "reason", "source_ids"))
        for key, item in notes:
            note_sheet.append((*key, item.code, str(item.amount) if item.amount is not None else None,
                               item.status, item.reason, ";".join(item.sources)))
            if item.status not in {"READY", "N_A"}:
                coverage.append(("note", ":".join(key), item.status, item.reason))
        binding_sheet = book.create_sheet("StatementBindings")
        binding_sheet.append(("binding_id", "sheet", "fact_code", "locator_type", "locator", "expected_label", "status", "reason"))
        for binding in bindings:
            binding_sheet.append(binding)
            if binding[6] not in {"READY", "N_A"}:
                coverage.append(("binding", binding[0], binding[6], binding[7]))
        if not bindings:
            coverage.append(("binding", "四表", "REVIEW", "未配置 ExcelBindings write 目标"))
        for key, reason in auxiliary_issues.items():
            coverage.append(("auxiliary", "/".join(key), "REVIEW", reason))
        parameter_sheet = book.create_sheet("ReportParameters")
        parameter_sheet.append(("key", "approved_value", "status", "source_id"))
        for row in params:
            parameter_sheet.append(row)
            if row[2] != "READY":
                coverage.append(("parameter", row[0], row[2], "未批准或值缺失"))
        for missing in {"company_name", "period_start", "period_end", "report_number"} - {row[0] for row in params}:
            coverage.append(("parameter", missing, "REVIEW", "未提供已批准参数"))
        check_sheet = book.create_sheet("StudioChecks")
        check_sheet.append(("rule_id", "status", "left", "right", "difference", "reason", "source_ids"))
        for check in studio_checks:
            check_sheet.append(check)
            if check[1] not in {"PASS", "N_A"}:
                coverage.append(("check", check[0], check[1], check[5]))
    run_info = book.create_sheet("RunInfo")
    for key, value in (("run_id", run_id), ("project_id", project["project_id"]),
                       ("entity_id", project["entity_id"]), ("scope", project["scope"]),
                       ("period_id", project["period_id"]), ("tb_sha256", sha256(tb_path.read_bytes()).hexdigest()),
                       ("adjustments_sha256", sha256(adjustments_path.read_bytes()).hexdigest()),
                       ("config_sha256", sha256(config_path.read_bytes()).hexdigest()),
                       ("auxiliary_sha256", sha256(auxiliary_path.read_bytes()).hexdigest() if auxiliary_path else "")):
        run_info.append((key, value))
    target = destination / "studio.xlsx"
    statement_copy = destination / "statements.xlsx"
    temporary = None
    try:
        if statement_template:
            if all(binding[6] == "READY" for binding in bindings):
                from .adapters.statement_writer import write_statement_template
                ready = {item.code: item.amount for item in statement if item.amount is not None}
                _, has_formulas = write_statement_template(statement_template, statement_copy, bindings, ready)
                if has_formulas:
                    coverage.append(("template", "四表模板", "REVIEW", "含公式；需在 Excel 重算并核验计算值"))
            else:
                coverage.append(("template", "四表模板", "REVIEW", "绑定金额不完整，未写入模板"))
        with NamedTemporaryFile(suffix=".xlsx", dir=destination, delete=False) as handle:
            temporary = Path(handle.name)
        book.save(temporary)
        temporary.replace(target)
    except Exception:
        statement_copy.unlink(missing_ok=True)
        raise
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
        book.close()
    return target
