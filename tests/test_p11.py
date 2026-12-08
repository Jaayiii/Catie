"""P1-1 acceptance cases using synthetic accounting records."""

from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

from catie.studio import apply_adjustments, build_facts, load_adjustments, load_studio_config, load_tb, run_studio


def _files(tmp_path):
    config = Workbook()
    project = config.active
    project.title = "Project"
    project.append(("key", "value"))
    for row in (("project_id", "demo"), ("entity_id", "E1"), ("scope", "单体"),
                ("period_id", "2026"), ("currency", "CNY")):
        project.append(row)
    columns = config.create_sheet("TBColumns")
    columns.append(("canonical_name", "source_header", "required"))
    for field in ("account_code", "account_name", "dimension_id", "is_leaf", "opening", "debit_ytd", "credit_ytd", "closing"):
        columns.append((field, field, "no" if field == "dimension_id" else "yes"))
    mapping = config.create_sheet("AccountMap")
    mapping.append(("rule_id", "prefix", "dimension_filter", "item_code", "measure", "factor", "priority"))
    mapping.append(("M1", "001", "", "BS_CASH", "closing_audited", "1", 1))
    mapping.append(("M2", "2202", "", "BS_AP", "closing_audited", "-1", 1))
    config_path = tmp_path / "config.xlsx"
    config.save(config_path)

    tb = Workbook()
    sheet = tb.active
    sheet.title = "TB"
    sheet.append(("account_code", "account_name", "dimension_id", "is_leaf", "opening", "debit_ytd", "credit_ytd", "closing"))
    sheet.append(("001001", "现金", "", "yes", 100, 50, 10, 140))
    sheet.append(("2202", "应付", "", "yes", -40, 0, 20, -60))
    tb_path = tmp_path / "tb.xlsx"
    tb.save(tb_path)

    adjustments = Workbook()
    header = adjustments.active
    header.title = "Adjustments"
    header.append(("adj_id", "type", "status", "accepted", "period", "reason"))
    header.append(("A1", "AJE", "APPROVED", "yes", "2026", "补记"))
    header.append(("R1", "RJE", "APPROVED", "yes", "2026", "分类"))
    header.append(("A2", "AJE", "DRAFT", "no", "2026", "未批准"))
    lines = adjustments.create_sheet("AdjustmentLines")
    lines.append(("adj_id", "line_id", "account_code", "dimension_id", "debit", "credit", "target_item"))
    lines.append(("A1", "1", "001001", "", 10, 0, ""))
    lines.append(("A1", "2", "2202", "", 0, 10, ""))
    lines.append(("R1", "1", "", "", 5, 0, "BS_CASH"))
    lines.append(("R1", "2", "", "", 0, 5, "BS_AP"))
    lines.append(("A2", "1", "001001", "", 1000, 0, ""))
    lines.append(("A2", "2", "2202", "", 0, 1000, ""))
    adjustment_path = tmp_path / "adjustments.xlsx"
    adjustments.save(adjustment_path)
    return config_path, tb_path, adjustment_path


def test_studio_audited_values_idempotence_and_trace(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    project, columns, mapping = load_studio_config(config_path)
    tb = load_tb(tb_path, columns)
    assert tb[0].account_code == "001001"
    headers, lines = load_adjustments(adjustment_path)
    first = apply_adjustments(tb, headers, lines, project["period_id"])
    second = apply_adjustments(tb, headers, lines, project["period_id"])
    assert first == second
    balances, rje, sources, trace = first
    assert [item.closing_audited for item in balances] == [Decimal("150"), Decimal("-70")]
    facts = {fact.item_code: fact for fact in build_facts(balances, mapping, rje, sources)}
    assert facts["BS_CASH"].amount == Decimal("155")
    assert facts["BS_AP"].amount == Decimal("65")
    assert any("AdjustmentLines" in source for source in facts["BS_CASH"].source_ids)
    assert trace[-1][5] == "未批准或未纳入"
    output = run_studio(tb_path, adjustment_path, config_path, tmp_path / "out")
    book = load_workbook(output, read_only=True, data_only=True)
    try:
        assert {row[5]: row[6] for row in list(book["StatementFacts"].values)[1:]} == {"BS_AP": "65", "BS_CASH": "155"}
        assert len(list(book["AdjustmentTrace"].values)) == 4
    finally:
        book.close()


def test_unbalanced_approved_adjustment_blocks(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    config = load_studio_config(config_path)
    tb = load_tb(tb_path, config[1])
    headers, lines = load_adjustments(adjustment_path)
    broken = tuple(line for line in lines if not (line.adj_id == "A1" and line.line_id == "2"))
    with pytest.raises(ValueError, match="借贷不平衡"):
        apply_adjustments(tb, headers, broken, "2026")


def test_unmapped_leaf_blocks(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    project, columns, mapping = load_studio_config(config_path)
    tb = load_tb(tb_path, columns)
    headers, lines = load_adjustments(adjustment_path)
    balances, rje, sources, _ = apply_adjustments(tb, headers, lines, project["period_id"])
    with pytest.raises(ValueError, match="未映射末级科目"):
        build_facts(balances, mapping[:1], rje, sources)


def test_duplicate_leaf_account_blocks(tmp_path):
    config_path, tb_path, _ = _files(tmp_path)
    book = load_workbook(tb_path)
    book.active.append(("001001", "现金", "", "yes", 0, 0, 0, 0))
    book.save(tb_path)
    columns = load_studio_config(config_path)[1]
    with pytest.raises(ValueError, match="重复科目"):
        load_tb(tb_path, columns)


def test_accepted_draft_blocks(tmp_path):
    _, _, adjustment_path = _files(tmp_path)
    book = load_workbook(adjustment_path)
    book["Adjustments"]["D4"] = "yes"
    book.save(adjustment_path)
    with pytest.raises(ValueError, match="状态与纳入标记"):
        load_adjustments(adjustment_path)


def test_equal_mapping_priority_blocks(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    book = load_workbook(config_path)
    book["AccountMap"].append(("M3", "001", "", "BS_OTHER", "closing_audited", "1", 1))
    book.save(config_path)
    project, columns, mappings = load_studio_config(config_path)
    tb = load_tb(tb_path, columns)
    headers, lines = load_adjustments(adjustment_path)
    balances, rje, sources, _ = apply_adjustments(tb, headers, lines, project["period_id"])
    with pytest.raises(ValueError, match="优先级冲突"):
        build_facts(balances, mappings, rje, sources)


def _p12_config(config_path):
    book = load_workbook(config_path)
    statements = book.create_sheet("StatementRules")
    statements.append(("item_code", "period", "expression", "required"))
    statements.append(("BS_SUM", "2026", "BS_CASH+BS_AP", "yes"))
    notes = book.create_sheet("NoteRules")
    notes.append(("note_code", "row_code", "column_code", "fact_code", "source_type", "selector", "expression", "required"))
    notes.append(("CASH", "RESTRICTED", "END", "CASH_RESTRICTED", "AUX", "category=restricted", "", "yes"))
    notes.append(("CASH", "TOTAL", "END", "BS_CASH", "FACT", "", "", "yes"))
    bindings = book.create_sheet("ExcelBindings")
    bindings.append(("binding_id", "direction", "fact_code", "sheet", "locator_type", "locator", "expected_label", "required"))
    for sheet, fact in (("BS", "BS_CASH"), ("IS", "IS_REVENUE"), ("CF", "CF_NET"), ("EQ", "EQ_CHANGE")):
        bindings.append((sheet, "write", fact, sheet, "cell", "B2", fact, "yes"))
    parameters = book.create_sheet("ReportParameters")
    parameters.append(("key", "value", "approved"))
    parameters.append(("company_name", "示例公司", "yes"))
    parameters.append(("period_start", "2026-01-01", "yes"))
    parameters.append(("period_end", "2026-12-31", "yes"))
    parameters.append(("report_number", "DEMO-1", "yes"))
    checks = book.create_sheet("StudioChecks")
    checks.append(("rule_id", "left_expr", "right_expr", "tolerance", "required"))
    checks.append(("CASH_NOTE", "BS_CASH", "CASH_RESTRICTED+120", "0.01", "yes"))
    book.save(config_path)


def _auxiliary(path, cash_total=150):
    book = Workbook()
    sheet = book.active
    sheet.title = "Auxiliary"
    sheet.append(("account_code", "dimension_id", "category", "amount"))
    sheet.append(("001001", "", "restricted", 30))
    sheet.append(("001001", "", "unrestricted", cash_total - 30))
    sources = book.create_sheet("SourceFacts")
    sources.append(("fact_code", "period", "scope", "amount", "source_type"))
    sources.append(("IS_REVENUE", "2026", "单体", 80, "APPROVED_WORKPAPER"))
    sources.append(("CF_NET", "2026", "单体", 10, "CASH_FLOW_LEDGER"))
    sources.append(("EQ_CHANGE", "2026", "单体", 5, "EQUITY_LEDGER"))
    book.save(path)


def _disable_rje(path):
    book = load_workbook(path)
    book["Adjustments"]["D3"] = "no"
    book.save(path)


def test_p12_notes_four_statements_and_report_parameters(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    _disable_rje(adjustment_path)
    _p12_config(config_path)
    auxiliary_path = tmp_path / "auxiliary.xlsx"
    _auxiliary(auxiliary_path)
    output = run_studio(tb_path, adjustment_path, config_path, tmp_path / "out", p12=True,
                        auxiliary_path=auxiliary_path)
    book = load_workbook(output, read_only=True, data_only=True)
    try:
        assert {name for name in ("BS", "IS", "CF", "EQ", "NoteRows", "StatementBindings", "ReportParameters", "P12Coverage")} <= set(book.sheetnames)
        assert list(book["P12Coverage"].values) == [("area", "code", "status", "reason")]
        assert list(book["NoteRows"].values)[1][4:6] == ("30", "READY")
        assert list(book["CF"].values)[1][1] == "10"
        assert list(book["EQ"].values)[1][1] == "5"
        assert list(book["StudioChecks"].values)[1][1] == "PASS"
    finally:
        book.close()


def test_p12_auxiliary_mismatch_is_review_not_false_note(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    _disable_rje(adjustment_path)
    _p12_config(config_path)
    auxiliary_path = tmp_path / "auxiliary.xlsx"
    _auxiliary(auxiliary_path, cash_total=140)
    output = run_studio(tb_path, adjustment_path, config_path, tmp_path / "out", p12=True,
                        auxiliary_path=auxiliary_path)
    book = load_workbook(output, read_only=True, data_only=True)
    try:
        assert list(book["NoteRows"].values)[1][4:6] == (None, "SKIP")
        assert any(row[0] == "auxiliary" and row[2] == "REVIEW" for row in list(book["P12Coverage"].values)[1:])
    finally:
        book.close()


def test_p12_tb_selector_and_unsupported_source_are_explicit(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    _disable_rje(adjustment_path)
    _p12_config(config_path)
    book = load_workbook(config_path)
    notes = book["NoteRules"]
    notes.append(("CASH", "TB", "END", "CASH_TB", "TB", "prefix=001;measure=closing_audited", "", "yes"))
    notes.append(("CASH", "EXTERNAL", "END", "CASH_EX", "EXCEL", "Data!B2", "", "yes"))
    notes.append(("CASH", "BAD_EXPR", "END", "CASH_BAD", "EXPR", "", "BS_CASH/0", "yes"))
    book.save(config_path)
    auxiliary_path = tmp_path / "auxiliary.xlsx"
    _auxiliary(auxiliary_path)
    output = run_studio(tb_path, adjustment_path, config_path, tmp_path / "out", p12=True,
                        auxiliary_path=auxiliary_path)
    book = load_workbook(output, read_only=True, data_only=True)
    try:
        notes = {row[1]: row for row in list(book["NoteRows"].values)[1:]}
        assert notes["TB"][4:6] == ("150", "READY")
        assert notes["EXTERNAL"][5] == "SKIP"
        assert notes["BAD_EXPR"][5] == "ERROR"
    finally:
        book.close()


def test_p12_rje_requires_auxiliary_linkage(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    _p12_config(config_path)
    auxiliary_path = tmp_path / "auxiliary.xlsx"
    _auxiliary(auxiliary_path)
    output = run_studio(tb_path, adjustment_path, config_path, tmp_path / "out", p12=True,
                        auxiliary_path=auxiliary_path)
    book = load_workbook(output, read_only=True, data_only=True)
    try:
        note = list(book["NoteRows"].values)[1]
        assert note[5] == "SKIP" and "RJE" in note[6]
    finally:
        book.close()


def test_p12_studio_check_reports_difference(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    _disable_rje(adjustment_path)
    _p12_config(config_path)
    auxiliary_path = tmp_path / "auxiliary.xlsx"
    _auxiliary(auxiliary_path)
    book = load_workbook(auxiliary_path)
    book["Auxiliary"]["D2"] = 31
    book["Auxiliary"]["D3"] = 119
    book.save(auxiliary_path)
    output = run_studio(tb_path, adjustment_path, config_path, tmp_path / "out", p12=True,
                        auxiliary_path=auxiliary_path)
    result = load_workbook(output, read_only=True, data_only=True)
    try:
        assert list(result["StudioChecks"].values)[1][1] == "FAIL"
        assert any(row[0] == "check" and row[2] == "FAIL" for row in list(result["P12Coverage"].values)[1:])
    finally:
        result.close()


def test_p12_auxiliary_adjustment_tracks_approved_aje(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    _disable_rje(adjustment_path)
    _p12_config(config_path)
    auxiliary_path = tmp_path / "auxiliary.xlsx"
    _auxiliary(auxiliary_path)
    auxiliary = load_workbook(auxiliary_path)
    auxiliary["Auxiliary"]["D2"] = 20
    adjustments = auxiliary.create_sheet("AuxiliaryAdjustments")
    adjustments.append(("adj_id", "line_id", "account_code", "dimension_id", "category", "debit", "credit"))
    adjustments.append(("A1", "1", "001001", "", "restricted", 10, 0))
    auxiliary.save(auxiliary_path)
    output = run_studio(tb_path, adjustment_path, config_path, tmp_path / "out", p12=True,
                        auxiliary_path=auxiliary_path)
    book = load_workbook(output, read_only=True, data_only=True)
    try:
        assert list(book["NoteRows"].values)[1][4:6] == ("30", "READY")
        assert list(book["StudioChecks"].values)[1][1] == "PASS"
        assert list(book["P12Coverage"].values) == [("area", "code", "status", "reason")]
    finally:
        book.close()
    auxiliary = load_workbook(auxiliary_path)
    auxiliary["AuxiliaryAdjustments"]["A3"] = "A2"
    auxiliary["AuxiliaryAdjustments"]["B3"] = "1"
    auxiliary["AuxiliaryAdjustments"]["C3"] = "001001"
    auxiliary["AuxiliaryAdjustments"]["E3"] = "restricted"
    auxiliary["AuxiliaryAdjustments"]["F3"] = 1000
    auxiliary["AuxiliaryAdjustments"]["G3"] = 0
    auxiliary.save(auxiliary_path)
    with pytest.raises(ValueError, match="未获批准"):
        run_studio(tb_path, adjustment_path, config_path, tmp_path / "out", p12=True,
                   auxiliary_path=auxiliary_path)


def test_p12_writes_statement_template_copy_and_preserves_formula(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    _disable_rje(adjustment_path)
    _p12_config(config_path)
    auxiliary_path = tmp_path / "auxiliary.xlsx"
    _auxiliary(auxiliary_path)
    template_path = tmp_path / "template.xlsx"
    template = Workbook()
    template.active.title = "BS"
    for name, code in (("BS", "BS_CASH"), ("IS", "IS_REVENUE"), ("CF", "CF_NET"), ("EQ", "EQ_CHANGE")):
        sheet = template[name] if name in template else template.create_sheet(name)
        sheet["A2"] = code
        sheet["B2"] = 0
        sheet["B2"].number_format = "#,##0.00"
        sheet["C3"] = "=1+1"
    template.save(template_path)
    output = run_studio(tb_path, adjustment_path, config_path, tmp_path / "out", p12=True,
                        auxiliary_path=auxiliary_path, statement_template=template_path)
    result = load_workbook(output.parent / "statements.xlsx", data_only=False)
    original = load_workbook(template_path, data_only=False)
    try:
        assert result["BS"]["B2"].value == 150
        assert result["CF"]["B2"].value == 10
        assert result["BS"]["B2"].number_format == "#,##0.00"
        assert result["BS"]["C3"].value == "=1+1"
        assert original["BS"]["B2"].value == 0
    finally:
        result.close()
        original.close()


def test_p12_rejects_formula_overwrite(tmp_path):
    config_path, tb_path, adjustment_path = _files(tmp_path)
    _disable_rje(adjustment_path)
    _p12_config(config_path)
    auxiliary_path = tmp_path / "auxiliary.xlsx"
    _auxiliary(auxiliary_path)
    template_path = tmp_path / "template.xlsx"
    template = Workbook()
    template.active.title = "BS"
    for name, code in (("BS", "BS_CASH"), ("IS", "IS_REVENUE"), ("CF", "CF_NET"), ("EQ", "EQ_CHANGE")):
        sheet = template[name] if name in template else template.create_sheet(name)
        sheet["A2"] = code
        sheet["B2"] = "=1+1" if name == "BS" else 0
    template.save(template_path)
    with pytest.raises(ValueError, match="禁止覆盖公式"):
        run_studio(tb_path, adjustment_path, config_path, tmp_path / "out", p12=True,
                   auxiliary_path=auxiliary_path, statement_template=template_path)


def test_p12_cli_returns_review_code_for_missing_four_table_sources(tmp_path):
    from catie.__main__ import main

    config_path, tb_path, adjustment_path = _files(tmp_path)
    _p12_config(config_path)
    code = main(["studio", "--tb", str(tb_path), "--adjustments", str(adjustment_path),
                 "--config", str(config_path), "--out", str(tmp_path / "out"), "--p12"])
    assert code == 1
