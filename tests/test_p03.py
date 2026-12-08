from decimal import Decimal

import pytest
from docx import Document
from openpyxl import load_workbook
from openpyxl import Workbook

from catie.adapters.word_reader import parse_document
from catie.adapters.get_reader import check_get_mapping
from catie.config import load_config
from catie.engines.expression import MissingFact, dependencies, evaluate
from catie.engines.tiein import execute_tiein
from catie.engines.excel_tiein import check_excel_sources
from catie.__main__ import main

from test_checker import CONFIG


def test_expression_is_bounded_and_exact():
    assert evaluate("A+B*2-0.1", {"A": Decimal("1"), "B": Decimal("0.2")}) == Decimal("1.3")
    assert dependencies("A+B") == {"A", "B"}
    with pytest.raises(MissingFact):
        evaluate("A+B", {"A": Decimal("1")})
    for expression in ("__import__('os')", "A[0]", "A.real", "2**9", "A/0"):
        with pytest.raises((ValueError, ZeroDivisionError)):
            evaluate(expression, {"A": Decimal("1")})


def _inputs(tmp_path, note_amount="50"):
    document = Document()
    for heading, amount in (("资产负债表", "100"), ("货币资金附注", note_amount)):
        document.add_heading(heading, 1)
        table = document.add_table(rows=2, cols=2)
        table.cell(0, 0).text, table.cell(0, 1).text = "项目", "期末"
        table.cell(1, 0).text, table.cell(1, 1).text = "货币资金", amount
    document.add_paragraph("某公司2025年度财务报表")
    word = tmp_path / "report.docx"
    document.save(word)
    workbook = load_workbook(CONFIG)
    bindings = workbook["WordBindings"]
    bindings.cell(1, 9, "scope")
    bindings.cell(1, 10, "period")
    bindings.cell(1, 11, "unit")
    bindings.append(["BS", "BS_CASH", "report.docx", "table_cell", "资产负债表;货币资金;期末", "货币资金", "", True, "合并", "2025-12-31", "元"])
    bindings.append(["NOTE", "NOTE_CASH", "report.docx", "table_cell", "货币资金附注;货币资金;期末", "货币资金", "", True, "合并", "2025-12-31", "元"])
    checks = workbook["CheckRules"]
    checks.append(["N001", "TIE_IN", "BS_CASH", "NOTE_CASH", "0.01", "元", "ERROR", True])
    checks.append(["T001", "TEXT", "2025年度", "", "0", "", "WARNING", True])
    config = tmp_path / "config.xlsx"
    workbook.save(config)
    return word, config


def test_tiein_and_text(tmp_path):
    word, config = _inputs(tmp_path)
    results = {r.rule_id: r for r in execute_tiein(parse_document(word), load_config(config))}
    assert results["N001"].status == "FAIL"
    assert results["N001"].difference == Decimal("50")
    assert results["T001"].status == "PASS"
    assert len(results["N001"].coordinates) == 2


def test_missing_note_is_skip(tmp_path):
    word, config = _inputs(tmp_path, note_amount="")
    results = {r.rule_id: r for r in execute_tiein(parse_document(word), load_config(config))}
    assert results["N001"].status == "SKIP"
    assert results["NOTE"].status == "SKIP"


def test_unknown_expression_reference_rejected(tmp_path):
    _, config = _inputs(tmp_path)
    workbook = load_workbook(config)
    workbook["CheckRules"]["D2"] = "UNKNOWN"
    workbook.save(config)
    with pytest.raises(ValueError, match="CheckRules!2"):
        load_config(config)


def test_scope_mismatch_requires_review(tmp_path):
    word, config = _inputs(tmp_path)
    workbook = load_workbook(config)
    workbook["WordBindings"]["I3"] = "单体"
    workbook.save(config)
    results = {r.rule_id: r for r in execute_tiein(parse_document(word), load_config(config))}
    assert results["N001"].status == "REVIEW"


def test_unit_conversion(tmp_path):
    word, config = _inputs(tmp_path, note_amount="0.01")
    workbook = load_workbook(config)
    workbook["WordBindings"]["K3"] = "万元"
    workbook.save(config)
    results = {r.rule_id: r for r in execute_tiein(parse_document(word), load_config(config))}
    assert results["N001"].status == "PASS"


def test_cross_period_rule(tmp_path):
    word, config = _inputs(tmp_path)
    workbook = load_workbook(config)
    workbook["WordBindings"]["J3"] = "2024-12-31"
    workbook["CheckRules"]["B2"] = "CROSS_PERIOD"
    workbook.save(config)
    results = {r.rule_id: r for r in execute_tiein(parse_document(word), load_config(config))}
    assert results["N001"].status == "FAIL"
    assert results["N001"].period == "2024-12-31;2025-12-31"


def test_get_mapping_is_structural_only(tmp_path):
    word, _ = _inputs(tmp_path)
    book = Workbook()
    first = book.active
    first.title = "主表"
    first["A1"] = "项目"
    note = book.create_sheet("附注")
    note["A1"] = "项目"
    mapping = book.create_sheet("_JaaayiiWordMap")
    mapping["A1"] = "Jaaayii Word table map v1"
    mapping.append([])
    mapping.append([])
    mapping.append(["Excel sheet", "Word table index", "Word table label"])
    mapping.append(["主表", 1, "资产负债表"])
    mapping.append(["附注", 2, "货币资金附注"])
    path = tmp_path / "get.xlsx"
    book.save(path)
    results = check_get_mapping(parse_document(word), path)
    assert [result.status for result in results] == ["PASS", "PASS"]
    book["附注"]["A1"] = "错误表头"
    book.save(path)
    results = check_get_mapping(parse_document(word), path)
    assert results[1].status == "REVIEW"


def test_disabled_rule_is_recorded_not_passed(tmp_path):
    word, config = _inputs(tmp_path)
    workbook = load_workbook(config)
    workbook["CheckRules"]["H2"] = False
    workbook.save(config)
    results = {r.rule_id: r for r in execute_tiein(parse_document(word), load_config(config))}
    assert results["N001"].status == "N_A"


def test_wrong_document_binding_is_review(tmp_path):
    word, config = _inputs(tmp_path)
    workbook = load_workbook(config)
    workbook["WordBindings"]["C3"] = "other.docx"
    workbook.save(config)
    results = {r.rule_id: r for r in execute_tiein(parse_document(word), load_config(config))}
    assert results["NOTE"].status == "REVIEW"
    assert results["N001"].status == "SKIP"


def test_checker_independently_compares_report_and_note_excels(tmp_path):
    word, config = _inputs(tmp_path, note_amount="50")
    book = load_workbook(config)
    bindings = book["ExcelBindings"]
    for col, name in ((9, "unit"), (10, "scope"), (11, "period")):
        bindings.cell(1, col, name)
    bindings.append(("EX_BS", "REPORT", "BS_CASH", "Data", "cell", "B2", "货币资金", True,
                     "元", "合并", "2025-12-31"))
    bindings.append(("EX_NOTE", "NOTES", "NOTE_CASH", "Data", "cell", "B2", "货币资金", True,
                     "元", "合并", "2025-12-31"))
    book.save(config)
    sources = {}
    for kind, amount in (("REPORT", 100), ("NOTES", 51)):
        excel = Workbook()
        sheet = excel.active
        sheet.title = "Data"
        sheet["A2"] = "货币资金"
        sheet["B2"] = amount
        path = tmp_path / f"{kind}.xlsx"
        excel.save(path)
        sources[kind] = path
    results = {row.rule_id: row for row in check_excel_sources(parse_document(word), load_config(config), config, sources)}
    assert results["EX_BS"].status == "PASS"
    assert results["EX_NOTE"].status == "FAIL"
    assert results["EX_NOTE"].difference == Decimal("-1")
    excel = load_workbook(sources["REPORT"])
    excel.active["B2"] = "=50+50"
    excel.save(sources["REPORT"])
    results = {row.rule_id: row for row in check_excel_sources(parse_document(word), load_config(config), config, sources)}
    assert results["EX_BS"].status == "REVIEW"
    assert "重算" in results["EX_BS"].reason


def test_cli_exports_p03_rules(tmp_path):
    word, config = _inputs(tmp_path)
    out = tmp_path / "outputs"
    assert main(["check", "--word", str(word), "--config", str(config), "--out", str(out)]) == 1
    workbook = load_workbook(next(out.glob("*/checks.xlsx")), read_only=True)
    identifiers = {row[0] for row in workbook["Results"].iter_rows(min_row=2, values_only=True)}
    assert {"N001", "T001"} <= identifiers
