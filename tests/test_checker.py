from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

from catie.adapters.word_reader import parse_document
from catie.config import load_config
from catie.engines.checker import casting, execute_checks
from catie.money import display_money, parse_money
from catie.__main__ import main


ROOT = Path(__file__).resolve().parents[1]
WORD = ROOT / "fixtures" / "synthetic_report.docx"
CONFIG = ROOT / "fixtures" / "synthetic_config.xlsx"


def test_money():
    assert parse_money("(1,234.50)") == Decimal("-1234.50")
    assert parse_money("－2") == Decimal("-2")
    assert parse_money("—") is None
    assert parse_money(0) == Decimal("0")
    assert display_money(Decimal("1234.5")) == "1,234.50"
    with pytest.raises(ValueError):
        parse_money("12%")


def test_casting_missing_is_not_zero():
    assert casting([Decimal("1"), None], Decimal("1"))["status"] == "SKIP"
    assert casting([Decimal("1")], Decimal("2"))["status"] == "FAIL"


def test_synthetic_word_and_checks():
    snapshot = parse_document(WORD)
    assert len(snapshot.tables) == 2
    assert snapshot.tables[0].rows[1][0].merged
    assert all(cell is None for cell in snapshot.tables[0].rows[1][1:])
    results = execute_checks(snapshot, load_config(CONFIG))
    by_id = {result.rule_id: result for result in results}
    assert by_id["BAL:V:期末"].status == "FAIL"
    assert by_id["BAL:V:期末"].difference == Decimal("-100")
    assert by_id["BAL:V:期初"].status == "PASS"
    assert by_id["BAL:V:减少"].status == "SKIP"
    assert by_id["BAL:H:乙:期末"].status == "SKIP"
    assert by_id["BAL:H:合计:期末"].status == "FAIL"
    assert by_id["UNKNOWN:T2"].status == "REVIEW"


def test_config_validation(tmp_path):
    book = load_workbook(CONFIG)
    book["TableRules"]["A3"] = "BAL"
    path = tmp_path / "bad.xlsx"
    book.save(path)
    with pytest.raises(ValueError, match="TableRules!3"):
        load_config(path)


def test_config_unknown_horizontal_column(tmp_path):
    book = load_workbook(CONFIG)
    book["TableRules"]["H2"] = "期末=期初+不存在"
    path = tmp_path / "bad_horizontal.xlsx"
    book.save(path)
    with pytest.raises(ValueError, match="TableRules!2"):
        load_config(path)


def test_config_rejects_implicit_zero(tmp_path):
    book = load_workbook(CONFIG)
    book["TableRules"]["G2"] = "ZERO"
    path = tmp_path / "implicit_zero.xlsx"
    book.save(path)
    with pytest.raises(ValueError, match="缺失金额不能视作零"):
        load_config(path)


def test_cli_export(tmp_path):
    assert main(["check", "--word", str(WORD), "--config", str(CONFIG), "--out", str(tmp_path)]) == 1
    output = next(tmp_path.glob("*/checks.xlsx"))
    book = load_workbook(output, read_only=True)
    assert book.sheetnames == ["Summary", "Results", "Coverage", "Trace", "RunInfo"]
    assert [row[0] for row in book["Coverage"].iter_rows(values_only=True)][1:] == [1, 2]
    assert book["Results"].max_row > 2
