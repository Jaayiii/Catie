"""Regression against the supplied 2026 GET and statement templates, when present."""

from collections import Counter
from decimal import Decimal
from hashlib import sha256
from pathlib import Path

import pytest
from openpyxl import load_workbook

from catie.light import NA, PASS, PENDING, SKIP, UNFILLED, check, load_rules


@pytest.mark.parametrize("cash_amount", [None, Decimal("1000")], ids=["blank-template", "filled-cash"])
def test_actual_template_reference_counts(tmp_path, cash_amount):
    root = Path(__file__).resolve().parents[1]
    get_files = list(root.glob("*单体*GET.xlsx"))
    report_files = list(root.glob("09030农鑫资产-2026-09.xlsx"))
    rules = root / "CATIE检查规则_实际模板绑定版.xlsx"
    if not get_files or not report_files or not rules.exists():
        pytest.skip("实际模板未提供")
    get_path, report_path = get_files[0], report_files[0]
    _, locations, configured, _ = load_rules(rules)
    assert len(locations) == 435
    assert len(configured) == 426
    assert all(str(row.get("启用")) == "是" for _, _, row in configured)
    originals = (get_path, report_path, rules)
    before = [sha256(path.read_bytes()).hexdigest() for path in originals]
    book = load_workbook(get_path)
    try:
        get_locations = [row for row in locations.values() if row.get("文件类型") == "GET"]
        assert len(get_locations) == 302
        # This supplied GET is an unfilled template, not the historical populated
        # snapshot that produced 27 passes. Detect input changes before comparing counts.
        assert all(book[row["工作表"]][row["单元格"]].value is None for row in get_locations), (
            "实际 GET 已配置金额发生变化；此基准针对空白模板，请核对测试输入版本"
        )
        if cash_amount is not None:
            for column in ("B", "C"):
                for row in range(2, 8):
                    book["明细情况"][f"{column}{row}"] = 0
                book["明细情况"][f"{column}2"] = cash_amount
                book["明细情况"][f"{column}8"] = cash_amount
            get_path = tmp_path / "filled_cash_GET.xlsx"
            book.save(get_path)
    finally:
        book.close()
    output, results = check(get_path, report_path, rules, tmp_path / "results", report_scope="母公司",
                            tolerance=Decimal("0.01"), recalculate=False)
    assert output.is_file()
    assert len(results) == 426
    if cash_amount is None:
        assert Counter(result.status for result in results) == {NA: 280, SKIP: 28, UNFILLED: 118}
    assert all(result.sources for result in results)
    c001, c002 = results[:2]
    assert c001.object_name == "货币资金附注期末合计"
    assert c001.logic == "合计应等于各明细项目期末金额之和"
    assert c001.edit_location == "明细情况!B8"
    assert c002.object_name == "货币资金附注期初合计"
    assert c002.edit_location == "明细情况!C8"
    for result in (c001, c002):
        if cash_amount is None:
            assert result.status == NA
            assert result.left is None and result.right is None
            assert "全空不适用" in result.reason
        else:
            assert result.status == PASS
            assert result.left == result.right == cash_amount
            assert result.difference == 0
    assert [sha256(path.read_bytes()).hexdigest() for path in originals] == before


def test_cross_note_actual_rules(tmp_path):
    root = Path(__file__).resolve().parents[1]
    get_files = list(root.glob("*单体*GET.xlsx"))
    report_files = list(root.glob("09030农鑫资产-2026-09.xlsx"))
    rules = root / "CATIE检查规则.xlsx"
    if not get_files or not report_files or not rules.exists():
        pytest.skip("实际模板未提供")
    _, locations, configured, _ = load_rules(rules)
    cross_note = [row for _, _, row in configured if str(row.get("规则编号")).startswith("XN")]
    assert len(locations) == 629
    assert len(configured) == 546
    assert len(cross_note) == 120
    assert sum(row.get("启用") == "是" for row in cross_note) == 53
    assert sum(row.get("启用") != "是" for row in cross_note) == 67
    before = [sha256(path.read_bytes()).hexdigest() for path in (get_files[0], report_files[0], rules)]
    _, results = check(get_files[0], report_files[0], rules, tmp_path, scope="附注之间勾稽检查",
                       report_scope="母公司", tolerance=Decimal("0.01"), recalculate=False)
    by_id = {result.rule_id: result for result in results}
    assert len(by_id) == 120
    assert sum(result.status == PENDING for result in results) == 67
    assert all(by_id[str(row["规则编号"])].internal_type == "CROSS_NOTE" for row in cross_note)
    assert [sha256(path.read_bytes()).hexdigest() for path in (get_files[0], report_files[0], rules)] == before
