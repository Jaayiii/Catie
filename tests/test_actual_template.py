"""Regression against the supplied 2026 GET and statement templates, when present."""

from collections import Counter
from decimal import Decimal
from hashlib import sha256
from pathlib import Path

import pytest

from catie.light import PASS, PENDING, SKIP, UNFILLED, check, load_rules


def test_actual_template_reference_counts(tmp_path):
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
    before = [sha256(path.read_bytes()).hexdigest() for path in (get_path, report_path, rules)]
    output, results = check(get_path, report_path, rules, tmp_path, report_scope="母公司",
                            tolerance=Decimal("0.01"), recalculate=False)
    assert output.is_file()
    assert len(results) == 426
    assert Counter(result.status for result in results) == {PASS: 27, SKIP: 15, UNFILLED: 384}
    assert all(result.sources for result in results)
    c001, c002 = results[:2]
    assert c001.object_name == "货币资金附注期末合计"
    assert c001.logic == "合计应等于各明细项目期末金额之和"
    assert c001.edit_location == "明细情况!B8"
    assert c002.object_name == "货币资金附注期初合计"
    assert c002.edit_location == "明细情况!C8"
    assert [sha256(path.read_bytes()).hexdigest() for path in (get_path, report_path, rules)] == before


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
