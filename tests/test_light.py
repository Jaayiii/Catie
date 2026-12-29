from decimal import Decimal
from hashlib import sha256
import shutil
import pytest
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from catie.bindings import confirm_location, suggest_locations
from catie.light import FAIL, NA, PASS, PENDING, SKIP, UNFILLED, _number, check


def make_books(root, *, wrong=False, blank=False, duplicate=False, formula=False, unit="元"):
    get = Workbook()
    note = get.active
    note.title = "附注一"
    for row in (("项目", "期末"), ("甲", "1,000"), ("乙", "(200)"),
                ("其中：乙明细", "50"), ("合计", None if blank else ("=SUM(B2:B3)" if formula else (801 if wrong else 800)))):
        note.append(row)
    get.create_sheet("未配置附注")
    get_path = root / "get.xlsx"
    get.save(get_path)
    report = Workbook()
    ws = report.active
    ws.title = "资产负债表"
    ws.append(("项目", "期末"))
    ws.append(("货币资金", Decimal("0.08") if unit == "万元" else 800))
    report_path = root / "report.xlsx"
    report.save(report_path)
    rules = Workbook()
    params = rules.active
    params.title = "01_基础参数"
    params.append(("参数", "参数值", "说明"))
    for key, value in (("GET表金额单位", "元"), ("财务报表金额单位", unit),
                       ("金额检查容差", "0.01"), ("是否重新计算Excel", "否")):
        params.append((key, value, ""))
    loc = rules.create_sheet("02_数据定位")
    loc.append(("数据编码", "文件类型", "工作表", "单元格", "数据名称", "表格标题", "行关键词", "列关键词", "定位状态", "口径备注", "搜索范围"))
    loc.append(("N_TOTAL", "GET", "附注一", "", "附注合计", "", "合计", "期末", "已确认", "", "A1:B5"))
    loc.append(("R_CASH", "REPORT", "资产负债表", "B2", "货币资金", "", "", "", "已确认", "", ""))
    if duplicate:
        loc.append(("N_DUP", "GET", "附注一", "", "重复", "", "甲", "期末", "已确认", "", "A1:B5"))
        note[3][0].value = "甲"
        get.save(get_path)
    casting = rules.create_sheet("03_纵横向检查")
    casting.append(("规则编号", "工作表", "检查类型", "目标单元格", "计算表达式", "目标数据编码", "启用", "适用条件", "依据URL"))
    casting.append(("CAST", "附注一", "纵向", "", "SUM(B2:B3)", "N_TOTAL", "是", "", ""))
    casting.append(("DISABLED", "附注一", "横向", "", "N_TOTAL", "N_TOTAL", "否", "", ""))
    tie = rules.create_sheet("04_勾稽检查")
    tie.append(("规则编号", "检查事项", "左侧表达式", "右侧表达式", "容差", "启用", "适用条件", "依据URL"))
    tie.append(("TIE", "报表与附注", "R_CASH", "N_TOTAL", "0.01", "是", "", ""))
    auto = rules.create_sheet("05_自动识别")
    auto.append(("识别类型", "关键词", "处理方法", "启用"))
    auto.append(("未配置附注", "附注", "登记覆盖", "是"))
    rules_path = root / "rules.xlsx"
    rules.save(rules_path)
    return get_path, report_path, rules_path


def run(root, **kwargs):
    inputs = make_books(root, **kwargs)
    before = [sha256(path.read_bytes()).hexdigest() for path in inputs]
    output, results = check(*inputs, root / "out", recalculate=False)
    assert [sha256(path.read_bytes()).hexdigest() for path in inputs] == before
    return output, {result.rule_id: result for result in results}


def test_normal_units_export_and_coverage(tmp_path):
    output, result = run(tmp_path, unit="万元")
    assert result["CAST"].status == PASS
    assert result["TIE"].status == PASS
    assert result["DISABLED"].status == PENDING
    assert result["AUTO:未配置附注"].status == SKIP
    book = load_workbook(output)
    assert book["Results"].auto_filter.ref == book["Results"].dimensions
    assert book["Results"].freeze_panes == "A2"
    assert book["Coverage"].auto_filter.ref == book["Coverage"].dimensions
    assert book["Results"]["J2"].hyperlink is not None
    assert str((tmp_path / "get.xlsx").resolve().as_posix()) in book["Results"]["J2"].hyperlink.target
    assert any(row[0] == "未配置附注" and row[1] == "未配置"
               and "未设置数据定位" in row[2] for row in book["Coverage"].values)
    book.close()


def test_cross_note_operators_and_disabled_rule(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(get)
    ws = book.create_sheet("附注二")
    ws["B2"], ws["B3"] = 1000, 900
    book.save(get)
    book = load_workbook(rules)
    loc = book["02_数据定位"]
    loc.append(("X_LEFT", "GET", "附注一", "B2", "原表金额", "", "", "", "已确认", "", ""))
    loc.append(("X_EQUAL", "GET", "附注二", "B2", "另表金额", "", "", "", "已确认", "", ""))
    loc.append(("X_SMALL", "GET", "附注二", "B3", "部分披露", "", "", "", "已确认", "", ""))
    tie = book["04_勾稽检查"]
    tie["I1"], tie["J1"], tie["K1"], tie["L1"], tie["M1"] = "检查类型", "运算符", "比例下限", "比例上限", "条件表达式"
    for rule_id, left, right, operator, enabled, low, high, condition in (
        ("XN001", "X_LEFT", "X_EQUAL", "EQ", "是", None, None, None),
        ("XN002", "X_SMALL", "X_EQUAL", "LE", "是", None, None, None),
        ("XN003", "X_EQUAL", "X_SMALL", "GE", "是", None, None, None),
        ("XN004", "X_SMALL", "X_EQUAL", "RATIO", "是", "80%", "100%", None),
        ("XN005", "X_LEFT", "X_EQUAL", "CONDITIONAL", "是", None, None, "1"),
        ("XN006", "X_LEFT", "X_EQUAL", "EQ", "否", None, None, None),
    ):
        tie.append((rule_id, "附注间", left, right, "0.01", enabled, "", "",
                    "附注之间勾稽", operator, low, high, condition))
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", scope="附注之间勾稽检查", recalculate=False)
    lookup = {item.rule_id: item for item in results}
    assert sum(code.startswith("XN") for code in lookup) == 6
    assert all(lookup[code].status == PASS for code in ("XN001", "XN002", "XN003", "XN004", "XN005")), {
        code: (lookup[code].status, lookup[code].reason) for code in ("XN001", "XN002", "XN003", "XN004", "XN005")
    }
    assert lookup["XN006"].status == PENDING
    assert lookup["XN001"].internal_type == "CROSS_NOTE"
    assert {source.sheet for source in lookup["XN001"].sources} == {"附注一", "附注二"}
    assert "比例 → 0.9" in lookup["XN004"].expression


def test_wrong_total_and_blank(tmp_path):
    _, result = run(tmp_path, wrong=True)
    assert result["CAST"].status == FAIL
    assert result["CAST"].difference == Decimal("-1")
    _, result = run(tmp_path, blank=True)
    assert result["CAST"].status == SKIP
    assert result["TIE"].status == SKIP
    assert "附注数据缺失" in result["TIE"].reason


def test_zero_report_and_blank_note_pending(tmp_path):
    get, report, rules = make_books(tmp_path, blank=True)
    book = load_workbook(report)
    book["资产负债表"]["B2"] = 0
    book.save(report)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    assert {item.rule_id: item.status for item in results}["TIE"] == UNFILLED


@pytest.mark.parametrize("value, expected", [(None, NA), ("", NA), (0, FAIL), ("-", UNFILLED),
                                            ("=1+1", SKIP), ("#DIV/0!", SKIP)])
def test_report_empty_is_inapplicable_but_zero_and_reading_errors_are_not(tmp_path, value, expected):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(report)
    book["资产负债表"]["B2"] = value
    book.save(report)
    output, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    result = next(r for r in results if r.rule_id == "TIE")
    assert result.status == expected
    if expected == NA:
        assert result.feedback == "报表金额为空，本项不适用"
        assert result.left is None and result.right is None and result.difference is None
        assert any(s.kind == "REPORT" and s.address == "B2" for s in result.sources)
        saved = load_workbook(output, data_only=True)
        rows = list(saved["Results"].values)
        assert rows[0][-1] == "反馈要点"
        assert next(row for row in rows[1:] if row[0] == "TIE")[-1] == result.feedback
        saved.close()


def test_report_empty_precedes_pending_get_and_direct_cell_reference(tmp_path):
    get, report, rules = make_books(tmp_path, blank=True)
    book = load_workbook(report)
    book["资产负债表"]["B2"] = None
    book.save(report)
    book = load_workbook(rules)
    book["02_数据定位"]["I2"] = "待绑定"
    book["04_勾稽检查"]["F2"] = "否"
    book["04_勾稽检查"]["D2"] = 'CELL("REPORT","资产负债表","B2")'
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    assert next(r for r in results if r.rule_id == "TIE").status == NA


def test_pending_feedback_names_the_confirmation_task(tmp_path):
    get, report, rules = make_books(tmp_path, blank=True)
    book = load_workbook(rules)
    book["04_勾稽检查"]["F2"] = "否"
    book["02_数据定位"]["I2"] = "待绑定"
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    pending = next(r for r in results if r.rule_id == "TIE")
    assert pending.status == PENDING
    assert pending.feedback == "待绑定：附注合计"
    assert ".xlsx" not in pending.feedback
    book = load_workbook(rules)
    book["02_数据定位"]["I2"] = "已确认"
    book["01_基础参数"].append(("报表范围", "母公司", ""))
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", report_scope="合并", recalculate=False)
    assert next(r for r in results if r.rule_id == "TIE").feedback == "待确认报表口径"


def test_empty_report_does_not_hide_another_report_formula_failure(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(report)
    book["资产负债表"]["B2"] = None
    book["资产负债表"]["B3"] = "=1+1"
    book.save(report)
    book = load_workbook(rules)
    book["02_数据定位"].append(("R_OTHER", "REPORT", "资产负债表", "B3", "其他报表金额", "", "", "", "已确认"))
    book["04_勾稽检查"]["C2"] = "R_CASH+R_OTHER"
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    result = next(r for r in results if r.rule_id == "TIE")
    assert result.status == SKIP and "公式缓存" in result.reason


def test_merged_report_location_is_not_an_empty_amount(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(report)
    book["资产负债表"].merge_cells("B2:C2")
    book.save(report)
    book = load_workbook(rules)
    book["02_数据定位"]["D3"] = "C2"
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    result = next(r for r in results if r.rule_id == "TIE")
    assert result.status == SKIP and "合并区域" in result.reason
    assert result.feedback == "待改正合并单元格定位"


def test_explicit_blank_zero_and_special_sheet_reference(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(get)
    ws = book["附注一"]
    ws.title = "附注（一）_2"
    ws["B3"] = None
    ws["B5"] = 1000
    book.save(get)
    book = load_workbook(rules)
    loc = book["02_数据定位"]
    loc["C2"] = "附注（一）_2"
    loc["D2"] = "B5"
    cast = book["03_纵横向检查"]
    cast["B2"] = "附注（一）_2"
    cast["E2"] = "SUM('附注（一）_2'!B2:B3)"
    cast["J1"] = "空白明细处理"
    cast["J2"] = "按零"
    tie = book["04_勾稽检查"]
    tie["C2"] = 'CELL("GET","附注（一）_2","B5")'
    tie["D2"] = "N_TOTAL"
    tie["G2"] = "同一报表口径，待复核说明"
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    status = {item.rule_id: item.status for item in results}
    assert status["CAST"] == PASS
    assert status["TIE"] == PASS


def test_formula_cache_and_duplicate_locator(tmp_path):
    _, result = run(tmp_path, formula=True)
    assert result["CAST"].status == SKIP
    assert "公式" in result["CAST"].reason
    get, report, rules = make_books(tmp_path, duplicate=True)
    book = load_workbook(rules)
    book["02_数据定位"]["G2"] = "甲"
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    assert next(item for item in results if item.rule_id == "CAST").status == SKIP
    assert next(item for item in results if item.rule_id == "TIE").status == SKIP


def test_expression_rejects_code_and_nested_subtotal(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(get)
    book["附注一"]["A4"] = "小计"
    book["附注一"]["B4"] = 800
    book.save(get)
    book = load_workbook(rules)
    sheet = book["03_纵横向检查"]
    sheet["E2"] = "SUM(B2:B4)"
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    assert next(item for item in results if item.rule_id == "CAST").status == SKIP


def test_formula_error_cache_is_not_treated_as_amount(tmp_path, monkeypatch):
    get, report, rules = make_books(tmp_path, formula=True)
    with ZipFile(get) as source:
        content = {name: source.read(name) for name in source.namelist()}
    xml = content["xl/worksheets/sheet1.xml"]
    xml = xml.replace(b'<c r="B5"><f>SUM(B2:B3)</f><v></v></c>',
                      b'<c r="B5" t="e"><f>SUM(B2:B3)</f><v>#DIV/0!</v></c>')
    assert b"#DIV/0!" in xml
    content["xl/worksheets/sheet1.xml"] = xml
    with ZipFile(get, "w") as target:
        for name, data in content.items():
            target.writestr(name, data)

    def fake_recalculate(path, temp):
        shutil.copy2(path, temp)
        return True, ""

    monkeypatch.setattr("catie.light._recalculate_copy", fake_recalculate)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=True)
    assert next(item for item in results if item.rule_id == "CAST").status == SKIP
    book = load_workbook(rules)
    book["03_纵横向检查"]["E2"] = "__import__('os')"
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    assert next(item for item in results if item.rule_id == "CAST").status == SKIP


def test_horizontal_and_percentage(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(get)
    ws = book["附注一"]
    ws["C2"], ws["D2"], ws["E2"] = 100, 200, 300
    book.save(get)
    book = load_workbook(rules)
    sheet = book["03_纵横向检查"]
    sheet.append(("CROSS", "附注一", "横向", "E2", "SUM(C2:D2)", "", "是", "", ""))
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    assert next(item for item in results if item.rule_id == "CROSS").status == PASS
    assert _number("12.5%") == Decimal("0.125")
    assert _number("(12.5%)") == Decimal("-0.125")


def test_note_and_statement_internal_ties(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(get)
    book.create_sheet("附注二")["B2"] = 800
    book.save(get)
    book = load_workbook(report)
    ws = book["资产负债表"]
    ws["B3"], ws["B4"] = 300, 500
    book.save(report)
    book = load_workbook(rules)
    loc = book["02_数据定位"]
    loc.append(("N_TWO", "GET", "附注二", "B2", "附注二金额", "", "", "", "已确认", "", ""))
    loc.append(("R_A", "REPORT", "资产负债表", "B3", "分项甲", "", "", "", "已确认", "", ""))
    loc.append(("R_B", "REPORT", "资产负债表", "B4", "分项乙", "", "", "", "已确认", "", ""))
    tie = book["04_勾稽检查"]
    tie.append(("NOTE_TIE", "附注间", "N_TOTAL", "N_TWO", "0.01", "是", "", ""))
    tie.append(("REPORT_TIE", "报表内部", "R_A+R_B", "R_CASH", "0.01", "是", "", ""))
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    lookup = {item.rule_id: item for item in results}
    assert lookup["NOTE_TIE"].status == PASS
    assert lookup["REPORT_TIE"].status == PASS


def test_auto_cast_skips_included_detail(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(get)
    ws = book["未配置附注"]
    for row in (("项目", "期末"), ("甲", 100), ("其中：甲明细", 30), ("乙", 200), ("合计", 300)):
        ws.append(row)
    book.save(get)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    auto = next(item for item in results if item.rule_id == "AUTO:未配置附注!B5")
    assert auto.status == PASS
    assert auto.left == Decimal("300")


def test_optional_rule_explanation_overrides_and_exports(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(rules)
    sheet = book["03_纵横向检查"]
    columns = ("核对对象", "规则说明", "左侧含义", "右侧含义", "目标位置", "来源位置", "修改建议")
    values = ("现金附注期末", "逐项相加核对合计", "明细求和", "披露合计", "附注一!B5", "附注一!B2:B3", "复核附注合计")
    for index, (header, value) in enumerate(zip(columns, values), 10):
        sheet.cell(1, index, header)
        sheet.cell(2, index, value)
    book.save(rules)
    output, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    cast = next(item for item in results if item.rule_id == "CAST")
    assert (cast.object_name, cast.logic, cast.left_meaning, cast.right_meaning) == values[:4]
    assert cast.edit_location == values[4]
    assert cast.source_location.startswith(values[5] + "（实际取数：")
    assert "附注一!B5" in cast.source_location
    assert cast.suggestion == values[6]
    saved = load_workbook(output, read_only=True, data_only=True)
    headers = list(next(saved["Results"].values))
    assert headers[10:17] == ["核对对象", "逻辑说明", "左侧含义", "右侧含义", "修改位置", "来源位置", "修改建议"]
    exported = list(saved["Results"].values)[1][10:17]
    assert exported[:5] == values[:5]
    assert exported[5] == cast.source_location
    assert exported[6] == values[6]
    saved.close()


def test_candidate_confirmation_and_scope_isolation(tmp_path):
    get, report, rules = make_books(tmp_path)
    source_hashes = (sha256(get.read_bytes()).hexdigest(), sha256(report.read_bytes()).hexdigest())
    book = load_workbook(rules)
    book["01_基础参数"].append(("报表范围", "待确认", ""))
    book["02_数据定位"]["I2"] = "待绑定"
    book["02_数据定位"]["I3"] = "待绑定"
    book.save(rules)
    suggestions = suggest_locations(rules, "N_TOTAL", get_path=get)
    assert [(item.sheet, item.address) for item in suggestions.candidates] == [("附注一", "B5")]
    backup = confirm_location(rules, "N_TOTAL", report_scope="合并", sheet="附注一",
                              address="B5", get_path=get)
    assert backup.is_file()
    confirm_location(rules, "R_CASH", report_scope="合并", sheet="资产负债表",
                     address="B2", report_path=report)
    assert (sha256(get.read_bytes()).hexdigest(), sha256(report.read_bytes()).hexdigest()) == source_hashes
    book = load_workbook(rules)
    loc = book["02_数据定位"]
    assert loc["D2"].value == "B5" and loc["I2"].value == "已确认"
    assert book["03_纵横向检查"]["G2"].value == "是"
    book.close()
    _, results = check(get, report, rules, tmp_path / "out", report_scope="合并", recalculate=False)
    assert {item.rule_id: item.status for item in results}["TIE"] == PASS
    _, results = check(get, report, rules, tmp_path / "out", report_scope="母公司", recalculate=False)
    assert {item.rule_id: item.status for item in results}["TIE"] == SKIP


def test_ambiguous_candidates_and_safety_rules_do_not_auto_check(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(get)
    book["附注一"]["A3"] = "甲"
    book.save(get)
    book = load_workbook(rules)
    book["02_数据定位"]["G2"] = "甲"
    auto = book["05_自动识别"]
    auto["A2"], auto["B2"] = "未绑定规则", "附注"
    book.save(rules)
    suggestions = suggest_locations(rules, "N_TOTAL", get_path=get)
    assert len(suggestions.candidates) == 2
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    assert not any(item.rule_id.startswith("AUTO:") for item in results)


def test_scope_mismatch_precedes_blank_detail(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(get)
    book["附注一"]["B2"] = None
    book.save(get)
    book = load_workbook(rules)
    book["01_基础参数"].append(("报表范围", "单体", ""))
    book.save(rules)
    output, results = check(get, report, rules, tmp_path / "out", report_scope="合并", recalculate=False)
    cast = next(r for r in results if r.rule_id == "CAST")
    assert cast.status == SKIP
    assert "取数配置不匹配" in cast.reason and "报表范围" in cast.reason
    assert "金额缺失" not in cast.reason
    saved = load_workbook(output, data_only=True)
    info = dict(saved["RunInfo"].values)
    assert info["selected_report_scope"] == "合并"
    assert info["configured_report_scope"] == "单体"
    saved.close()


def test_explicit_all_blank_inapplicable_does_not_hide_data(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(rules)
    book["03_纵横向检查"]["H2"] = "目标有值时空白明细按零；全空不适用"
    book.save(rules)
    for amount, expected in ((None, NA), (0, PASS), (800, PASS)):
        book = load_workbook(get)
        book["附注一"]["B2"] = amount
        book["附注一"]["B3"] = None
        book["附注一"]["B5"] = amount
        book.save(get)
        _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
        by_id = {r.rule_id: r for r in results}
        assert by_id["CAST"].status == expected
        # An unrelated non-zero report still needs its missing note investigated.
        if amount is None:
            assert by_id["TIE"].status == SKIP
    book = load_workbook(get)
    book["附注一"]["B2"] = "=1+1"
    book["附注一"]["B5"] = None
    book.save(get)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    assert next(r for r in results if r.rule_id == "CAST").status == SKIP


def test_sum_prior_period_uses_labels_beyond_adjacent_amount_column(tmp_path):
    get, report, rules = make_books(tmp_path)
    book = load_workbook(get)
    ws = book["附注一"]
    for row, value in ((2, 1000), (3, -200), (4, 50), (5, 800)):
        ws.cell(row, 3, value)
    book.save(get)
    book = load_workbook(rules)
    book["02_数据定位"]["D2"] = "C5"
    book["03_纵横向检查"]["E2"] = "SUM(C2:C4)"
    book.save(rules)
    _, results = check(get, report, rules, tmp_path / "out", recalculate=False)
    cast = next(r for r in results if r.rule_id == "CAST")
    assert cast.status == PASS and cast.left == Decimal(800)
    assert all(s.address != "C4" for s in cast.sources)
