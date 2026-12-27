"""Format coverage, including optional real Excel round trips."""

from hashlib import sha256
import os
from zipfile import ZipFile

import pytest

from catie.bindings import confirm_location, suggest_locations
from catie.excel_io import FORMATS, open_excel, save_excel, validate_excel
from catie.light import PASS, check
from test_light import make_books


@pytest.mark.parametrize("extension", [".xlsx", ".xlsm", ".xltx", ".xltm", ".XLSM"])
def test_xml_formats_end_to_end(tmp_path, extension):
    paths = make_books(tmp_path)
    converted = []
    for path in paths:
        with open_excel(path) as book:
            target = path.with_suffix(extension)
            save_excel(book, target)
        converted.append(target)
    before = [sha256(p.read_bytes()).digest() for p in converted]
    _, results = check(*converted, tmp_path / "out", recalculate=False)
    assert next(r for r in results if r.rule_id == "CAST").status == PASS
    assert next(r for r in results if r.rule_id == "TIE").status == PASS
    assert [sha256(p.read_bytes()).digest() for p in converted] == before
    assert suggest_locations(converted[2], "N_TOTAL", get_path=converted[0]).candidates
    backup = confirm_location(converted[2], "N_TOTAL", report_scope="合并",
                              sheet="附注一", address="B5", get_path=converted[0])
    assert sha256(backup.read_bytes()).digest() == before[2]
    with open_excel(converted[2]) as rules:
        assert rules["02_数据定位"]["D2"].value == "B5"
        assert rules.template == (extension.lower() in {".xltx", ".xltm"})


def test_macro_rule_confirmation_keeps_vba(tmp_path):
    get, _, rules = make_books(tmp_path)
    macro = rules.with_suffix(".xlsm")
    # Opaque VBA payload: verify it survives editing without executing any code.
    with ZipFile(rules) as source, ZipFile(macro, "w") as target:
        for name in source.namelist():
            target.writestr(name, source.read(name))
        target.writestr("xl/vbaProject.bin", b"test VBA payload")
    confirm_location(macro, "N_TOTAL", report_scope="合并", sheet="附注一",
                     address="B5", get_path=get)
    with ZipFile(macro) as result:
        assert result.read("xl/vbaProject.bin") == b"test VBA payload"


def test_invalid_format(tmp_path):
    with pytest.raises(ValueError, match="Excel"):
        validate_excel(tmp_path / "test.csv", existing=False)


def test_mixed_formats_and_recalculation_fallback(tmp_path, monkeypatch):
    get, report, rules = make_books(tmp_path)
    with open_excel(get) as book:
        macro = get.with_suffix(".xlsm")
        save_excel(book, macro)
    with open_excel(rules) as book:
        template = rules.with_suffix(".xltx")
        save_excel(book, template)

    def unavailable(*args, **kwargs):
        raise RuntimeError("Excel unavailable")

    monkeypatch.setattr("catie.light.convert_copy", unavailable)
    _, results = check(macro, report, template, tmp_path / "out", recalculate=True)
    assert next(r for r in results if r.rule_id == "TIE").status == PASS
    assert all(s.path in {macro.resolve(), report.resolve()} for r in results for s in r.sources)


@pytest.mark.skipif(os.environ.get("CATIE_TEST_OFFICE") != "1", reason="requires local Microsoft Excel")
@pytest.mark.parametrize("extension", list(FORMATS))
def test_office_round_trip(tmp_path, extension):
    paths = make_books(tmp_path)
    converted = []
    for path in paths:
        with open_excel(path) as book:
            target = path.with_name(path.stem + "_native" + extension)
            save_excel(book, target)
        converted.append(target)
    before = [sha256(p.read_bytes()).digest() for p in converted]
    for recalculate in (False, True):
        _, results = check(*converted, tmp_path / "out", recalculate=recalculate)
        assert next(r for r in results if r.rule_id == "TIE").status == PASS
        assert [sha256(p.read_bytes()).digest() for p in converted] == before
    assert suggest_locations(converted[2], "N_TOTAL", get_path=converted[0]).candidates
    backup = confirm_location(converted[2], "N_TOTAL", report_scope="合并", sheet="附注一",
                              address="B5", get_path=converted[0])
    assert sha256(backup.read_bytes()).digest() == before[2]
    with open_excel(converted[2]) as rules:
        assert rules["02_数据定位"]["D2"].value == "B5"
