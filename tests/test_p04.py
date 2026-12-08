"""P0-4 binding validation and Office adapter contract checks."""

from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

from catie.adapters import office_com
from catie.linker import load_link_bindings


def _config(path, word="template.docx", locator="TOTAL"):
    book = Workbook()
    excel = book.active
    excel.title = "ExcelBindings"
    excel.append(("binding_id", "direction", "fact_code", "sheet", "locator_type", "locator", "expected_label", "required"))
    excel.append(("E1", "read", "CASH", "Data", "cell", "B2", "现金", "yes"))
    target = book.create_sheet("WordBindings")
    target.append(("binding_id", "fact_code", "document", "locator_type", "locator", "expected_label", "format", "required"))
    target.append(("W1", "CASH", word, "content_control", locator, "", "#,##0.00", "yes"))
    book.save(path)


def test_load_link_bindings_rejects_wrong_template_and_accepts_explicit_pair(tmp_path):
    path = tmp_path / "config.xlsx"
    _config(path)
    excel, word = load_link_bindings(path, tmp_path / "template.docx")
    assert (excel[0].fact_code, word[0].locator) == ("CASH", "TOTAL")
    with pytest.raises(ValueError, match="文档名"):
        load_link_bindings(path, tmp_path / "other.docx")


class _Cell:
    Count = 1
    Value2 = 125.5
    Text = "125.50"

    def Offset(self, *_):
        return type("Label", (), {"Value": "现金"})()


class _Workbook:
    def __init__(self):
        self.closed = False

    def Worksheets(self, name):
        assert name == "Data"
        return self

    def Range(self, address):
        assert address == "B2"
        return _Cell()

    def Close(self, SaveChanges):
        assert SaveChanges is False
        self.closed = True


class _Excel:
    CalculationState = 0

    def __init__(self):
        self.book = _Workbook()
        self.Workbooks = self
        self.quit = False
        self.recalculated = False

    def Open(self, *_args, **kwargs):
        assert kwargs == {"UpdateLinks": 0, "ReadOnly": True}
        return self.book

    def CalculateFullRebuild(self):
        self.recalculated = True

    def Quit(self):
        self.quit = True


def test_excel_com_recalculates_and_closes_private_instance(monkeypatch, tmp_path):
    app = _Excel()
    monkeypatch.setattr(office_com, "_office_app", lambda name: app)
    binding = office_com.ExcelBinding("E1", "CASH", "Data", "cell", "B2", "现金", True)
    assert office_com.read_excel_facts(tmp_path / "book.xlsx", [binding]) == {"CASH": Decimal("125.5")}
    assert app.recalculated and app.book.closed and app.quit


def test_excel_com_rejects_formula_error_and_still_closes(monkeypatch, tmp_path):
    app = _Excel()
    monkeypatch.setattr(office_com, "_office_app", lambda name: app)
    monkeypatch.setattr(_Cell, "Text", "#VALUE!")
    binding = office_com.ExcelBinding("E1", "CASH", "Data", "cell", "B2", "现金", True)
    with pytest.raises(ValueError, match="公式错误"):
        office_com.read_excel_facts(tmp_path / "book.xlsx", [binding])
    assert app.book.closed and app.quit


class _Control:
    Tag = "TOTAL"

    def __init__(self, text):
        self.Range = type("Range", (), {"Text": text})()


class _Document:
    def __init__(self, app, text):
        self.app = app
        self.ContentControls = [_Control(text)]
        self.closed = False

    def SaveAs2(self, path, FileFormat):
        assert FileFormat == 16
        self.app.saved = self.ContentControls[0].Range.Text

    def Close(self, SaveChanges):
        assert SaveChanges is False
        self.closed = True


class _Word:
    def __init__(self):
        self.Documents = self
        self.saved = None
        self.opened = []
        self.quit = False

    def Open(self, path, ReadOnly, AddToRecentFiles):
        assert ReadOnly and not AddToRecentFiles
        document = _Document(self, self.saved or "0")
        self.opened.append(document)
        return document

    def Quit(self):
        self.quit = True


def test_word_com_saves_reopens_and_verifies_rounded_value(monkeypatch, tmp_path):
    app = _Word()
    monkeypatch.setattr(office_com, "_office_app", lambda name: app)
    binding = office_com.WriteBinding("W1", "CASH", "content_control", "TOTAL", "", "#,##0.00", True)
    result = office_com.update_word(tmp_path / "template.docx", tmp_path / "draft.docx",
                                    {"CASH": Decimal("125.505")}, [binding])
    assert result == {"W1": "125.51"}
    assert len(app.opened) == 2 and all(item.closed for item in app.opened) and app.quit


def test_linker_can_emit_word_and_statement_drafts_without_overwriting_inputs(monkeypatch, tmp_path):
    from catie import linker
    from catie.workflows import run_linker

    config = tmp_path / "config.xlsx"
    _config(config)
    book = load_workbook(config)
    book["ExcelBindings"].append(("W_BS", "write", "CASH", "BS", "cell", "B2", "货币资金", "yes"))
    book.save(config)
    source = tmp_path / "source.xlsx"
    Workbook().save(source)
    word = tmp_path / "template.docx"
    word.write_bytes(b"mock template")
    statement_template = tmp_path / "statement_template.xlsx"
    statement = Workbook()
    statement.active.title = "BS"
    statement.active["A2"] = "货币资金"
    statement.save(statement_template)
    monkeypatch.setattr(linker, "read_excel_facts", lambda *_: {"CASH": Decimal("123")})
    monkeypatch.setattr(linker, "update_word", lambda _template, output, *_: output.write_bytes(b"mock draft"))
    output = run_linker(source, word, config, tmp_path / "out", statement_template)
    assert output.read_bytes() == b"mock draft"
    result = load_workbook(output.parent / "statements.xlsx")
    try:
        assert result["BS"]["B2"].value == 123
    finally:
        result.close()
    assert word.read_bytes() == b"mock template"
