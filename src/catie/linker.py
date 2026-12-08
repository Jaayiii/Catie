"""P0-4 explicit Excel-to-Word binding loader and runner."""

from pathlib import Path

from openpyxl import load_workbook

from .adapters.office_com import ExcelBinding, WriteBinding, read_excel_facts, update_word
from .adapters.statement_writer import write_statement_template


def _rows(book, sheet: str, fields: tuple[str, ...]):
    if sheet not in book:
        raise ValueError(f"缺少 {sheet} 工作表")
    values = book[sheet].iter_rows(values_only=True)
    header = next(values, ())
    names = [str(value or "").strip() for value in header]
    if len(names) != len(set(names)) or any(name not in names for name in fields):
        raise ValueError(f"{sheet}!1: 列名缺失或重复")
    for number, row in enumerate(values, 2):
        if not any(value is not None for value in row):
            continue
        yield number, {name: str(row[names.index(name)] or "").strip() for name in fields}


def _required(value: str, location: str) -> bool:
    if value.lower() in {"true", "yes", "1", "是"}:
        return True
    if value.lower() in {"false", "no", "0", "否", ""}:
        return False
    raise ValueError(f"{location}: required 无效")


def load_link_bindings(config: Path, template: Path) -> tuple[tuple[ExcelBinding, ...], tuple[WriteBinding, ...]]:
    """Validate the P0-4 subset of the existing configuration workbook."""
    book = load_workbook(config, read_only=True, data_only=True)
    try:
        excel = []
        word = []
        ids = set()
        facts = set()
        for number, row in _rows(book, "ExcelBindings", ("binding_id", "direction", "fact_code", "sheet", "locator_type", "locator", "expected_label", "required")):
            if row["direction"].lower() != "read":
                continue
            key = row["binding_id"]
            fact = row["fact_code"]
            if not key or key in ids or not fact.isidentifier() or fact in facts:
                raise ValueError(f"ExcelBindings!{number}: 编号或金额代码为空/重复/无效")
            if row["locator_type"] not in {"excel_name", "cell"} or not row["locator"]:
                raise ValueError(f"ExcelBindings!{number}: 定位方式或位置无效")
            if row["locator_type"] == "cell" and not row["sheet"]:
                raise ValueError(f"ExcelBindings!{number}: 缺少工作表")
            ids.add(key)
            facts.add(fact)
            excel.append(ExcelBinding(key, fact, row["sheet"], row["locator_type"], row["locator"],
                                      row["expected_label"], _required(row["required"], f"ExcelBindings!{number}")))
        ids.clear()
        for number, row in _rows(book, "WordBindings", ("binding_id", "fact_code", "document", "locator_type", "locator", "expected_label", "format", "required")):
            key = row["binding_id"]
            if not key or key in ids or row["fact_code"] not in facts:
                raise ValueError(f"WordBindings!{number}: 编号重复或金额来源未配置")
            if row["document"] != template.name:
                raise ValueError(f"WordBindings!{number}: 文档名与模板不一致")
            if row["locator_type"] not in {"content_control", "bookmark", "table_cell"} or not row["locator"]:
                raise ValueError(f"WordBindings!{number}: 定位方式或位置无效")
            ids.add(key)
            word.append(WriteBinding(key, row["fact_code"], row["locator_type"], row["locator"],
                                     row["expected_label"], row["format"],
                                     _required(row["required"], f"WordBindings!{number}")))
        if not excel or not word:
            raise ValueError("P0-4 至少需要一个 Excel read 和 Word 写入绑定")
        return tuple(excel), tuple(word)
    finally:
        book.close()


def load_statement_write_bindings(config: Path, facts: dict):
    book = load_workbook(config, read_only=True, data_only=True)
    try:
        bindings = []
        for number, row in _rows(book, "ExcelBindings", ("binding_id", "direction", "fact_code", "sheet", "locator_type", "locator", "expected_label", "required")):
            if row["direction"].lower() != "write":
                continue
            if row["sheet"] not in {"BS", "IS", "CF", "EQ"}:
                raise ValueError(f"ExcelBindings!{number}: 四表名称无效")
            status = "READY" if row["fact_code"] in facts else "SKIP"
            bindings.append((row["binding_id"], row["sheet"], row["fact_code"], row["locator_type"],
                             row["locator"], row["expected_label"], status,
                             "" if status == "READY" else "来源金额缺失"))
        return tuple(bindings)
    finally:
        book.close()


def link(excel_path: Path, template: Path, config: Path, output: Path,
         statement_template: Path | None = None) -> dict[str, str]:
    excel_bindings, word_bindings = load_link_bindings(config, template)
    facts = read_excel_facts(excel_path, excel_bindings)
    rendered = update_word(template, output, facts, word_bindings)
    if statement_template:
        bindings = load_statement_write_bindings(config, facts)
        write_statement_template(statement_template, output.parent / "statements.xlsx", bindings, facts)
    return rendered
