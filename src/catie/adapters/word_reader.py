"""Read docx body tables without duplicating merged cells."""

from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from catie.models import CellSnapshot, DocumentSnapshot, TableSnapshot
from catie.money import parse_money


def _table_rows(table: Table, index: int) -> tuple[tuple[CellSnapshot | None, ...], ...]:
    result = []
    for row_no, tr in enumerate(table._tbl.tr_lst, 1):
        cells = []
        col = 1
        for tc in tr.tc_lst:
            props = tc.tcPr
            span_node = props.find(qn("w:gridSpan")) if props is not None else None
            span = int(span_node.get(qn("w:val"))) if span_node is not None else 1
            merge_node = props.find(qn("w:vMerge")) if props is not None else None
            continuation = merge_node is not None and merge_node.get(qn("w:val")) != "restart"
            if continuation:
                cells.extend([None] * span)
            else:
                text = "".join(node.text or "" for node in tc.iter(qn("w:t"))).strip()
                try:
                    amount = parse_money(text)
                except ValueError:
                    amount = None
                cells.append(CellSnapshot(row_no, col, text, f"T{index}R{row_no}C{col}",
                                          span > 1 or merge_node is not None, amount))
                cells.extend([None] * (span - 1))
            col += span
        result.append(tuple(cells))
    width = max((len(row) for row in result), default=0)
    return tuple(row + (None,) * (width - len(row)) for row in result)


def parse_document(path: Path) -> DocumentSnapshot:
    """Read main body in order; record unsupported areas as coverage gaps."""
    path = Path(path)
    raw = path.read_bytes()
    document = Document(path)
    tables = []
    paragraphs = []
    heading = ""
    heading_path = []
    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            paragraph = Paragraph(child, document)
            value = paragraph.text.strip()
            if value:
                paragraphs.append(value)
                heading = value
                if paragraph.style.name.startswith("Heading") or paragraph.style.name.startswith("标题"):
                    heading_path = [value]
        elif child.tag == qn("w:tbl"):
            index = len(tables) + 1
            table = Table(child, document)
            tables.append(TableSnapshot(index, heading, _table_rows(table, index), tuple(heading_path)))
    gaps = []
    with ZipFile(path) as archive:
        names = archive.namelist()
        for label, token in (("页眉", "word/header"), ("页脚", "word/footer"), ("批注", "word/comments")):
            if any(name.startswith(token) for name in names):
                gaps.append(label)
        xml = archive.read("word/document.xml")
        for label, token in (("文本框", b"txbxContent"), ("修订", b"<w:ins"), ("域", b"<w:fldChar")):
            if token in xml:
                gaps.append(label)
    if any(tc.find(qn("w:tbl")) is not None for table in document.tables for row in table.rows for tc in row._tr.tc_lst):
        gaps.append("嵌套表格")
    return DocumentSnapshot(path, sha256(raw).hexdigest(), tuple(tables), tuple(gaps), tuple(paragraphs))
