"""Excel format handling; Office operations always use disposable copies."""

from contextlib import contextmanager
from io import BytesIO
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile
from xml.etree import ElementTree

from openpyxl import load_workbook


FORMATS = {".xlsx": 51, ".xlsm": 52, ".xls": 56, ".xlsb": 50,
           ".xltx": 54, ".xltm": 53, ".xlt": 17}
XML_FORMATS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
EXCEL_FILTER = "Excel (" + " ".join("*" + ext for ext in FORMATS) + ")"


def validate_excel(path, *, existing=True):
    path = Path(path).resolve()
    if path.suffix.lower() not in FORMATS:
        raise ValueError("Excel 文件格式须为 " + "、".join(FORMATS))
    if existing and not path.is_file():
        raise ValueError(f"Excel 文件不存在: {path}")
    return path


@contextmanager
def office_book(path, *, recalculate=False):
    """Open a private copy without macros, external links or automatic calculation."""
    app = book = scratch = None
    initialized = False
    try:
        import pythoncom
        from win32com.client import DispatchEx
        pythoncom.CoInitialize()
        initialized = True
        app = DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.AutomationSecurity = 3
        app.EnableEvents = False
        scratch = app.Workbooks.Add()
        app.Calculation = -4135  # xlCalculationManual: preserve caches unless requested.
        app.CalculateBeforeSave = False
        book = app.Workbooks.Open(str(Path(path).resolve()), UpdateLinks=0, ReadOnly=False,
                                  Password="", WriteResPassword="", IgnoreReadOnlyRecommended=True,
                                  Editable=True)
        if recalculate:
            app.CalculateFullRebuild()
            if app.CalculationState != 0:
                raise RuntimeError("Excel 重算未完成")
        yield book
    except Exception as error:
        raise RuntimeError(f"Excel 处理失败（此格式转换/重算需要 Windows Microsoft Excel 和 pywin32）: {error}") from error
    finally:
        try:
            if book is not None:
                book.Close(SaveChanges=False)
                book = None
        finally:
            try:
                if app is not None:
                    try:
                        if scratch is not None:
                            scratch.Close(SaveChanges=False)
                            scratch = None
                    finally:
                        app.Quit()
                        app = None
            finally:
                if initialized:
                    pythoncom.CoUninitialize()


def convert_copy(source, target, *, recalculate=False):
    """Save a real target-format file, never just rename a binary workbook."""
    with TemporaryDirectory(prefix="catie-office-") as directory:
        copy = Path(directory) / ("source" + Path(source).suffix)
        converted = Path(directory) / ("converted" + Path(target).suffix)
        shutil.copy2(source, copy)
        with office_book(copy, recalculate=recalculate) as book:
            book.CheckCompatibility = False
            book.SaveAs(str(converted.resolve()), FileFormat=FORMATS[Path(target).suffix.lower()])
            del book
        shutil.copy2(converted, target)


@contextmanager
def readable_excel(path):
    path = validate_excel(path)
    if path.suffix.lower() in XML_FORMATS:
        yield path
    else:
        with TemporaryDirectory(prefix="catie-read-") as directory:
            converted = Path(directory) / "readable.xlsx"
            convert_copy(path, converted)
            yield converted


@contextmanager
def open_excel(path, **options):
    with readable_excel(path) as readable:
        book = load_workbook(readable, **options)
        try:
            yield book
        finally:
            book.close()


def save_excel(book, output):
    output = validate_excel(output, existing=False)
    if output.suffix.lower() in XML_FORMATS:
        book.template = output.suffix.lower() in {".xltx", ".xltm"}
        buffer = BytesIO()
        book.save(buffer)
        # New macro-capable files may have no VBA project. Their declared format
        # must still match the suffix, otherwise Excel rejects the workbook.
        content_type = {
            ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            ".xltx": "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
            ".xlsm": "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
            ".xltm": "application/vnd.ms-excel.template.macroEnabled.main+xml",
        }[output.suffix.lower()]
        with ZipFile(buffer) as source, ZipFile(output, "w", ZIP_DEFLATED) as target:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    root = ElementTree.fromstring(data)
                    for node in root:
                        if node.get("PartName") == "/xl/workbook.xml":
                            node.set("ContentType", content_type)
                    data = ElementTree.tostring(root, encoding="utf-8")
                target.writestr(item, data)
    else:
        with TemporaryDirectory(prefix="catie-save-") as directory:
            intermediate = Path(directory) / "export.xlsx"
            book.save(intermediate)
            convert_copy(intermediate, output)


def save_rule_changes(original, target, changes):
    """Edit only selected cells of native formats, preserving VBA and workbook features."""
    with TemporaryDirectory(prefix="catie-rules-") as directory:
        copy = Path(directory) / ("source" + original.suffix)
        saved = Path(directory) / ("confirmed" + original.suffix)
        shutil.copy2(original, copy)
        with office_book(copy) as book:
            for sheet, row, column, value in changes:
                book.Worksheets(sheet).Cells(row, column).Value = value
            book.CheckCompatibility = False
            book.SaveAs(str(saved.resolve()), FileFormat=FORMATS[original.suffix.lower()])
            del book
        shutil.copy2(saved, target)
