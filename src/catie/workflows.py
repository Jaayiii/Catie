"""Independent Checker and Linker workflows shared by CLI and desktop UI."""

from hashlib import sha256
from pathlib import Path
from tempfile import NamedTemporaryFile
from uuid import uuid4

from .adapters.get_reader import check_get_mapping
from .adapters.word_reader import parse_document
from .config import load_config
from .engines.checker import execute_checks
from .engines.excel_tiein import check_excel_sources
from .engines.tiein import execute_tiein
from .linker import link
from .services.export import export_results


def run_checker(word: Path, config_path: Path, out: Path, *, get_path: Path | None = None,
                report_excel: Path | None = None, notes_excel: Path | None = None) -> tuple[Path, int]:
    if word.suffix.lower() != ".docx" or config_path.suffix.lower() != ".xlsx":
        raise ValueError("Checker 输入须为 .docx 和配置 .xlsx")
    sources = {"REPORT": report_excel, "NOTES": notes_excel}
    inputs = (word, config_path, *(path for path in (get_path, report_excel, notes_excel) if path))
    if any(not path.is_file() for path in inputs):
        raise ValueError("Checker 输入文件不存在")
    if any(path.suffix.lower() != ".xlsx" for path in inputs[2:]):
        raise ValueError("Checker 附加 Excel 文件须为 .xlsx")
    output_root = out.resolve()
    if any(output_root == path.resolve() or output_root in path.resolve().parents for path in inputs):
        raise ValueError("输出目录不能覆盖输入")
    config = load_config(config_path)
    snapshot = parse_document(word)
    results = execute_checks(snapshot, config) + execute_tiein(snapshot, config)
    if get_path:
        results += check_get_mapping(snapshot, get_path)
    present = {kind: path for kind, path in sources.items() if path is not None}
    if present:
        results += check_excel_sources(snapshot, config, config_path, present)
    destination = output_root / uuid4().hex
    destination.mkdir(parents=True, exist_ok=False)
    target = destination / "checks.xlsx"
    with NamedTemporaryFile(suffix=".xlsx", dir=destination, delete=False) as handle:
        temporary = Path(handle.name)
    try:
        export_results(temporary, snapshot, results, destination.name, sha256(config_path.read_bytes()).hexdigest())
        temporary.replace(target)
    finally:
        temporary.unlink(missing_ok=True)
    return target, 0 if results and all(result.status in {"PASS", "N_A"} for result in results) else 1


def run_linker(excel: Path, word: Path, config: Path, out: Path,
               statement_template: Path | None = None) -> Path:
    if excel.suffix.lower() not in {".xls", ".xlsx", ".xlsm"} or word.suffix.lower() != ".docx" or config.suffix.lower() != ".xlsx":
        raise ValueError("Linker 输入类型须为 Excel、.docx 和配置 .xlsx")
    if statement_template and statement_template.suffix.lower() != ".xlsx":
        raise ValueError("财务报表模板须为 .xlsx")
    inputs = (excel, word, config, *((statement_template,) if statement_template else ()))
    if any(not path.is_file() for path in inputs):
        raise ValueError("Linker 输入文件不存在")
    output_root = out.resolve()
    if any(output_root == path.resolve() or output_root in path.resolve().parents for path in inputs):
        raise ValueError("输出目录不能覆盖输入")
    destination = output_root / uuid4().hex
    destination.mkdir(parents=True, exist_ok=False)
    draft = destination / "draft.docx"
    try:
        link(excel, word, config, draft, statement_template)
    except Exception:
        draft.unlink(missing_ok=True)
        (destination / "statements.xlsx").unlink(missing_ok=True)
        raise
    return draft
