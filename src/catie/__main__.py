"""Independent checker command line interface."""

import argparse
from hashlib import sha256
from pathlib import Path
import sys
from tempfile import NamedTemporaryFile
from uuid import uuid4

from .adapters.word_reader import parse_document
from .adapters.get_reader import check_get_mapping
from .config import load_config
from .engines.checker import execute_checks
from .engines.tiein import execute_tiein
from .services.export import export_results
from .linker import link
from .studio import run_studio


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="catie")
    commands = parser.add_subparsers(dest="command", required=True)
    check = commands.add_parser("check", help="独立检查 Word 表格并导出 Excel")
    check.add_argument("--word", type=Path, required=True)
    check.add_argument("--config", type=Path, required=True)
    check.add_argument("--get", type=Path, help="可选 GET 工作簿，仅验证来源表格映射")
    check.add_argument("--out", type=Path, required=True)
    linker = commands.add_parser("link", help="用 Office COM 将 Excel 金额写入 Word 副本")
    linker.add_argument("--excel", type=Path, required=True)
    linker.add_argument("--word", type=Path, required=True)
    linker.add_argument("--config", type=Path, required=True)
    linker.add_argument("--out", type=Path, required=True)
    studio = commands.add_parser("studio", help="P1-1 TB、调整与审定数计算")
    studio.add_argument("--tb", type=Path, required=True)
    studio.add_argument("--adjustments", type=Path, required=True)
    studio.add_argument("--config", type=Path, required=True)
    studio.add_argument("--out", type=Path, required=True)
    studio.add_argument("--p12", action="store_true", help="启用附注、四表绑定计划及报告参数")
    studio.add_argument("--auxiliary", type=Path, help="辅助台账 .xlsx")
    args = parser.parse_args(argv)
    try:
        if args.command == "studio":
            inputs = (args.tb, args.adjustments, args.config)
            if any(path.suffix.lower() != ".xlsx" or not path.is_file() for path in inputs):
                raise ValueError("studio 输入须为现有 .xlsx 文件")
            if args.auxiliary and (not args.p12 or args.auxiliary.suffix.lower() != ".xlsx" or not args.auxiliary.is_file()):
                raise ValueError("辅助台账须与 --p12 一起提供现有 .xlsx 文件")
            output_root = args.out.resolve()
            if any(output_root == path.resolve() or output_root in path.resolve().parents for path in (*inputs, *((args.auxiliary,) if args.auxiliary else ()))):
                raise ValueError("输出目录不能是输入文件或其上级目录")
            destination = run_studio(args.tb, args.adjustments, args.config, args.out,
                                     p12=args.p12, auxiliary_path=args.auxiliary)
            print(destination)
            if args.p12:
                from openpyxl import load_workbook
                book = load_workbook(destination, read_only=True, data_only=True)
                try:
                    if any(row[2] not in {"READY", "N_A"} for row in list(book["P12Coverage"].values)[1:]):
                        return 1
                finally:
                    book.close()
            return 0
        if args.command == "link":
            if args.excel.suffix.lower() not in {".xls", ".xlsx", ".xlsm"} or args.word.suffix.lower() != ".docx" or args.config.suffix.lower() != ".xlsx":
                raise ValueError("link 输入类型须为 Excel、.docx 和配置 .xlsx")
            if not all(path.is_file() for path in (args.excel, args.word, args.config)):
                raise ValueError("输入文件不存在")
            output_root = args.out.resolve()
            if any(output_root == path.resolve() or output_root in path.resolve().parents for path in (args.excel, args.word, args.config)):
                raise ValueError("输出目录不能是输入文件或其上级目录")
            destination = output_root / uuid4().hex
            destination.mkdir(parents=True, exist_ok=False)
            draft = destination / "draft.docx"
            try:
                link(args.excel, args.word, args.config, draft)
            except Exception:
                draft.unlink(missing_ok=True)
                raise
            print(draft)
            return 0
        if args.word.suffix.lower() != ".docx" or args.config.suffix.lower() != ".xlsx":
            raise ValueError("输入类型须为 .docx 与 .xlsx")
        if not args.word.is_file() or not args.config.is_file():
            raise ValueError("输入文件不存在")
        if args.get is not None and (args.get.suffix.lower() != ".xlsx" or not args.get.is_file()):
            raise ValueError("GET 文件须为现有 .xlsx")
        output_root = args.out.resolve()
        if output_root in {args.word.resolve(), args.config.resolve(), args.get.resolve() if args.get else None}:
            raise ValueError("输出路径不能覆盖输入")
        config = load_config(args.config)
        snapshot = parse_document(args.word)
        results = execute_checks(snapshot, config) + execute_tiein(snapshot, config)
        if args.get:
            results += check_get_mapping(snapshot, args.get)
        run_id = uuid4().hex
        output = output_root / run_id
        output.mkdir(parents=True, exist_ok=False)
        destination = output / "checks.xlsx"
        with NamedTemporaryFile(suffix=".xlsx", dir=output, delete=False) as temp:
            temporary = Path(temp.name)
        try:
            export_results(temporary, snapshot, results, run_id, sha256(args.config.read_bytes()).hexdigest())
            temporary.replace(destination)
        finally:
            temporary.unlink(missing_ok=True)
        print(destination)
        return 0 if results and all(r.status in {"PASS", "N_A"} for r in results) else 1
    except (ValueError, OSError, KeyError, RuntimeError) as error:
        print(f"CATIE 错误: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
