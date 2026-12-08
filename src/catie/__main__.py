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
from .repository import archive_run, compare_runs
from .workflows import run_checker, run_linker


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="catie")
    commands = parser.add_subparsers(dest="command", required=True)
    check = commands.add_parser("check", help="独立检查 Word 表格并导出 Excel")
    check.add_argument("--word", type=Path, required=True)
    check.add_argument("--config", type=Path, required=True)
    check.add_argument("--get", type=Path, help="可选 GET 工作簿，仅验证来源表格映射")
    check.add_argument("--excel", type=Path, help="可选已完成财务报表 Excel")
    check.add_argument("--notes", type=Path, help="可选已完成附注 Excel")
    check.add_argument("--out", type=Path, required=True)
    linker = commands.add_parser("link", help="用 Office COM 将 Excel 金额写入 Word 副本")
    linker.add_argument("--excel", type=Path, required=True)
    linker.add_argument("--word", type=Path, required=True)
    linker.add_argument("--config", type=Path, required=True)
    linker.add_argument("--statement-template", type=Path, help="可选四表 Excel 模板")
    linker.add_argument("--out", type=Path, required=True)
    studio = commands.add_parser("studio", help="P1-1 TB、调整与审定数计算")
    studio.add_argument("--tb", type=Path, required=True)
    studio.add_argument("--adjustments", type=Path, required=True)
    studio.add_argument("--config", type=Path, required=True)
    studio.add_argument("--out", type=Path, required=True)
    studio.add_argument("--p12", action="store_true", help="启用附注、四表绑定计划及报告参数")
    studio.add_argument("--auxiliary", type=Path, help="辅助台账 .xlsx")
    studio.add_argument("--statement-template", type=Path, help="四表 Excel 模板 .xlsx，另存为副本")
    studio.add_argument("--db", type=Path, help="同时归档到 SQLite 数据库")
    archive = commands.add_parser("archive", help="归档已生成的 Studio 工作簿")
    archive.add_argument("--workbook", type=Path, required=True)
    archive.add_argument("--db", type=Path, required=True)
    diff = commands.add_parser("diff", help="比较同一项目的两次 Studio 运行")
    diff.add_argument("--db", type=Path, required=True)
    diff.add_argument("--project", required=True)
    diff.add_argument("--before", required=True)
    diff.add_argument("--after", required=True)
    args = parser.parse_args(argv)
    try:
        if args.command == "archive":
            if args.workbook.suffix.lower() != ".xlsx" or not args.workbook.is_file():
                raise ValueError("归档文件须为现有 Studio .xlsx")
            print(archive_run(args.db, args.workbook))
            return 0
        if args.command == "diff":
            for change in compare_runs(args.db, args.project, args.before, args.after):
                print(f"{change.kind}\t{change.key}\t{change.before}\t{change.after}\t{change.change}")
            return 0
        if args.command == "studio":
            inputs = (args.tb, args.adjustments, args.config)
            if any(path.suffix.lower() != ".xlsx" or not path.is_file() for path in inputs):
                raise ValueError("studio 输入须为现有 .xlsx 文件")
            if args.auxiliary and (not args.p12 or args.auxiliary.suffix.lower() != ".xlsx" or not args.auxiliary.is_file()):
                raise ValueError("辅助台账须与 --p12 一起提供现有 .xlsx 文件")
            if args.statement_template and (not args.p12 or args.statement_template.suffix.lower() != ".xlsx" or not args.statement_template.is_file()):
                raise ValueError("四表模板须与 --p12 一起提供现有 .xlsx 文件")
            output_root = args.out.resolve()
            extra_inputs = tuple(path for path in (args.auxiliary, args.statement_template) if path)
            if any(output_root == path.resolve() or output_root in path.resolve().parents for path in (*inputs, *extra_inputs)):
                raise ValueError("输出目录不能是输入文件或其上级目录")
            destination = run_studio(args.tb, args.adjustments, args.config, args.out,
                                     p12=args.p12, auxiliary_path=args.auxiliary,
                                     statement_template=args.statement_template)
            if args.db:
                archive_run(args.db, destination)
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
            print(run_linker(args.excel, args.word, args.config, args.out, args.statement_template))
            return 0
        destination, code = run_checker(args.word, args.config, args.out, get_path=args.get,
                                        report_excel=args.excel, notes_excel=args.notes)
        print(destination)
        return code
    except (ValueError, OSError, KeyError, RuntimeError) as error:
        print(f"CATIE 错误: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
