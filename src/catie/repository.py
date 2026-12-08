"""Immutable SQLite archive and scoped version differences for Studio runs."""

from dataclasses import dataclass
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
import json
from pathlib import Path
import sqlite3

from openpyxl import load_workbook


SCHEMA_VERSION = 1


@dataclass(frozen=True)
class Difference:
    kind: str
    key: str
    before: Decimal | None
    after: Decimal | None
    change: Decimal | None


def _connect(path: Path) -> sqlite3.Connection:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(path)
    connection.execute("PRAGMA foreign_keys=ON")
    connection.execute("PRAGMA journal_mode=WAL")
    with connection:
        connection.executescript("""
        CREATE TABLE IF NOT EXISTS projects (
            project_id TEXT PRIMARY KEY
        );
        CREATE TABLE IF NOT EXISTS runs (
            run_id TEXT PRIMARY KEY,
            project_id TEXT NOT NULL REFERENCES projects(project_id),
            entity_id TEXT NOT NULL,
            scope TEXT NOT NULL,
            period_id TEXT NOT NULL,
            created_utc TEXT NOT NULL,
            workbook_path TEXT NOT NULL,
            tb_sha256 TEXT NOT NULL,
            adjustments_sha256 TEXT NOT NULL,
            config_sha256 TEXT NOT NULL,
            coverage_json TEXT NOT NULL
        );
        CREATE INDEX IF NOT EXISTS runs_project_context ON runs(project_id, entity_id, scope, period_id);
        CREATE TABLE IF NOT EXISTS amounts (
            run_id TEXT NOT NULL REFERENCES runs(run_id),
            kind TEXT NOT NULL CHECK(kind IN ('fact','balance','note')),
            item_key TEXT NOT NULL,
            amount_text TEXT NOT NULL,
            sources_json TEXT NOT NULL,
            PRIMARY KEY(run_id, kind, item_key)
        );
        """)
        current = connection.execute("PRAGMA user_version").fetchone()[0]
        if current not in (0, SCHEMA_VERSION):
            raise ValueError(f"数据库版本 {current} 不受支持")
        connection.execute(f"PRAGMA user_version={SCHEMA_VERSION}")
    return connection


def _decimal(raw: object, location: str) -> str:
    if raw is None or str(raw).strip() == "":
        raise ValueError(f"{location}: 金额缺失")
    try:
        number = Decimal(str(raw))
    except InvalidOperation as error:
        raise ValueError(f"{location}: 金额无效") from error
    if not number.is_finite():
        raise ValueError(f"{location}: 金额无效")
    return str(number)


def _rows(book, name: str):
    if name not in book:
        raise ValueError(f"缺少工作表 {name}")
    iterator = book[name].iter_rows(values_only=True)
    headers = tuple(str(value or "").strip() for value in next(iterator, ()))
    if len(headers) != len(set(headers)):
        raise ValueError(f"{name}: 表头重复")
    for number, row in enumerate(iterator, 2):
        if any(value is not None for value in row):
            yield number, dict(zip(headers, row))


def archive_run(database: Path, workbook: Path) -> str:
    """Validate a Studio workbook and insert one complete, immutable run."""
    workbook = Path(workbook).resolve()
    book = load_workbook(workbook, read_only=True, data_only=True)
    try:
        info = {str(row[0]): str(row[1]) for row in book["RunInfo"].iter_rows(values_only=True) if row[0] is not None}
        required = ("run_id", "project_id", "entity_id", "scope", "period_id", "tb_sha256",
                    "adjustments_sha256", "config_sha256")
        if any(not info.get(key) for key in required):
            raise ValueError("RunInfo: 缺少必需运行标识或哈希")
        context = tuple(info[key] for key in ("run_id", "project_id", "entity_id", "scope", "period_id"))
        amounts = []
        for no, row in _rows(book, "StatementFacts"):
            if tuple(str(row.get(key) or "") for key in ("run_id", "project_id", "entity_id", "scope", "period_id")) != context:
                raise ValueError(f"StatementFacts!{no}: 项目上下文不一致")
            key = str(row.get("item_code") or "").strip()
            if not key:
                raise ValueError(f"StatementFacts!{no}: 项目代码缺失")
            amounts.append(("fact", key, _decimal(row.get("amount_cny"), f"StatementFacts!{no}"),
                            json.dumps(str(row.get("source_ids") or "").split(";"), ensure_ascii=False)))
        for no, row in _rows(book, "AuditedBalances"):
            if tuple(str(row.get(key) or "") for key in ("run_id", "project_id", "entity_id", "scope", "period_id")) != context:
                raise ValueError(f"AuditedBalances!{no}: 项目上下文不一致")
            key = f"{row.get('account_code')}/{row.get('dimension_id') or ''}"
            amounts.append(("balance", key, _decimal(row.get("closing_audited"), f"AuditedBalances!{no}"),
                            json.dumps(str(row.get("source_ids") or "").split(";"), ensure_ascii=False)))
        if "NoteRows" in book:
            for no, row in _rows(book, "NoteRows"):
                if row.get("status") != "READY":
                    continue
                key = ":".join(str(row.get(column) or "") for column in ("note_code", "row_code", "column_code"))
                amounts.append(("note", key, _decimal(row.get("amount_cny"), f"NoteRows!{no}"),
                                json.dumps(str(row.get("source_ids") or "").split(";"), ensure_ascii=False)))
        coverage = list(_rows(book, "P12Coverage")) if "P12Coverage" in book else []
        coverage_json = json.dumps([row for _, row in coverage], ensure_ascii=False)
        connection = _connect(database)
        try:
            with connection:
                connection.execute("INSERT OR IGNORE INTO projects(project_id) VALUES (?)", (info["project_id"],))
                connection.execute("""INSERT INTO runs VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                                   (info["run_id"], info["project_id"], info["entity_id"], info["scope"],
                                    info["period_id"], datetime.now(timezone.utc).isoformat(), str(workbook),
                                    info["tb_sha256"], info["adjustments_sha256"], info["config_sha256"], coverage_json))
                connection.executemany("INSERT INTO amounts VALUES (?,?,?,?,?)",
                                       [(info["run_id"], *row) for row in amounts])
            return info["run_id"]
        finally:
            connection.close()
    finally:
        book.close()


def list_runs(database: Path, project_id: str):
    connection = _connect(database)
    try:
        return connection.execute("""SELECT run_id,entity_id,scope,period_id,created_utc
                                     FROM runs WHERE project_id=? ORDER BY created_utc,run_id""",
                                  (project_id,)).fetchall()
    finally:
        connection.close()


def compare_runs(database: Path, project_id: str, before_id: str, after_id: str) -> tuple[Difference, ...]:
    connection = _connect(database)
    try:
        first = connection.execute("SELECT project_id,entity_id,scope,period_id FROM runs WHERE run_id=?", (before_id,)).fetchone()
        second = connection.execute("SELECT project_id,entity_id,scope,period_id FROM runs WHERE run_id=?", (after_id,)).fetchone()
        if first is None or second is None or first != second or first[0] != project_id:
            raise ValueError("版本比较仅允许同一项目、主体、范围和期间")
        def read(run_id):
            return {(kind, key): Decimal(amount) for kind, key, amount in connection.execute(
                "SELECT kind,item_key,amount_text FROM amounts WHERE run_id=?", (run_id,))}
        before, after = read(before_id), read(after_id)
        return tuple(Difference(kind, key, before.get((kind, key)), after.get((kind, key)),
                                after[(kind, key)] - before[(kind, key)] if (kind, key) in before and (kind, key) in after else None)
                     for kind, key in sorted(before.keys() | after.keys())
                     if (kind, key) not in before or (kind, key) not in after or before[(kind, key)] != after[(kind, key)])
    finally:
        connection.close()
