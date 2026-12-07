"""Typed snapshots and check outcomes."""

from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path


@dataclass(frozen=True)
class CellSnapshot:
    row: int
    col: int
    text: str
    xml_id: str
    merged: bool = False
    amount: Decimal | None = None


@dataclass(frozen=True)
class TableSnapshot:
    index: int
    heading: str
    rows: tuple[tuple[CellSnapshot | None, ...], ...]
    heading_path: tuple[str, ...] = ()


@dataclass(frozen=True)
class DocumentSnapshot:
    path: Path
    sha256: str
    tables: tuple[TableSnapshot, ...]
    unsupported: tuple[str, ...] = ()
    paragraphs: tuple[str, ...] = ()


@dataclass(frozen=True)
class CheckResult:
    rule_id: str
    category: str
    status: str
    table_id: str
    table_index: int
    row: int | None = None
    col: int | None = None
    left: Decimal | None = None
    right: Decimal | None = None
    difference: Decimal | None = None
    tolerance: Decimal | None = None
    reason: str = ""
    coordinates: tuple[str, ...] = ()
    severity: str = ""
    unit: str = ""
    period: str = ""


@dataclass(frozen=True)
class WordFactBinding:
    binding_id: str
    fact_code: str
    document: str
    heading: str
    row_label: str
    column_label: str
    expected_label: str
    required: bool
    scope: str = ""
    period: str = ""
    unit: str = ""


@dataclass(frozen=True)
class ExpressionRule:
    rule_id: str
    category: str
    left_expr: str
    right_expr: str
    tolerance: Decimal
    unit: str
    severity: str
    enabled: bool = True


@dataclass(frozen=True)
class TableRule:
    table_id: str
    heading: str
    header_signature: tuple[str, ...]
    detail_rows: tuple[str, ...]
    total_row: str
    amount_columns: tuple[str, ...]
    blank_policy: str
    horizontal_rules: tuple[tuple[str, tuple[tuple[int, str], ...]], ...] = ()


@dataclass(frozen=True)
class CheckConfig:
    tables: tuple[TableRule, ...]
    tolerance: Decimal = Decimal("0.01")
    project: dict[str, str] = field(default_factory=dict)
    word_bindings: tuple[WordFactBinding, ...] = ()
    check_rules: tuple[ExpressionRule, ...] = ()
