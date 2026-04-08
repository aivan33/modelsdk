"""Core dataclasses for parser output, findings, and sheet values."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass
class Reference:
    sheet: str
    row: int
    col_pattern: str  # Literal["relative", "absolute"]
    offset: int | None  # only for relative refs
    is_range: bool
    range_end_row: int | None


@dataclass
class RowInfo:
    row_number: int
    label: str
    parent_label: str | None  # bold parent row text, for display/LLM context only
    logical_groups: list[str]  # e.g. ["RI:53", "Inputs:159"]
    formula_template: str
    references: list[Reference]
    has_scenario_switch: bool
    col_range: tuple[int, int]
    formula_consistent: bool
    consistency_breaks: list[int]


@dataclass
class SheetStructure:
    name: str
    rows: dict[int, RowInfo]


@dataclass
class ModelStructure:
    model_id: str
    sheets: dict[str, SheetStructure]
    scenario_selectors: list[str]
    period_count: int
    # NOTE: JSON keys become strings; int keys must be restored when deserializing from cache.
    col_mapping: dict[int, str]  # col index → date header
    logical_groups: dict[str, list[tuple[str, int]]]  # group_key → [(sheet, row)]
    analyst_groups: dict[str, list[tuple[str, int]]]  # loaded from groups.json if exists


@dataclass
class Finding:
    rule: str
    sheet: str
    row: int
    col: int | None  # None if row-level finding
    expected: str
    actual: str
    severity: str  # "high" | "medium" | "low"
    message: str


@dataclass
class SheetValues:
    name: str
    labels: dict[int, str]  # row → label text
    values: dict[int, dict[int, float | str | None]]  # row → {col → value}
    period_headers: dict[int, str]  # col → date/period header
