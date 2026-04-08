"""Tests for dependency forward/reverse indexes."""

from __future__ import annotations

from modelsdk.models import Reference
from modelsdk.parser.dependencies import build_dependency_indexes, reference_targets


def _ref(
    sheet: str,
    row: int,
    *,
    col_pattern: str = "relative",
    offset: int | None = None,
    is_range: bool = False,
    range_end_row: int | None = None,
) -> Reference:
    return Reference(
        sheet=sheet,
        row=row,
        col_pattern=col_pattern,
        offset=offset,
        is_range=is_range,
        range_end_row=range_end_row,
    )


def test_forward_index_matches_input() -> None:
    by_row = {
        ("Pro_Forma", 675): [_ref("Revenue_Inputs", 53)],
        ("Pro_Forma", 732): [_ref("Revenue_Inputs", 53)],
    }
    forward, _reverse = build_dependency_indexes(by_row)
    assert forward == {
        ("Pro_Forma", 675): [_ref("Revenue_Inputs", 53)],
        ("Pro_Forma", 732): [_ref("Revenue_Inputs", 53)],
    }


def test_reverse_index_single_target() -> None:
    by_row = {
        ("Pro_Forma", 675): [_ref("Revenue_Inputs", 53)],
        ("Pro_Forma", 732): [_ref("Revenue_Inputs", 53)],
    }
    _forward, reverse = build_dependency_indexes(by_row)
    assert reverse[("Revenue_Inputs", 53)] == [("Pro_Forma", 675), ("Pro_Forma", 732)]


def test_reverse_index_dedupes_duplicate_refs() -> None:
    r = _ref("Revenue_Inputs", 53)
    by_row = {("Pro_Forma", 100): [r, r]}
    _f, reverse = build_dependency_indexes(by_row)
    assert reverse[("Revenue_Inputs", 53)] == [("Pro_Forma", 100)]


def test_range_ref_expands_reverse_targets() -> None:
    by_row = {
        ("SheetA", 1): [
            _ref("Data", 10, is_range=True, range_end_row=12),
        ],
    }
    _f, reverse = build_dependency_indexes(by_row)
    assert reverse[("Data", 10)] == [("SheetA", 1)]
    assert reverse[("Data", 11)] == [("SheetA", 1)]
    assert reverse[("Data", 12)] == [("SheetA", 1)]


def test_reference_targets_single_cell() -> None:
    r = _ref("X", 5)
    assert reference_targets(r) == [("X", 5)]


def test_reference_targets_range() -> None:
    r = _ref("X", 5, is_range=True, range_end_row=7)
    assert reference_targets(r) == [("X", 5), ("X", 6), ("X", 7)]
