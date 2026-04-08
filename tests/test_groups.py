"""Tests for logical group detection from the forward index."""

from __future__ import annotations

from modelsdk.models import Reference
from modelsdk.parser.dependencies import build_dependency_indexes
from modelsdk.parser.groups import detect_logical_groups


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


def test_rows_sharing_target_form_one_group() -> None:
    forward = {
        ("Pro_Forma", 675): [_ref("Revenue_Inputs", 53)],
        ("Pro_Forma", 732): [_ref("Revenue_Inputs", 53)],
    }
    groups = detect_logical_groups(forward)
    assert groups["Revenue_Inputs:53"] == [("Pro_Forma", 675), ("Pro_Forma", 732)]


def test_absolute_refs_excluded_from_groups() -> None:
    forward = {
        ("Pro_Forma", 1): [_ref("Inputs", 10, col_pattern="absolute")],
        ("Pro_Forma", 2): [_ref("Inputs", 10, col_pattern="relative")],
    }
    groups = detect_logical_groups(forward)
    assert "Inputs:10" in groups
    assert groups["Inputs:10"] == [("Pro_Forma", 2)]


def test_row_in_multiple_groups() -> None:
    forward = {
        ("Pro_Forma", 100): [
            _ref("Revenue_Inputs", 53),
            _ref("Cost_Inputs", 159),
        ],
    }
    groups = detect_logical_groups(forward)
    assert groups["Revenue_Inputs:53"] == [("Pro_Forma", 100)]
    assert groups["Cost_Inputs:159"] == [("Pro_Forma", 100)]


def test_dedupes_same_group_membership() -> None:
    r = _ref("Revenue_Inputs", 53)
    forward = {("Pro_Forma", 1): [r, r]}
    groups = detect_logical_groups(forward)
    assert groups["Revenue_Inputs:53"] == [("Pro_Forma", 1)]


def test_range_creates_per_row_group_keys() -> None:
    forward = {
        ("PF", 1): [_ref("RI", 5, is_range=True, range_end_row=6)],
    }
    groups = detect_logical_groups(forward)
    assert groups["RI:5"] == [("PF", 1)]
    assert groups["RI:6"] == [("PF", 1)]


def test_matches_dependency_pipeline() -> None:
    by_row = {
        ("Pro_Forma", 675): [_ref("Revenue_Inputs", 53)],
        ("Pro_Forma", 732): [_ref("Revenue_Inputs", 53)],
    }
    forward, _rev = build_dependency_indexes(by_row)
    groups = detect_logical_groups(forward)
    assert groups["Revenue_Inputs:53"] == [("Pro_Forma", 675), ("Pro_Forma", 732)]
