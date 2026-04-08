"""End-to-end parse pipeline on the shared sample fixture."""

from __future__ import annotations

from pathlib import Path

from modelsdk.parser import parse, parse_values

FIXTURE = Path(__file__).resolve().parent / "fixtures" / "sample_model.xlsx"


def test_parse_logical_groups_scenarios_and_templates() -> None:
    ms = parse(str(FIXTURE))
    assert ms.model_id == "sample_model"
    assert ms.scenario_selectors == []

    assert "Data:2" in ms.logical_groups
    assert ("Data", 16) in ms.logical_groups["Data:2"]

    row14 = ms.sheets["Data"].rows[14]
    assert row14.formula_template == "=SUM({col}10:{col}13)"
    assert row14.formula_consistent is True

    row16 = ms.sheets["Data"].rows[16]
    assert "Other!{col-6}1" in row16.formula_template
    assert "Data!{col-5}2" in row16.formula_template


def test_parse_values_all_sheets() -> None:
    by_sheet = parse_values(str(FIXTURE))
    assert "HR" in by_sheet
    assert by_sheet["HR"].labels.get(2) == "CoS"
    assert "IS_Monthly" in by_sheet
