"""XLSX parsing: extraction, templates, dependencies, groups, scenarios, values."""

from __future__ import annotations

import json
from collections import defaultdict
from dataclasses import asdict, replace
from pathlib import Path

from modelsdk.models import ModelStructure, Reference, RowInfo, SheetStructure, SheetValues
from modelsdk.parser.dependencies import CellKey, build_dependency_indexes
from modelsdk.parser.extractor import WorkbookExtraction, extract_workbook
from modelsdk.parser.groups import GROUP_KEY_SEP, detect_logical_groups
from modelsdk.parser.scenarios import detect_scenario_selectors, row_uses_scenario_if
from modelsdk.parser.templates import column_letters_to_index, formula_to_template, row_template_consistency
from modelsdk.parser.values import extract_sheet_values as load_all_sheet_values


def _tuples_to_lists(obj: object) -> object:
    if isinstance(obj, tuple):
        return [_tuples_to_lists(x) for x in obj]
    if isinstance(obj, list):
        return [_tuples_to_lists(x) for x in obj]
    if isinstance(obj, dict):
        return {k: _tuples_to_lists(v) for k, v in obj.items()}
    return obj


def _verify_json_roundtrip(structure: ModelStructure) -> None:
    """``dataclasses.asdict`` → JSON must round-trip (keys become str in JSON)."""
    d = _tuples_to_lists(asdict(structure))
    payload = json.dumps(d, sort_keys=True)
    roundtripped = json.dumps(json.loads(payload), sort_keys=True)
    if roundtripped != payload:
        raise ValueError(
            "JSON round-trip failed: serialized output differs after re-parsing"
        )


def _resolve_reference_sheets(refs: list[Reference], sheet: str) -> list[Reference]:
    """Local refs use ``sheet=\"\"`` in templates; dependency grouping needs a sheet name."""
    return [replace(r, sheet=r.sheet or sheet) for r in refs]


def _formulas_flat(ex: WorkbookExtraction) -> dict[tuple[str, int, int], str]:
    out: dict[tuple[str, int, int], str] = {}
    for sheet, cells in ex.formulas.items():
        for (r, c), f in cells.items():
            out[(sheet, r, c)] = f
    return out


def parse(filepath: str) -> ModelStructure:
    """Run extractor → templates → dependencies → groups → scenarios → :class:`ModelStructure`."""
    path = Path(filepath)
    ex = extract_workbook(path)
    flat = _formulas_flat(ex)

    by_sr: dict[tuple[str, int], dict[int, str]] = defaultdict(dict)
    for (sheet, row, col), formula in flat.items():
        by_sr[(sheet, row)][col] = formula

    references_by_row: dict[CellKey, list[Reference]] = {}
    row_infos: dict[tuple[str, int], RowInfo] = {}

    for (sheet, row), cols in sorted(by_sr.items()):
        merged_refs: list[Reference] = []
        for c in sorted(cols):
            _, refs = formula_to_template(cols[c], c)
            merged_refs.extend(_resolve_reference_sheets(refs, sheet))
        references_by_row[(sheet, row)] = merged_refs

        canonical, consistent, breaks, _ = row_template_consistency(cols)
        label = ex.labels.get(sheet, {}).get(row, "")
        has_sc = any(row_uses_scenario_if(cols[c]) for c in cols)
        col_range = (min(cols), max(cols))

        row_infos[(sheet, row)] = RowInfo(
            row_number=row,
            label=label,
            parent_label=None,  # TODO: detect parent labels from formatting
            logical_groups=[],
            formula_template=canonical,
            references=merged_refs,
            has_scenario_switch=has_sc,
            col_range=col_range,
            formula_consistent=consistent,
            consistency_breaks=breaks,
        )

    forward, _reverse = build_dependency_indexes(references_by_row)
    logical_groups = detect_logical_groups(forward)

    for gkey, members in logical_groups.items():
        for s, r in members:
            ri = row_infos.get((s, r))
            if ri is not None and gkey not in ri.logical_groups:
                ri.logical_groups.append(gkey)

    sheet_names = list(ex.formulas.keys())
    sheets_out: dict[str, SheetStructure] = {}
    for sheet_name in sheet_names:
        rows_dict: dict[int, RowInfo] = {}
        for (s, r), ri in row_infos.items():
            if s == sheet_name:
                rows_dict[r] = ri
        sheets_out[sheet_name] = SheetStructure(name=sheet_name, rows=rows_dict)

    header_source = ex.period_headers.get("Data") or next(iter(ex.period_headers.values()), {})
    col_mapping = dict(header_source)
    period_count = len(col_mapping)

    scenario_selectors = detect_scenario_selectors(flat)

    model = ModelStructure(
        model_id=path.stem,
        sheets=sheets_out,
        scenario_selectors=scenario_selectors,
        period_count=period_count,
        col_mapping=col_mapping,
        logical_groups=logical_groups,
        analyst_groups={},
    )
    _verify_json_roundtrip(model)
    return model


def parse_values(filepath: str) -> dict[str, SheetValues]:
    """Extract cached cell values for every sheet (``data_only`` load)."""
    return load_all_sheet_values(filepath)


__all__ = [
    "GROUP_KEY_SEP",
    "WorkbookExtraction",
    "build_dependency_indexes",
    "column_letters_to_index",
    "detect_logical_groups",
    "extract_workbook",
    "formula_to_template",
    "parse",
    "parse_values",
]
