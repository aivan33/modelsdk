"""Auto-detect logical groups from the dependency forward index."""

from __future__ import annotations

from modelsdk.models import Reference
from modelsdk.parser.dependencies import CellKey, reference_targets

GROUP_KEY_SEP = ":"


def _group_key(sheet: str, row: int) -> str:
    return f"{sheet}{GROUP_KEY_SEP}{row}"


def detect_logical_groups(
    forward_index: dict[CellKey, list[Reference]],
) -> dict[str, list[tuple[str, int]]]:
    """
    Map group key (``SheetName:row``) to rows that reference that target via a
    non-absolute column reference. A source row may appear in multiple groups.
    """
    groups: dict[str, list[tuple[str, int]]] = {}

    for (sheet, row), refs in forward_index.items():
        source = (sheet, row)
        for ref in refs:
            if ref.col_pattern == "absolute":
                continue
            for target_sheet, target_row in reference_targets(ref):
                key = _group_key(target_sheet, target_row)
                if key not in groups:
                    groups[key] = []
                groups[key].append(source)

    for key, members in list(groups.items()):
        seen: set[tuple[str, int]] = set()
        deduped: list[tuple[str, int]] = []
        for m in members:
            if m not in seen:
                seen.add(m)
                deduped.append(m)
        groups[key] = deduped

    return groups
