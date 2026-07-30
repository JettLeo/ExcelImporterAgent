from copy import deepcopy
from typing import Any, Dict, Optional
from uuid import uuid4


def to_int(value: Any) -> Optional[int]:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, str) and value.strip().lstrip("-").isdigit():
        return int(value.strip())
    return None


def is_inserted_sub_row(row: Dict[str, Any]) -> bool:
    abs_row = to_int(row.get("absRow"))
    children_index = to_int(row.get("childrenIndex"))
    return (abs_row is not None and abs_row < 0) or (children_index is not None and children_index > 0)


def same_parent_hint(row: Dict[str, Any], parent: Dict[str, Any]) -> bool:
    for key in ("aSelfId", "checkList", "ownCheckList", "sortList"):
        if row.get(key) not in (None, "") and row.get(key) == parent.get(key):
            return True
    return False


def normalize_schema_less_sub_rows(rows: list[Dict[str, Any]]) -> list[Dict[str, Any]]:
    normalized: list[Dict[str, Any]] = []
    parent_rows: list[Dict[str, Any]] = []
    child_counts_by_parent_abs: Dict[int, int] = {}
    current_parent: Optional[Dict[str, Any]] = None

    for row in rows:
        row = deepcopy(row)
        if not row.get("key"):
            row["key"] = str(uuid4())

        if not is_inserted_sub_row(row):
            abs_row = to_int(row.get("absRow"))
            if abs_row is None or abs_row <= 0:
                abs_row = len(parent_rows) + 1
            row["absRow"] = abs_row
            row["childrenIndex"] = 0
            current_parent = row
            parent_rows.append(row)
            child_counts_by_parent_abs.setdefault(abs_row, 0)
            normalized.append(row)
            continue

        parent = None
        for candidate in reversed(parent_rows):
            if same_parent_hint(row, candidate):
                parent = candidate
                break
        if parent is None:
            parent = current_parent

        parent_abs = to_int(parent.get("absRow")) if parent else None
        if parent_abs is None or parent_abs <= 0:
            parent_abs = len(parent_rows) or 1

        child_counts_by_parent_abs[parent_abs] = child_counts_by_parent_abs.get(parent_abs, 0) + 1
        row["absRow"] = -parent_abs
        row["childrenIndex"] = child_counts_by_parent_abs[parent_abs]
        normalized.append(row)

    return normalized
