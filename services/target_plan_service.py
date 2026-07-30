from dataclasses import asdict, dataclass
from typing import Any, Dict, Iterable, Optional

from services.text_match_service import normalize_text, split_name_suffix


@dataclass
class TargetField:
    key: str
    label: str
    field_type: str
    table: str
    order: int
    default_value: Any = None
    group_key: str = ""
    occurrence_index: int = 1
    source: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class TargetPlan:
    source: str
    main_fields: list[TargetField]
    sub_fields: list[TargetField]

    def to_dict(self) -> Dict[str, Any]:
        return {
            "source": self.source,
            "mainFields": [field.to_dict() for field in self.main_fields],
            "subFields": [field.to_dict() for field in self.sub_fields],
            "stats": {
                "mainFields": len(self.main_fields),
                "subFields": len(self.sub_fields),
                "mainGroups": len({field.group_key for field in self.main_fields if field.group_key}),
                "subGroups": len({field.group_key for field in self.sub_fields if field.group_key}),
            },
        }


def _field_group_key(key: str, label: str) -> str:
    label_key = normalize_text(label)
    if label_key:
        return label_key
    name_prefix, _ = split_name_suffix(key)
    return normalize_text(name_prefix or key)


def _assign_occurrence(fields: list[TargetField]) -> list[TargetField]:
    counters: dict[str, int] = {}
    for field in fields:
        group_key = field.group_key or _field_group_key(field.key, field.label)
        counters[group_key] = counters.get(group_key, 0) + 1
        field.group_key = group_key
        field.occurrence_index = counters[group_key]
    return fields


def build_schema_target_plan(mapping: Dict[str, Any]) -> TargetPlan:
    main_fields: list[TargetField] = []
    for index, field in enumerate(mapping.get("main_fields") or []):
        key = str(field.get("name") or "")
        if not key:
            continue
        label = str(field.get("label") or "")
        main_fields.append(TargetField(
            key=key,
            label=label,
            field_type=str(field.get("type") or "text"),
            table="main",
            order=index,
            group_key=_field_group_key(key, label),
            source="schema",
        ))

    sub_fields: list[TargetField] = []
    for index, field in enumerate(mapping.get("sub_fields") or []):
        key = str(field.get("name") or "")
        if not key:
            continue
        label = str(field.get("label") or "")
        sub_fields.append(TargetField(
            key=key,
            label=label,
            field_type=str(field.get("type") or "text"),
            table="sub",
            order=index,
            group_key=_field_group_key(key, label),
            source="schema",
        ))

    return TargetPlan(
        source="schema",
        main_fields=_assign_occurrence(main_fields),
        sub_fields=_assign_occurrence(sub_fields),
    )


def _hint_by_field(main_field_hints: Optional[Iterable[Dict[str, Any]]]) -> dict[str, Dict[str, Any]]:
    result: dict[str, Dict[str, Any]] = {}
    for hint in main_field_hints or []:
        if not isinstance(hint, dict):
            continue
        field = str(hint.get("field") or "")
        if field and field not in result:
            result[field] = hint
    return result


def build_param_target_plan(
    main_template: Dict[str, Any],
    sub_template: list[Dict[str, Any]],
    main_field_hints: Optional[list[Dict[str, Any]]] = None,
) -> TargetPlan:
    hints = _hint_by_field(main_field_hints)
    main_fields: list[TargetField] = []
    for index, (key, default_value) in enumerate(main_template.items()):
        hint = hints.get(str(key), {})
        label = str(hint.get("label") or "")
        field_type = str(hint.get("displayType") or "text").lower()
        main_fields.append(TargetField(
            key=str(key),
            label=label,
            field_type=field_type,
            table="main",
            order=index,
            default_value=default_value,
            group_key=_field_group_key(str(key), label),
            source="param",
        ))

    sub_keys: list[str] = []
    for row in sub_template:
        if not isinstance(row, dict):
            continue
        for key in row.keys():
            if key not in sub_keys:
                sub_keys.append(str(key))

    sub_fields = [
        TargetField(
            key=key,
            label="",
            field_type="text",
            table="sub",
            order=index,
            default_value=None,
            group_key=_field_group_key(key, ""),
            source="param",
        )
        for index, key in enumerate(sub_keys)
    ]

    return TargetPlan(
        source="param",
        main_fields=_assign_occurrence(main_fields),
        sub_fields=_assign_occurrence(sub_fields),
    )
