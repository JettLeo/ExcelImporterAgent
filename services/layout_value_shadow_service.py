import re
from typing import Any, Dict, Optional

from services.excel_layout_service import (
    CellBlock,
    LayoutIndex,
    find_block_by_range,
    find_sheet_layout,
    ranges_overlap,
    region_for_block,
    sheet_row_blocks,
)
from services.target_plan_service import TargetField, TargetPlan
from services.text_match_service import normalize_text


LOCAL_VALUE_BINDING_TYPES = {"key_value", "long_text"}


def _target_field_by_key(target_plan: TargetPlan) -> dict[str, TargetField]:
    return {
        field.key: field
        for field in target_plan.main_fields + target_plan.sub_fields
    }


def _binding_is_extractable(binding: Dict[str, Any]) -> bool:
    label = str(binding.get("label") or "")
    normalized_label = normalize_text(label)
    if "${" in label or len(normalized_label) < 2 or normalized_label.isdigit():
        return False
    return (
        binding.get("binding_type") in LOCAL_VALUE_BINDING_TYPES
        and float(binding.get("confidence") or 0) >= 0.85
    )


def _cell_value_from_binding(binding: Dict[str, Any]) -> tuple[Any, Optional[str]]:
    return binding.get("value_preview"), binding.get("value_range")


def _matrix_value_from_binding(
    layout_index: LayoutIndex,
    binding: Dict[str, Any],
    field: TargetField,
) -> tuple[Any, Optional[str]]:
    label_block = find_block_by_range(
        layout_index,
        binding.get("sheet_name"),
        binding.get("label_range"),
    )
    if label_block is None:
        return None, None

    region = region_for_block(layout_index, label_block)
    if region is None or region.region_type != "matrix_region":
        return None, None

    sheet_layout = find_sheet_layout(layout_index, label_block.sheet_name)
    if sheet_layout is None:
        return None, None

    header_row = int(region.metadata.get("headerRow") or label_block.start_row)
    target_row = header_row + max(field.occurrence_index, 1)
    if target_row > region.max_row:
        return None, None

    fallback_range = None
    for block in sheet_row_blocks(sheet_layout, target_row):
        if not ranges_overlap(block.start_col, block.end_col, label_block.start_col, label_block.end_col):
            continue
        if block.start_row <= header_row <= block.end_row:
            continue
        fallback_range = fallback_range or block.range_ref
        if not block.is_empty:
            return block.text, block.range_ref
    return None, fallback_range


def _looks_like_empty_form_label(value: Any) -> bool:
    """Reject empty signature/title slots such as '承包人试验员：' or '日期：'."""
    text = str(value or "").strip()
    if not text:
        return False
    if text.endswith(":") or text.endswith("："):
        return True
    value_norm = normalize_text(text)
    if not value_norm:
        return False
    # Pure role titles used as blank fill-in labels, not person names.
    if re.search(r"(技术员|试验员|工程师|负责人|质检员|监理员)$", value_norm) and len(value_norm) <= 12:
        return True
    if value_norm in {"日期", "时间", "签名", "签字"}:
        return True
    return False


def _value_looks_like_label(
    value: Any,
    binding: Dict[str, Any],
    known_label_norms: set[str] | None = None,
) -> bool:
    if value in (None, ""):
        return False
    if _looks_like_empty_form_label(value):
        return True
    value_norm = normalize_text(value)
    label_norm = normalize_text(binding.get("label"))
    if not value_norm:
        return False
    if label_norm and value_norm == label_norm:
        return True
    for known in known_label_norms or set():
        if not known:
            continue
        if value_norm == known:
            return True
        if len(known) >= 3 and (value_norm in known or known in value_norm):
            # Avoid treating long company/unit names as labels.
            if len(value_norm) > 14 and len(known) < len(value_norm):
                continue
            return True
    return False


def _value_incompatible_with_field(value: Any, field: TargetField) -> bool:
    if value in (None, ""):
        return False
    field_type = str(field.field_type or "").lower()
    text = str(value).strip()
    # 确定性拒绝：行政表号、坐标轴表头、角色标签本身。
    if re.fullmatch(r"[\u4e00-\u9fff]{0,3}表\d+[a-z]?", normalize_text(text)):
        return True
    if re.fullmatch(r"(?:△|Δ|δ)?[XYZxyz](?:[′'’]?)", text):
        return True
    if text.endswith(":") or text.endswith("："):
        return True
    if re.search(r"(技术员|试验员|工程师|负责人|质检员|监理员)$", normalize_text(text)) and len(normalize_text(text)) <= 12:
        return True
    if field_type == "number" and not any(char.isdigit() for char in text):
        return True
    if field_type in {"date", "datetime", "time"} and not any(char.isdigit() for char in text):
        return True
    return False


def extract_layout_values_shadow(
    target_plan: TargetPlan,
    layout_index: LayoutIndex,
    binding_shadow: Dict[str, Any],
) -> Dict[str, Any]:
    field_by_key = _target_field_by_key(target_plan)
    details: list[Dict[str, Any]] = []
    main_values: Dict[str, Any] = {}
    sub_values: Dict[str, Any] = {}
    skipped: list[Dict[str, Any]] = []
    known_label_norms = {
        normalize_text(field.label)
        for field in field_by_key.values()
        if getattr(field, "label", None)
    }
    known_label_norms = {item for item in known_label_norms if item}

    for binding in binding_shadow.get("bindings") or []:
        if not isinstance(binding, dict):
            continue
        key = str(binding.get("key") or "")
        field = field_by_key.get(key)
        if field is None:
            skipped.append({"key": key, "reason": "目标字段不存在"})
            continue
        if not _binding_is_extractable(binding):
            skipped.append({
                "key": key,
                "label": binding.get("label"),
                "bindingType": binding.get("binding_type"),
                "confidence": binding.get("confidence"),
                "reason": "绑定置信度不足或类型暂不支持本地取值",
            })
            continue

        if binding.get("binding_type") == "matrix_header":
            value, value_range = _matrix_value_from_binding(layout_index, binding, field)
        else:
            value, value_range = _cell_value_from_binding(binding)

        if _value_looks_like_label(value, binding, known_label_norms):
            skipped.append({
                "key": key,
                "label": binding.get("label"),
                "value": value,
                "reason": "候选值与标签相同，拒绝本地赋值",
            })
            continue

        if _value_incompatible_with_field(value, field):
            skipped.append({
                "key": key,
                "label": binding.get("label"),
                "value": value,
                "fieldType": field.field_type,
                "reason": "候选值与字段类型不兼容，拒绝本地赋值",
            })
            continue

        target_values = main_values if field.table == "main" else sub_values
        target_values[key] = value
        details.append({
            "key": key,
            "label": binding.get("label"),
            "table": field.table,
            "bindingType": binding.get("binding_type"),
            "confidence": binding.get("confidence"),
            "value": value,
            "valueRange": value_range,
            "labelRange": binding.get("label_range"),
            "sheetName": binding.get("sheet_name"),
            "isNullSlot": value in (None, ""),
        })

    return {
        "summary": {
            "extractableBindings": len(details),
            "mainValues": len(main_values),
            "subValues": len(sub_values),
            "nullSlots": sum(1 for item in details if item.get("isNullSlot")),
            "skipped": len(skipped),
        },
        "mainTableData": main_values,
        "subTableData": sub_values,
        "details": details,
        "skipped": skipped,
    }
