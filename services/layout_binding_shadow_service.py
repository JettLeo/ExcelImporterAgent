from dataclasses import asdict, dataclass
from typing import Any, Dict, Optional

from services.excel_layout_service import CellBlock, LayoutIndex, RegionCandidate, region_for_block
from services.target_plan_service import TargetField, TargetPlan
from services.text_match_service import normalize_text, text_similarity


@dataclass
class ShadowBinding:
    key: str
    label: str
    table: str
    sheet_name: str
    binding_type: str
    confidence: float
    reason: str
    label_range: Optional[str] = None
    value_range: Optional[str] = None
    value_preview: Any = None
    region_type: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


def _right_value_slot(blocks: list[CellBlock], label_block: CellBlock) -> Optional[CellBlock]:
    same_row = sorted(
        [
            block for block in blocks
            if block.sheet_name == label_block.sheet_name
            and block.start_row <= label_block.start_row <= block.end_row
            and block.start_col > label_block.end_col
        ],
        key=lambda item: item.start_col,
    )
    if not same_row:
        return None
    for candidate in same_row:
        if candidate.is_empty and candidate.has_border:
            return candidate
        if not candidate.is_empty:
            return candidate
    return same_row[0]


def _below_value_slot(blocks: list[CellBlock], label_block: CellBlock) -> Optional[CellBlock]:
    below = sorted(
        [
            block for block in blocks
            if block.sheet_name == label_block.sheet_name
            and block.start_row > label_block.end_row
            and block.start_row <= label_block.end_row + 2
            and block.start_col <= label_block.end_col
            and block.end_col >= label_block.start_col
        ],
        key=lambda item: (item.start_row, item.start_col),
    )
    return below[0] if below else None


def _best_label_block(layout: LayoutIndex, field: TargetField) -> tuple[Optional[CellBlock], float]:
    if not field.label:
        return None, 0.0
    best_block: Optional[CellBlock] = None
    best_score = 0.0
    field_norm = normalize_text(field.label)
    for sheet in layout.sheets:
        for block in sheet.blocks:
            if block.is_empty or not block.normalized_text:
                continue
            score = text_similarity(field.label, block.text)
            block_norm = normalize_text(block.text)
            # Field label more specific than Excel label (施工单位试验员 vs 施工单位):
            # do not keep the loose 0.86 containment floor.
            if (
                field_norm
                and block_norm
                and field_norm != block_norm
                and block_norm in field_norm
                and len(block_norm) < len(field_norm)
            ):
                score = min(score, len(block_norm) / max(len(field_norm), 1))
            if score > best_score:
                best_score = score
                best_block = block
    return best_block, best_score


def _binding_from_label(layout: LayoutIndex, field: TargetField) -> Optional[ShadowBinding]:
    label_block, score = _best_label_block(layout, field)
    if label_block is None or score < 0.72:
        return None
    sheet_blocks = next(
        (sheet.blocks for sheet in layout.sheets if sheet.sheet_name == label_block.sheet_name),
        [],
    )
    region = region_for_block(layout, label_block)
    if region and region.region_type == "matrix_region":
        return ShadowBinding(
            key=field.key,
            label=field.label,
            table=field.table,
            sheet_name=label_block.sheet_name,
            binding_type="matrix_header",
            confidence=min(0.92, score),
            reason="字段标签命中矩阵表头，需按行序取值",
            label_range=label_block.range_ref,
            region_type=region.region_type,
        )
    if region and region.region_type == "long_text_region":
        value_meta = region.metadata.get("value") if isinstance(region.metadata, dict) else None
        value_range = value_meta.get("range") if isinstance(value_meta, dict) else None
        value_text = value_meta.get("text") if isinstance(value_meta, dict) else None
        return ShadowBinding(
            key=field.key,
            label=field.label,
            table=field.table,
            sheet_name=label_block.sheet_name,
            binding_type="long_text",
            confidence=min(0.94, max(score, 0.88)),
            reason="字段标签命中说明/备注长文本区域",
            label_range=label_block.range_ref,
            value_range=value_range,
            value_preview=value_text,
            region_type=region.region_type,
        )
    if label_block.end_row - label_block.start_row >= 3:
        return ShadowBinding(
            key=field.key,
            label=field.label,
            table=field.table,
            sheet_name=label_block.sheet_name,
            binding_type="region_title",
            confidence=min(0.68, score),
            reason="命中竖向/大块区域标题，不直接作为字段值",
            label_range=label_block.range_ref,
            region_type=region.region_type if region else None,
        )
    value_slot = _right_value_slot(sheet_blocks, label_block) or _below_value_slot(sheet_blocks, label_block)
    if value_slot is None:
        return ShadowBinding(
            key=field.key,
            label=field.label,
            table=field.table,
            sheet_name=label_block.sheet_name,
            binding_type="label_only",
            confidence=min(0.75, score),
            reason="命中标签但未找到明确值槽",
            label_range=label_block.range_ref,
            region_type=region.region_type if region else None,
        )
    return ShadowBinding(
        key=field.key,
        label=field.label,
        table=field.table,
        sheet_name=label_block.sheet_name,
        binding_type="key_value",
        confidence=min(0.96, max(score, 0.86 if value_slot.has_border else 0.78)),
        reason="命中标签并定位右侧/下方值槽",
        label_range=label_block.range_ref,
        value_range=value_slot.range_ref,
        value_preview=None if value_slot.is_empty else value_slot.text,
        region_type=region.region_type if region else None,
    )


def _target_fields(plan: TargetPlan) -> list[TargetField]:
    return plan.main_fields + plan.sub_fields


def build_layout_binding_shadow(plan: TargetPlan, layout: LayoutIndex) -> Dict[str, Any]:
    bindings: list[ShadowBinding] = []
    unresolved: list[Dict[str, Any]] = []
    for field in _target_fields(plan):
        binding = _binding_from_label(layout, field)
        if binding:
            bindings.append(binding)
            continue
        unresolved.append({
            "key": field.key,
            "label": field.label,
            "table": field.table,
            "reason": "未找到高相似标签或字段无标签",
        })

    locked = [
        binding for binding in bindings
        if binding.confidence >= 0.85 and binding.binding_type in {"key_value", "matrix_header", "long_text"}
    ]
    label_like_values = [
        binding.to_dict()
        for binding in bindings
        if normalize_text(binding.value_preview) and normalize_text(binding.value_preview) == normalize_text(binding.label)
    ]
    return {
        "summary": {
            "targetFields": len(_target_fields(plan)),
            "bindings": len(bindings),
            "highConfidence": len(locked),
            "unresolved": len(unresolved),
            "labelLikeValues": len(label_like_values),
        },
        "bindings": [binding.to_dict() for binding in bindings],
        "unresolved": unresolved,
        "labelLikeValues": label_like_values,
    }
