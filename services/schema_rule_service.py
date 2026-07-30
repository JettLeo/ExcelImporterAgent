from copy import deepcopy
import re
from typing import Any, Dict

from openpyxl.utils import get_column_letter

from services.text_match_service import normalize_text, split_name_suffix, text_similarity
from services.workbook_snapshot import WorkbookSnapshot
from utils.excel_parser import format_cell_value


LOCKED_VALUE_CONFIDENCE = 0.85
LOCKED_NULL_SLOT_CONFIDENCE = 0.9
MAX_LABEL_VALUE_GAP_COLUMNS = 2

EMPTY_RULE_SEED = {
    "data": {"mainTableData": {}, "subTableData": []},
    "lockedMainFields": [],
    "lockedSubFields": [],
    "lockedPaths": [],
    "details": [],
    "summary": {"lockedMain": 0, "lockedSub": 0, "lockedTotal": 0, "lockedNullSlots": 0},
}


def _empty_rule_seed() -> Dict[str, Any]:
    return deepcopy(EMPTY_RULE_SEED)


def _field_name(field: Dict[str, Any]) -> str:
    return str(field.get("name") or "")


def _is_locked_detail(detail: Dict[str, Any]) -> bool:
    return (
        bool(detail.get("key"))
        and detail.get("value") not in (None, "")
        and float(detail.get("confidence") or 0) >= LOCKED_VALUE_CONFIDENCE
    )


def _is_locked_null_slot(detail: Dict[str, Any]) -> bool:
    """Excel 结构已确认的空填写区也要锁定，避免 LLM 用低置信候选覆盖真实空值。"""
    return (
        bool(detail.get("key"))
        and bool(detail.get("isNullSlot"))
        and detail.get("value") in (None, "")
        and bool(detail.get("valueRange"))
        and float(detail.get("confidence") or 0) >= LOCKED_NULL_SLOT_CONFIDENCE
    )


def _is_locked_layout_detail(detail: Dict[str, Any]) -> bool:
    return _is_locked_detail(detail) or _is_locked_null_slot(detail)


def _locked_null_slot_count(details: list[Dict[str, Any]]) -> int:
    return sum(1 for detail in details if isinstance(detail, dict) and _is_locked_null_slot(detail))


def _sheet_value(sheet, row_idx: int, col_idx: int) -> str:
    if row_idx < 1 or col_idx < 1:
        return ""
    value = format_cell_value(sheet.cell(row_idx, col_idx).value).strip()
    value = re.sub(r"\s*\n\s*", "", value)
    return re.sub(r"[ \t]+", " ", value).strip()


def _hint_by_field(main_field_hints: list[Dict[str, Any]] | None) -> dict[str, Dict[str, Any]]:
    result: dict[str, Dict[str, Any]] = {}
    for hint in main_field_hints or []:
        if not isinstance(hint, dict):
            continue
        field = str(hint.get("field") or "")
        if field and field not in result:
            result[field] = hint
    return result


def _base_label(value: Any) -> str:
    label = str(value or "").strip()
    label = re.sub(r"\d+$", "", label).strip()
    return label


def _main_indexed_groups(
    mapping: Dict[str, Any],
    main_field_hints: list[Dict[str, Any]] | None,
) -> dict[str, Dict[str, Any]]:
    hints = _hint_by_field(main_field_hints)
    groups: dict[str, Dict[str, Any]] = {}
    for field in mapping.get("main_fields") or []:
        name = _field_name(field)
        prefix, index = split_name_suffix(name)
        if not name or index is None:
            continue
        hint = hints.get(name, {})
        label = _base_label(hint.get("label") or field.get("label") or "")
        if not label:
            continue
        group = groups.setdefault(prefix, {"label": label, "fields": {}, "order": len(groups)})
        if not group.get("label"):
            group["label"] = label
        group["fields"][index] = name
    return groups


def _row_cells(sheet, row_idx: int) -> list[tuple[int, str]]:
    cells: list[tuple[int, str]] = []
    for col_idx in range(1, sheet.max_column + 1):
        value = _sheet_value(sheet, row_idx, col_idx)
        if value:
            cells.append((col_idx, value))
    return cells


def _header_match_score(label: Any, header_text: Any) -> float:
    """Score a header cell against a field-family label with short-label safety."""
    label_norm = normalize_text(label)
    header_norm = normalize_text(header_text)
    if not label_norm or not header_norm:
        return 0.0
    if label_norm == header_norm:
        return 1.0
    # 1-char labels (水/砂) only exact-match, avoid 水→水泥.
    if len(label_norm) == 1:
        return 0.0
    # 2-char family labels may prefix sized headers: 碎石 → 碎石5～10mm.
    if len(label_norm) == 2:
        if header_norm.startswith(label_norm) and len(header_norm) > len(label_norm):
            return 0.93
        return 0.0
    if header_norm.startswith(label_norm) or label_norm.startswith(header_norm):
        short_len = min(len(label_norm), len(header_norm))
        long_len = max(len(label_norm), len(header_norm))
        return max(0.9, short_len / long_len)
    score = text_similarity(label_norm, header_norm)
    return score if score >= 0.9 else 0.0


def _match_header_columns(sheet, groups: dict[str, Dict[str, Any]]) -> tuple[int, dict[str, int]]:
    best_row = 0
    best_matches: dict[str, int] = {}
    best_score_sum = 0.0
    for row_idx in range(1, sheet.max_row + 1):
        # For each prefix, keep the best header cell on this row.
        row_matches: dict[str, tuple[int, float]] = {}
        claimed_cols: dict[int, tuple[str, float]] = {}
        for col_idx, value in _row_cells(sheet, row_idx):
            for prefix, group in groups.items():
                score = _header_match_score(group.get("label") or "", value)
                if score < 0.9:
                    continue
                prev = row_matches.get(prefix)
                if prev is None or score > prev[1]:
                    # Prefer exact/longer matches when multiple groups claim one column.
                    claimed = claimed_cols.get(col_idx)
                    if claimed is not None and claimed[1] > score:
                        continue
                    if claimed is not None and claimed[0] != prefix and claimed[1] == score:
                        # Keep the longer label prefix on ties (水泥 > 水).
                        claimed_label = normalize_text((groups.get(claimed[0]) or {}).get("label") or "")
                        current_label = normalize_text(group.get("label") or "")
                        if len(claimed_label) >= len(current_label):
                            continue
                        row_matches.pop(claimed[0], None)
                    if prev is not None and prev[0] != col_idx:
                        claimed_cols.pop(prev[0], None)
                    row_matches[prefix] = (col_idx, score)
                    claimed_cols[col_idx] = (prefix, score)
        score_sum = sum(score for _col, score in row_matches.values())
        if len(row_matches) > len(best_matches) or (
            len(row_matches) == len(best_matches) and score_sum > best_score_sum
        ):
            best_row = row_idx
            best_matches = {prefix: col for prefix, (col, _score) in row_matches.items()}
            best_score_sum = score_sum
    if len(best_matches) < 2:
        return 0, {}
    return best_row, best_matches


def _find_index_column(sheet, header_row: int, first_value_col: int, max_index: int) -> int:
    best_col = 0
    best_hits = 0
    max_row = min(sheet.max_row, header_row + max(max_index, 1))
    for col_idx in range(1, first_value_col):
        hits = 0
        for row_idx in range(header_row + 1, max_row + 1):
            if _sheet_value(sheet, row_idx, col_idx):
                hits += 1
        if hits > best_hits:
            best_hits = hits
            best_col = col_idx
    return best_col if best_hits > 0 else 0


def _merged_bounds_by_start(sheet) -> tuple[dict[tuple[int, int], tuple[int, int, int, int]], set[tuple[int, int]]]:
    starts: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    covered: set[tuple[int, int]] = set()
    for merged_range in sheet.merged_cells.ranges:
        bounds = (merged_range.min_row, merged_range.min_col, merged_range.max_row, merged_range.max_col)
        starts[(merged_range.min_row, merged_range.min_col)] = bounds
        for row_idx in range(merged_range.min_row, merged_range.max_row + 1):
            for col_idx in range(merged_range.min_col, merged_range.max_col + 1):
                if (row_idx, col_idx) != (merged_range.min_row, merged_range.min_col):
                    covered.add((row_idx, col_idx))
    return starts, covered


def _schema_row_blocks(sheet) -> dict[int, list[Dict[str, Any]]]:
    merged_starts, merged_covered = _merged_bounds_by_start(sheet)
    rows: dict[int, list[Dict[str, Any]]] = {}
    for row_idx in range(1, sheet.max_row + 1):
        for col_idx in range(1, sheet.max_column + 1):
            if (row_idx, col_idx) in merged_covered:
                continue
            value = _sheet_value(sheet, row_idx, col_idx)
            if value == "":
                continue
            min_row, min_col, max_row, max_col = merged_starts.get(
                (row_idx, col_idx),
                (row_idx, col_idx, row_idx, col_idx),
            )
            rows.setdefault(min_row, []).append({
                "row": min_row,
                "start_col": min_col,
                "end_col": max_col,
                "text": value,
                "norm": normalize_text(value),
                "range": (
                    f"{get_column_letter(min_col)}{min_row}"
                    if min_col == max_col and min_row == max_row
                    else f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"
                ),
            })
    for blocks in rows.values():
        blocks.sort(key=lambda item: (item["start_col"], item["end_col"]))
    return rows


def _label_variants(label: Any) -> list[str]:
    base = normalize_text(label)
    variants = [base] if base else []
    # XML labels sometimes use D3/D28 while Excel headers omit the leading D.
    without_leading_d = re.sub(r"^d(?=\d)", "", base)
    if without_leading_d and without_leading_d not in variants:
        variants.append(without_leading_d)
    connector_insensitive = re.sub(r"[和及与或]", "", base)
    if len(connector_insensitive) >= 4 and connector_insensitive not in variants:
        variants.append(connector_insensitive)
    return sorted(variants, key=len, reverse=True)


def _block_matches_label(label_variants: list[str], block_norm: str) -> tuple[bool, bool, float]:
    """Return (matched, self_value_allowed, confidence)."""
    if not label_variants or not block_norm:
        return False, False, 0.0
    for variant in label_variants:
        if not variant:
            continue
        if block_norm == variant:
            return True, False, 0.96
        if len(variant) <= 2:
            # Short labels are risky. Allow only suffix forms like g-water / ISO-sand, not broad labels.
            if block_norm.endswith(variant) and len(block_norm) <= len(variant) + 4:
                return True, False, 0.88
            continue
        if variant in block_norm:
            return True, block_norm != variant, 0.88
        # Numbered labels such as D3/D7/D28 must not fuzzy-match each other.
        if any(char.isdigit() for char in variant):
            continue
        if text_similarity(variant, block_norm) >= 0.94:
            return True, False, 0.9
    return False, False, 0.0


def _known_label_norms(mapping: Dict[str, Any], main_field_hints: list[Dict[str, Any]] | None) -> set[str]:
    labels: set[str] = set()
    for field in mapping.get("main_fields") or []:
        for variant in _label_variants(field.get("label")):
            if variant:
                labels.add(variant)
    for hint in main_field_hints or []:
        if not isinstance(hint, dict):
            continue
        for variant in _label_variants(hint.get("label")):
            if variant:
                labels.add(variant)
    return labels


def _block_is_known_label(block: Dict[str, Any], known_labels: set[str]) -> bool:
    norm = block.get("norm") or ""
    if not norm:
        return False
    if norm in known_labels:
        return True
    return any(len(label) >= 3 and (norm == label or norm in label) for label in known_labels)


_UNIT_PART_PATTERN = r"(?:%|‰|℃|°c|(?:[fpnumcdk]?)(?:pa|n|g|l|m|s|hz|mol|a|v|w|j|c)|min|h|d|t)"
_UNIT_TEXT_PATTERN = re.compile(
    rf"^(?:{_UNIT_PART_PATTERN}(?:[23]|\^[23])?)(?:[/·*](?:{_UNIT_PART_PATTERN})(?:[23]|\^[23])?)*$",
    re.IGNORECASE,
)


def _normalize_unit_text(value: Any) -> str:
    text = re.sub(r"\s+", "", str(value or "")).strip().lower()
    text = text.strip("()（）[]【】")
    text = text.replace("μ", "u").replace("µ", "u")
    text = text.replace("²", "2").replace("³", "3")
    text = text.replace("／", "/").replace("×", "*")
    return text


def _is_unit_text(value: Any) -> bool:
    """仅识别纯单位文本，避免把带数值或业务含义的内容误判为单位。"""
    normalized = _normalize_unit_text(value)
    if not normalized:
        return False
    return bool(_UNIT_TEXT_PATTERN.fullmatch(normalized))


def _has_blank_fill_area_before_candidate(sheet, row_idx: int, label_block: Dict[str, Any], candidate: Dict[str, Any]) -> bool:
    """识别“字段标签 + 空白填写区 + 单位”的结构，防止把单位当成填写值。"""
    start_col = int(label_block.get("end_col") or 0) + 1
    end_col = int(candidate.get("start_col") or 0) - 1
    if row_idx < 1 or start_col > end_col:
        return False

    for col_idx in range(start_col, end_col + 1):
        if _sheet_value(sheet, row_idx, col_idx):
            return False

    for merged_range in sheet.merged_cells.ranges:
        if not (merged_range.min_row <= row_idx <= merged_range.max_row):
            continue
        if merged_range.max_col < start_col or merged_range.min_col > end_col:
            continue
        if not _sheet_value(sheet, merged_range.min_row, merged_range.min_col):
            return True

    return end_col - start_col + 1 >= 2



def _looks_like_empty_form_label(value: Any) -> bool:
    """Reject blank form titles such as '承包人试验员：' / '日期：' as field values."""
    text = str(value or "").strip()
    if not text:
        return False
    if text.endswith(":") or text.endswith("："):
        return True
    value_norm = normalize_text(text)
    if not value_norm:
        return False
    if re.search(r"(技术员|试验员|工程师|负责人|质检员|监理员)$", value_norm) and len(value_norm) <= 12:
        return True
    if value_norm in {"日期", "时间", "签名", "签字"}:
        return True
    return False


def _right_neighbor_value(
    sheet,
    blocks: list[Dict[str, Any]],
    label_index: int,
    known_labels: set[str],
) -> Dict[str, Any] | None:
    if label_index + 1 >= len(blocks):
        return None
    label_block = blocks[label_index]
    candidate = blocks[label_index + 1]
    gap_columns = (
        int(candidate.get("start_col") or 0)
        - int(label_block.get("end_col") or 0)
        - 1
    )
    if gap_columns > MAX_LABEL_VALUE_GAP_COLUMNS:
        return None
    if _block_is_known_label(candidate, known_labels):
        return None
    candidate_text = str(candidate.get("text") or "").strip()
    if _looks_like_empty_form_label(candidate_text):
        return None
    # Header-like neighbors (e.g. 碎石5～10mm under mix title row) are not fill values.
    if re.search(r"[\u4e00-\u9fff]", candidate_text) and re.search(r"\d", candidate_text):
        if any(token in candidate_text for token in ("mm", "㎜", "%", "m3", "m³", "kg")):
            return None
    if (
        _is_unit_text(candidate.get("text"))
        and _has_blank_fill_area_before_candidate(sheet, int(label_block.get("row") or 0), label_block, candidate)
    ):
        return None
    return candidate


def _self_value_allowed_for_field(field_name: str, block_text: Any) -> bool:
    text = str(block_text or "")
    if not text:
        return False
    if field_name.startswith("Label") and ("(" in text or "?" in text or re.search(r"\d{4}[-?]", text)):
        return True
    return False


def _should_skip_label_value_field(field_name: str, group_sizes: dict[str, int]) -> bool:
    prefix, index = split_name_suffix(field_name)
    if index is None:
        return False
    # Large repeated families (Time/State/Read/Symbol/etc.) need table-specific matrix rules, not label-right extraction.
    return group_sizes.get(prefix, 0) >= 4


def _strip_label_unit_suffix(value: Any) -> str:
    text = str(value or "")
    text = re.sub(r"[（(][^（）()]*[）)]", "", text)
    return text.strip()


def _label_match_norm(value: Any) -> str:
    return normalize_text(_strip_label_unit_suffix(value))


def _remove_digits(value: str) -> str:
    return re.sub(r"\d+", "", value or "")


def _label_ordinals(value: Any) -> list[int]:
    return [int(item) for item in re.findall(r"\d+", normalize_text(value))]


_KV_ATTRIBUTE_TOKENS = (
    "厂家及生产批号",
    "检验单号",
    "检测单号",
    "品牌种类",
    "强度等级",
    "批号",
    "报告单编号",
    "报告编号",
    "含水率",
    "品牌",
    "种类",
    "型号",
    "类别",
    "方式",
    "情况",
    "单号",
    "编号",
)


def _label_category_token(label: Any) -> str:
    norm = _remove_digits(_label_match_norm(label))
    for token in sorted((_label_match_norm(item) for item in _KV_ATTRIBUTE_TOKENS), key=len, reverse=True):
        if token and norm.endswith(token):
            candidate = norm[: -len(token)]
            if len(candidate) >= 2:
                return candidate
    return ""


def _row_key_value_pairs(blocks: list[Dict[str, Any]], known_labels: set[str]) -> list[Dict[str, Any]]:
    pairs: list[Dict[str, Any]] = []
    for index, label_block in enumerate(blocks[:-1]):
        label_text = str(label_block.get("text") or "").strip()
        label_norm = normalize_text(label_text)
        if not label_norm or label_norm.replace(".", "", 1).isdigit() or _is_error_cell_value(label_text):
            continue
        value_block = blocks[index + 1]
        if int(value_block.get("start_col") or 0) <= int(label_block.get("end_col") or 0):
            continue
        if int(value_block.get("start_col") or 0) - int(label_block.get("end_col") or 0) - 1 > 1:
            continue
        label_width = int(label_block.get("end_col") or 0) - int(label_block.get("start_col") or 0) + 1
        value_width = int(value_block.get("end_col") or 0) - int(value_block.get("start_col") or 0) + 1
        if label_width <= 1 and value_width <= 1:
            continue
        value_text = str(value_block.get("text") or "").strip()
        if value_text == "" or _is_error_cell_value(value_text):
            continue
        value_norm = normalize_text(value_text)
        if value_norm in known_labels or _looks_like_empty_form_label(value_text):
            continue
        pairs.append({
            "label": label_text,
            "labelNorm": label_norm,
            "labelBase": _remove_digits(_label_match_norm(label_text)),
            "labelCategory": _label_category_token(label_text),
            "value": value_block.get("text"),
            "labelRange": label_block.get("range"),
            "valueRange": value_block.get("range"),
            "startCol": int(label_block.get("start_col") or 0),
            "endCol": int(value_block.get("end_col") or 0),
        })
    return pairs


def _field_effective_label(field: Dict[str, Any], hints: dict[str, Dict[str, Any]]) -> str:
    name = _field_name(field)
    hint_label = str((hints.get(name) or {}).get("label") or "").strip()
    field_label = str(field.get("label") or "").strip()
    if hint_label and len(_label_match_norm(hint_label)) >= len(_label_match_norm(field_label)):
        return hint_label
    return hint_label or field_label


def _field_prefix(name: str) -> str:
    prefix, _index = split_name_suffix(name)
    return prefix or name


def _field_row_contexts(
    fields: list[Dict[str, Any]],
    hints: dict[str, Dict[str, Any]],
    row_categories: set[str],
) -> dict[str, Dict[str, Any]]:
    contexts: dict[str, Dict[str, Any]] = {}
    current_category = ""
    category_prefix_counts: dict[tuple[str, str], int] = {}
    contextual_tokens = {
        _label_match_norm("检验单号"),
        _label_match_norm("检测单号"),
        _label_match_norm("厂家及生产批号"),
        _label_match_norm("型号"),
        _label_match_norm("品牌"),
    }
    for field in fields:
        name = _field_name(field)
        if not name:
            continue
        label = _field_effective_label(field, hints)
        label_base = _remove_digits(_label_match_norm(label))
        direct_category = ""
        for category in sorted(row_categories, key=len, reverse=True):
            if category and category in label_base:
                direct_category = category
                break
        if direct_category:
            current_category = direct_category
        elif not any(token and token in label_base for token in contextual_tokens):
            current_category = ""
        category = direct_category or current_category
        prefix = _field_prefix(name)
        within_category = 1
        if category:
            count_key = (category, prefix)
            category_prefix_counts[count_key] = category_prefix_counts.get(count_key, 0) + 1
            within_category = category_prefix_counts[count_key]
        contexts[name] = {
            "label": label,
            "labelBase": label_base,
            "ordinals": _label_ordinals(label),
            "category": category,
            "withinCategory": within_category,
            "prefix": prefix,
        }
    return contexts


def _attribute_matches_field(pair_label_base: str, field_label_base: str) -> bool:
    if not pair_label_base or not field_label_base:
        return False
    if pair_label_base == field_label_base:
        return True
    if pair_label_base in field_label_base or field_label_base in pair_label_base:
        short_len = min(len(pair_label_base), len(field_label_base))
        long_len = max(len(pair_label_base), len(field_label_base))
        return short_len >= 4 and (short_len / max(long_len, 1)) >= 0.8
    return text_similarity(pair_label_base, field_label_base) >= 0.78


def _field_prefers_empty_form_slot(field_name: str, label: Any) -> bool:
    norm = normalize_text(label)
    if "签名" in norm or "签字" in norm:
        return True
    if str(field_name or "").lower().endswith("signer"):
        return True
    return bool(re.search(r"(技术员|试验员|工程师|负责人|质检员|监理员)$", norm) and len(norm) <= 12)


def _schema_row_key_value_main_candidates(
    mapping: Dict[str, Any],
    workbook_snapshot: WorkbookSnapshot | None,
    main_field_hints: list[Dict[str, Any]] | None,
) -> dict[str, Dict[str, Any]]:
    sheet = workbook_snapshot.first_sheet if workbook_snapshot is not None else None
    if sheet is None:
        return {}
    hints = _hint_by_field(main_field_hints)
    rows = _schema_row_blocks(sheet)
    known_labels = _known_label_norms(mapping, main_field_hints)

    row_infos: list[Dict[str, Any]] = []
    row_categories: set[str] = set()
    for row_idx in sorted(rows):
        pairs = _row_key_value_pairs(rows[row_idx], known_labels)
        if not pairs:
            continue
        primary_category = pairs[0].get("labelCategory") or ""
        if primary_category:
            row_categories.add(primary_category)
        row_infos.append({
            "row": row_idx,
            "pairs": pairs,
            "category": primary_category,
        })

    fields = mapping.get("main_fields") or []
    contexts = _field_row_contexts(fields, hints, row_categories)
    candidates: dict[str, Dict[str, Any]] = {}
    for field in fields:
        name = _field_name(field)
        if not name or name in candidates:
            continue
        ctx = contexts.get(name) or {}
        if _field_prefers_empty_form_slot(name, ctx.get("label") or field.get("label") or ""):
            continue
        field_label_base = ctx.get("labelBase") or ""
        ordinals = ctx.get("ordinals") or []
        requested_ordinal = ordinals[0] if ordinals else 1
        category = ctx.get("category") or ""
        within_category = int(ctx.get("withinCategory") or 1)

        for row_info in row_infos:
            row_category = str(row_info.get("category") or "")
            for pair in row_info.get("pairs") or []:
                pair_label = str(pair.get("label") or "")
                pair_label_base = str(pair.get("labelBase") or "")
                pair_category = str(pair.get("labelCategory") or row_category or "")
                direct_base_match = _attribute_matches_field(pair_label_base, field_label_base)
                direct_unnumbered_first = requested_ordinal <= 1 or any(char.isdigit() for char in pair_label)
                composite_match = False
                if category and row_category and category == row_category:
                    attribute_base = pair_label_base
                    if pair_category and attribute_base.startswith(pair_category):
                        attribute_base = attribute_base[len(pair_category):]
                    if attribute_base and attribute_base in field_label_base:
                        composite_match = within_category <= 1
                if not ((direct_base_match and direct_unnumbered_first) or composite_match):
                    continue
                value = pair.get("value")
                if value in (None, "") or _looks_like_empty_form_label(value):
                    continue
                if _looks_like_field_label_text(value) or _block_is_known_label({"norm": normalize_text(value)}, known_labels):
                    continue
                if not _value_compatible_for_field(field, value):
                    continue
                candidates[name] = {
                    "value": value,
                    "valueRange": pair.get("valueRange"),
                    "labelRange": pair.get("labelRange"),
                    "confidence": 0.9,
                    "source": "schema_row_key_value_main",
                }
                break
            if name in candidates:
                break
    return candidates


def build_schema_label_value_main_seed(
    mapping: Dict[str, Any],
    workbook_snapshot: WorkbookSnapshot | None,
    main_field_hints: list[Dict[str, Any]] | None = None,
) -> Dict[str, Any]:
    sheet = workbook_snapshot.first_sheet if workbook_snapshot is not None else None
    if sheet is None:
        return _empty_rule_seed()

    hints = _hint_by_field(main_field_hints)
    rows = _schema_row_blocks(sheet)
    known_labels = _known_label_norms(mapping, main_field_hints)
    group_sizes = _indexed_group_sizes(mapping.get("main_fields") or [])
    row_kv_candidates = _schema_row_key_value_main_candidates(mapping, workbook_snapshot, main_field_hints)
    data = {"mainTableData": {}, "subTableData": []}
    locked_fields: set[str] = set()
    locked_paths: list[str] = []
    details: list[Dict[str, Any]] = []

    for field in mapping.get("main_fields") or []:
        name = _field_name(field)
        if not name or name in locked_fields:
            continue
        if str(field.get("type") or "").lower() == "checkbox":
            continue
        label = str((hints.get(name) or {}).get("label") or field.get("label") or "").strip()
        best: Dict[str, Any] | None = None
        # 大批量重复字段只走 repeating/matrix 候选，避免 row_kv 把表头当值。
        if _should_skip_label_value_field(name, group_sizes):
            continue
        variants = _label_variants(label)
        if best is None and not variants:
            best = row_kv_candidates.get(name)
            if best is None:
                continue

        if best is None:
            for row_idx in sorted(rows):
                blocks = rows[row_idx]
                for idx, block in enumerate(blocks):
                    matched, self_value_allowed, confidence = _block_matches_label(variants, block.get("norm") or "")
                    if not matched:
                        continue
                    if (
                        self_value_allowed
                        and _self_value_allowed_for_field(name, block.get("text"))
                        and str(block.get("text") or "").strip() != label
                    ):
                        best = {
                            "value": block.get("text"),
                            "valueRange": block.get("range"),
                            "labelRange": block.get("range"),
                            "confidence": min(confidence, 0.86),
                        }
                        break
                    value_block = _right_neighbor_value(sheet, blocks, idx, known_labels)
                    if value_block is not None:
                        best = {
                            "value": value_block.get("text"),
                            "valueRange": value_block.get("range"),
                            "labelRange": block.get("range"),
                            "confidence": confidence,
                        }
                        break
                if best is not None:
                    break

        if best is None:
            best = row_kv_candidates.get(name)
        if best is None:
            continue
        value = best.get("value")
        if value in (None, ""):
            continue
        if _looks_like_empty_form_label(value):
            continue
        # 行政表号（测表11/施表46）不是业务填写值。
        if _looks_like_form_code_text(value):
            continue
        if not _value_compatible_for_field(field, value):
            continue
        # seed 只产候选，不直接锁定；由 decide_schema_rule_candidates 统一裁决。
        details.append({
            "key": name,
            "label": label,
            "table": "main",
            "value": value,
            "confidence": float(best.get("confidence") or 0.88),
            "bindingType": best.get("source", "schema_label_value_main"),
            "labelRange": best.get("labelRange"),
            "valueRange": best.get("valueRange"),
            "sheetName": sheet.title,
            "isNullSlot": False,
        })

    if not details:
        return _empty_rule_seed()

    return {
        "data": {"mainTableData": {}, "subTableData": []},
        "lockedMainFields": [],
        "lockedSubFields": [],
        "lockedPaths": [],
        "details": details,
        "summary": {
            "candidateMain": len(details),
            "lockedMain": 0,
            "lockedSub": 0,
            "lockedTotal": 0,
        },
    }


def build_schema_rule_seed(value_shadow: Dict[str, Any] | None) -> Dict[str, Any]:
    """布局影子只产候选 details，不直接写锁定值。"""
    details: list[Dict[str, Any]] = []

    if not isinstance(value_shadow, dict):
        return _empty_rule_seed()

    for detail in value_shadow.get("details") or []:
        if not isinstance(detail, dict) or not _is_locked_layout_detail(detail):
            continue
        key = str(detail.get("key") or "")
        if not key:
            continue
        item = dict(detail)
        item["key"] = key
        item["table"] = str(detail.get("table") or "main")
        item["confidence"] = float(detail.get("confidence") or 0.0)
        # 行政表号不进候选池。
        if item.get("value") not in (None, "") and _looks_like_form_code_text(item.get("value")):
            continue
        details.append(item)

    if not details:
        return _empty_rule_seed()

    return {
        "data": {"mainTableData": {}, "subTableData": []},
        "lockedMainFields": [],
        "lockedSubFields": [],
        "lockedPaths": [],
        "details": details,
        "summary": {
            "candidateMain": sum(1 for d in details if d.get("table") == "main"),
            "candidateSub": sum(1 for d in details if d.get("table") == "sub"),
            "lockedMain": 0,
            "lockedSub": 0,
            "lockedTotal": 0,
            "lockedNullSlots": _locked_null_slot_count(details),
        },
    }



def _axis_field_info(field: Dict[str, Any], hints: dict[str, Dict[str, Any]]) -> Dict[str, str] | None:
    field_name = _field_name(field)
    label = str((hints.get(field_name) or {}).get("label") or field.get("label") or "").strip()
    if not label:
        return None
    label_norm = normalize_text(label)
    if len(label_norm) < 2 or label_norm[-1:] not in {"x", "y"}:
        return None
    axis_norm = label_norm[-1]
    base_label = re.sub(r"[xXyY]\s*$", "", label).strip()
    if not base_label or normalize_text(base_label) == label_norm:
        return None
    return {"field": field_name, "label": label, "baseLabel": base_label, "axis": axis_norm}


def _axis_value_for_label_block(
    rows: dict[int, list[Dict[str, Any]]],
    row_idx: int,
    label_block: Dict[str, Any],
    axis_norm: str,
) -> tuple[Any, str | None, str | None]:
    label_end_col = int(label_block.get("end_col") or 0)
    for header_block in rows.get(row_idx, []):
        if int(header_block.get("start_col") or 0) <= label_end_col:
            continue
        if normalize_text(header_block.get("text")) != axis_norm:
            continue
        value, value_range = _block_value_at_column(rows.get(row_idx + 1, []), int(header_block.get("start_col") or 0))
        return value, value_range, header_block.get("range")
    return None, None, None


def build_schema_axis_pair_main_seed(
    mapping: Dict[str, Any],
    workbook_snapshot: WorkbookSnapshot | None,
    main_field_hints: list[Dict[str, Any]] | None = None,
) -> Dict[str, Any]:
    sheet = workbook_snapshot.first_sheet if workbook_snapshot is not None else None
    if sheet is None:
        return _empty_rule_seed()

    hints = _hint_by_field(main_field_hints)
    rows = _schema_row_blocks(sheet)
    known_labels = _known_label_norms(mapping, main_field_hints)
    data = {"mainTableData": {}, "subTableData": []}
    locked_fields: set[str] = set()
    locked_paths: list[str] = []
    details: list[Dict[str, Any]] = []

    for field in mapping.get("main_fields") or []:
        field_name = _field_name(field)
        if not field_name or field_name in locked_fields:
            continue
        axis_info = _axis_field_info(field, hints)
        if axis_info is None:
            continue

        variants = _label_variants(axis_info["baseLabel"])
        if not variants:
            continue

        best: Dict[str, Any] | None = None
        for row_idx in sorted(rows):
            for label_block in rows[row_idx]:
                matched, _self_value_allowed, confidence = _block_matches_label(variants, label_block.get("norm") or "")
                if not matched:
                    continue
                value, value_range, axis_range = _axis_value_for_label_block(
                    rows,
                    row_idx,
                    label_block,
                    axis_info["axis"],
                )
                if value in (None, ""):
                    continue
                if not _field_value_type_compatible(field, value):
                    continue
                if _block_is_known_label({"norm": normalize_text(value)}, known_labels):
                    continue
                best = {
                    "value": value,
                    "valueRange": value_range,
                    "labelRange": label_block.get("range"),
                    "axisRange": axis_range,
                    "confidence": max(confidence, 0.92),
                }
                break
            if best is not None:
                break

        if best is None:
            continue
        value = best.get("value")
        if value in (None, "") or _looks_like_form_code_text(value):
            continue
        # seed 只产候选
        details.append({
            "key": field_name,
            "label": axis_info["label"],
            "baseLabel": axis_info["baseLabel"],
            "axis": axis_info["axis"],
            "table": "main",
            "value": value,
            "confidence": float(best.get("confidence") or 0.92),
            "bindingType": "schema_axis_pair_main",
            "labelRange": best.get("labelRange"),
            "axisRange": best.get("axisRange"),
            "valueRange": best.get("valueRange"),
            "sheetName": sheet.title,
            "isNullSlot": False,
        })

    if not details:
        return _empty_rule_seed()

    return {
        "data": {"mainTableData": {}, "subTableData": []},
        "lockedMainFields": [],
        "lockedSubFields": [],
        "lockedPaths": [],
        "details": details,
        "summary": {
            "candidateMain": len(details),
            "lockedMain": 0,
            "lockedSub": 0,
            "lockedTotal": 0,
        },
    }


def _strip_unit_text(value: Any) -> str:
    text = str(value or "")
    text = re.sub(r"[（(][^）)]*[）)]", "", text)
    return text.strip()


def _header_label_variants(label: Any) -> list[str]:
    variants: list[str] = []
    for value in (label, _strip_unit_text(label)):
        normalized = normalize_text(value)
        if normalized and normalized not in variants:
            variants.append(normalized)
    return sorted(variants, key=len, reverse=True)


def _header_label_score(label: Any, header_text: Any) -> float:
    header_variants = _header_label_variants(header_text)
    if not header_variants:
        return 0.0
    best = 0.0
    for variant in _header_label_variants(label):
        for header_variant in header_variants:
            if not variant or not header_variant:
                continue
            if variant == header_variant:
                best = max(best, 1.0)
            elif len(variant) >= 2 and (variant in header_variant or header_variant in variant):
                best = max(best, 0.92)
            else:
                best = max(best, text_similarity(variant, header_variant))
    return best


def _block_value_at_column(blocks: list[Dict[str, Any]], col_idx: int) -> tuple[Any, str | None]:
    for block in blocks:
        if int(block.get("start_col") or 0) <= col_idx <= int(block.get("end_col") or 0):
            return block.get("text"), block.get("range")
    return None, None


def _header_band_blocks(
    rows: dict[int, list[Dict[str, Any]]],
    bottom_row: int,
    lookback: int = 1,
) -> list[Dict[str, Any]]:
    """多级表头：底层表头行 + 上方1行（合并表头常见于上一行）。"""
    band: list[Dict[str, Any]] = []
    for row_idx in range(max(1, bottom_row - lookback), bottom_row + 1):
        for block_index, block in enumerate(rows.get(row_idx) or []):
            item = dict(block)
            item["_band_row"] = row_idx
            item["_band_index"] = block_index
            item["_band_key"] = f"{row_idx}:{block_index}"
            band.append(item)
    # 底层行优先占用编号列；上层行用于桩号/位置等跨行合并表头。
    band.sort(key=lambda item: (
        0 if int(item.get("_band_row") or 0) == bottom_row else 1,
        int(item.get("start_col") or 0),
        int(item.get("end_col") or 0),
    ))
    return band


def _find_subtable_header(
    mapping: Dict[str, Any],
    workbook_snapshot: WorkbookSnapshot | None,
) -> tuple[Any, dict[int, list[Dict[str, Any]]], int, dict[str, Dict[str, Any]]]:
    sheet = workbook_snapshot.first_sheet if workbook_snapshot is not None else None
    if sheet is None:
        return None, {}, 0, {}

    rows = _schema_row_blocks(sheet)
    seq_field = mapping.get("seq_field", "Seqnum")
    index_field = mapping.get("index_field", "index")
    fields = [
        field for field in mapping.get("sub_fields") or []
        if _field_name(field) and _field_name(field) not in {seq_field, index_field}
    ]
    if len(fields) < 2:
        return sheet, rows, 0, {}

    best_row = 0
    best_columns: dict[str, Dict[str, Any]] = {}
    best_score = 0.0
    # 以每一行作为“表头底行”尝试；支持底行编号列 + 上行合并标签。
    candidate_rows = sorted(set(rows.keys()) | {r + 1 for r in rows.keys() if r + 1 <= int(getattr(sheet, "max_row", 0) or 0)})
    for row_idx in candidate_rows:
        band_blocks = _header_band_blocks(rows, row_idx, lookback=1)
        if len(band_blocks) < 2:
            continue
        row_columns: dict[str, Dict[str, Any]] = {}
        row_score = 0.0
        used_blocks: set[str] = set()
        used_cols: set[int] = set()
        for field in fields:
            name = _field_name(field)
            label = field.get("label") or name
            best_block = None
            best_field_score = 0.0
            for block in band_blocks:
                band_key = str(block.get("_band_key") or "")
                if band_key in used_blocks:
                    continue
                start_col = int(block.get("start_col") or 0)
                if start_col in used_cols:
                    continue
                score = _header_label_score(label, block.get("text"))
                # 上层合并表头略优先长标签（桩号/位置），避免被短编号列抢走语义字段。
                if int(block.get("_band_row") or 0) < row_idx and len(normalize_text(label)) >= 2:
                    if score >= 0.72:
                        score = min(1.0, score + 0.01)
                if score > best_field_score:
                    best_field_score = score
                    best_block = block
            if best_block is not None and best_field_score >= 0.72:
                start_col = int(best_block.get("start_col") or 0)
                used_blocks.add(str(best_block.get("_band_key") or ""))
                used_cols.add(start_col)
                row_columns[name] = {
                    "col": start_col,
                    "labelRange": best_block.get("range"),
                    "label": label,
                    "headerText": best_block.get("text"),
                    "score": round(best_field_score, 3),
                    "headerBandRow": best_block.get("_band_row"),
                }
                row_score += best_field_score
        if len(row_columns) < 3:
            continue
        avg_score = row_score / max(len(row_columns), 1)
        rank = len(row_columns) + avg_score
        best_rank = len(best_columns) + best_score
        if rank > best_rank:
            best_row = row_idx
            best_columns = row_columns
            best_score = avg_score

    return sheet, rows, best_row, best_columns


def _subtable_data_row_values(
    rows: dict[int, list[Dict[str, Any]]],
    row_idx: int,
    columns_by_field: dict[str, Dict[str, Any]],
) -> tuple[dict[str, Any], list[Dict[str, Any]]]:
    blocks = rows.get(row_idx, [])
    row: dict[str, Any] = {}
    details: list[Dict[str, Any]] = []
    for field_name, column_info in columns_by_field.items():
        value, value_range = _block_value_at_column(blocks, int(column_info.get("col") or 0))
        if value not in (None, "") and not _looks_like_form_code_text(value):
            row[field_name] = value
        elif _looks_like_form_code_text(value):
            value = None
            value_range = value_range
        details.append({
            "key": field_name,
            "table": "sub",
            "value": value if value not in (None, "") else None,
            "confidence": min(0.94, max(float(column_info.get("score") or 0.0), 0.88)),
            "bindingType": "schema_subtable_matrix",
            "label": column_info.get("label"),
            "labelRange": column_info.get("labelRange"),
            "valueRange": value_range,
            "rowIndex": row_idx,
            "isNullSlot": value in (None, ""),
        })
    return row, details


def build_schema_subtable_matrix_seed(
    mapping: Dict[str, Any],
    workbook_snapshot: WorkbookSnapshot | None,
) -> Dict[str, Any]:
    """按 schema 子表字段匹配 Excel 表头，并逐行生成 subTableData。"""
    sheet, rows, header_row, columns_by_field = _find_subtable_header(mapping, workbook_snapshot)
    if sheet is None or not header_row or len(columns_by_field) < 3:
        return _empty_rule_seed()

    data = {"mainTableData": {}, "subTableData": []}
    locked_sub_fields = set(columns_by_field.keys())
    locked_paths: list[str] = []
    details: list[Dict[str, Any]] = []
    blank_rows = 0
    max_scan_row = min(int(getattr(sheet, "max_row", 0) or 0), header_row + 500)
    for row_idx in range(header_row + 1, max_scan_row + 1):
        row, row_details = _subtable_data_row_values(rows, row_idx, columns_by_field)
        if not row:
            blank_rows += 1
            if blank_rows >= 2:
                break
            continue
        blank_rows = 0
        data["subTableData"].append(row)
        output_index = len(data["subTableData"]) - 1
        for detail in row_details:
            detail["outputIndex"] = output_index
            details.append(detail)
            locked_paths.append(f"subTableData[{output_index}].{detail.get('key')}")

    if not data["subTableData"]:
        return _empty_rule_seed()

    print(
        f"[日志] schema 子表矩阵提取: 工作表={sheet.title}, 表头行={header_row}, "
        f"匹配字段={len(columns_by_field)}, 数据行数={len(data['subTableData'])}"
    )
    return {
        "data": data,
        "lockedMainFields": [],
        "lockedSubFields": sorted(locked_sub_fields),
        "lockedPaths": locked_paths,
        "details": details,
        "summary": {
            "lockedMain": 0,
            "lockedSub": len(locked_sub_fields),
            "lockedTotal": len(locked_sub_fields),
            "lockedNullSlots": _locked_null_slot_count(details),
            "subRows": len(data["subTableData"]),
        },
    }


def _is_error_cell_value(value: Any) -> bool:
    text = str(value or "").strip()
    if not text:
        return False
    return bool(re.fullmatch(r"#(?:REF|N/A|VALUE|DIV/0|NAME|NULL|NUM|GETTING_DATA)!", text, re.IGNORECASE))


def _looks_like_number_token(value: Any) -> bool:
    text = str(value or "").strip().replace(",", "")
    if not text:
        return False
    if text in {"/", "-", chr(0x2014), chr(0x2013), "\\"}:
        return True
    number = r"[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?%?"
    if re.fullmatch(number, text):
        return True
    return bool(re.fullmatch(rf"{number}(?:[-~～至到]{number})+", text))


def _field_meta_by_name(
    mapping: Dict[str, Any],
    main_field_hints: list[Dict[str, Any]] | None,
) -> dict[str, Dict[str, Any]]:
    hints = _hint_by_field(main_field_hints)
    result: dict[str, Dict[str, Any]] = {}
    for field in mapping.get("main_fields") or []:
        name = _field_name(field)
        if not name:
            continue
        meta = dict(field)
        hint = hints.get(name) or {}
        if hint.get("label") and not meta.get("label"):
            meta["label"] = hint.get("label")
        if hint.get("type") and not meta.get("type"):
            meta["type"] = hint.get("type")
        result[name] = meta
    return result


def _value_compatible_for_field(field: Dict[str, Any] | None, value: Any) -> bool:
    if value in (None, ""):
        return True
    if _is_error_cell_value(value):
        return False
    field = field or {}
    field_type = str(field.get("type") or "").lower()
    text = str(value or "").strip()
    if not _field_value_kind_compatible(field, value, field.get("label")):
        return False
    if field_type == "number":
        if _looks_like_number_token(text):
            return True
        # 配合比中的斜杠/短横占位允许保留。
        if text in {"/", "-", chr(0x2014), chr(0x2013), "\\"}:
            return True
        return False
    # 文本字段不应把配合比纯剂量数字高置信锁定到品牌/型号/编号类字段。
    if field_type in {"", "text", "input-text", "input"} and _looks_like_number_token(text) and re.search(r"\d", text):
        label = normalize_text(field.get("label") or "")
        if any(token in label for token in ("品牌", "型号", "批号", "检验", "检测", "单号", "报告")):
            return False
    return True


def _row_has_mostly_numeric_values(sheet, row_idx: int, columns: list[int]) -> bool:
    values = [_sheet_value(sheet, row_idx, col_idx) for col_idx in columns]
    non_empty = [value for value in values if value not in (None, "")]
    if len(non_empty) < 2:
        return False
    numeric_hits = sum(1 for value in non_empty if _looks_like_number_token(value) or value in {"/", "-", chr(0x2014), chr(0x2013)})
    return numeric_hits >= max(2, int(len(non_empty) * 0.6))


def _detect_horizontal_value_rows(sheet, header_row: int, columns: list[int]) -> list[int]:
    """Find consecutive value rows under a horizontal header row."""
    if header_row < 1 or not columns:
        return []
    rows: list[int] = []
    for offset in range(1, 4):
        row_idx = header_row + offset
        if row_idx > sheet.max_row:
            break
        if not _row_has_mostly_numeric_values(sheet, row_idx, columns):
            # Allow a single blank/error row between design/construction blocks.
            if rows and offset == 2:
                continue
            if rows:
                break
            continue
        rows.append(row_idx)
        if len(rows) >= 2:
            break
    return rows


def _collect_same_label_header_columns(
    sheet,
    header_row: int,
    groups: dict[str, Dict[str, Any]],
) -> dict[str, list[int]]:
    """Map each group prefix to all matching header columns on the header row (left-to-right)."""
    columns_by_prefix: dict[str, list[int]] = {prefix: [] for prefix in groups}
    # Prefer concrete material headers over brand/model/report families.
    def group_priority(prefix: str) -> tuple[int, int]:
        label = normalize_text((groups.get(prefix) or {}).get("label") or "")
        soft = 1 if any(token in label for token in ("品牌", "型号", "批号", "检验", "检测", "单号", "报告")) else 0
        return (soft, -len(label))

    ordered_prefixes = sorted(groups.keys(), key=group_priority)
    for col_idx, value in _row_cells(sheet, header_row):
        best_prefix = None
        best_score = 0.0
        best_rank = (9, 0)
        for prefix in ordered_prefixes:
            group = groups[prefix]
            score = _header_match_score(group.get("label") or "", value)
            if score < 0.9:
                continue
            rank = group_priority(prefix)
            if score > best_score or (score == best_score and rank < best_rank):
                best_prefix = prefix
                best_score = score
                best_rank = rank
        if best_prefix:
            columns_by_prefix[best_prefix].append(col_idx)
    return {prefix: cols for prefix, cols in columns_by_prefix.items() if cols}


def _indexed_field_order_key(field_name: str, field_meta: dict[str, Dict[str, Any]]) -> tuple[int, int, str]:
    """Order indexed fields by label number first, then field suffix."""
    meta = field_meta.get(field_name) or {}
    label = str(meta.get("label") or field_name)
    nums = [int(item) for item in re.findall(r"\d+", label)]
    _prefix, index = split_name_suffix(field_name)
    primary = nums[0] if nums else (index or 0)
    return (primary, index or 0, field_name)


def _assign_horizontal_field_columns(
    groups: dict[str, Dict[str, Any]],
    columns_by_prefix: dict[str, list[int]],
    value_rows: list[int],
    field_meta: dict[str, Dict[str, Any]] | None = None,
) -> dict[str, tuple[int, int]]:
    """
    Assign (row, col) for indexed main fields from a horizontal header matrix.

    Same-row dual zones (设计配合比 | 施工配合比) use left-to-right columns.
    Multi-size headers (碎石5～10mm / 10～20mm / ...) map by label number order.
    """
    assignments: dict[str, tuple[int, int]] = {}
    field_meta = field_meta or {}
    if not value_rows:
        return assignments

    for prefix, group in groups.items():
        cols = list(columns_by_prefix.get(prefix) or [])
        if not cols:
            continue
        field_names = [
            field_name
            for _index, field_name in sorted((group.get("fields") or {}).items())
        ]
        field_names.sort(key=lambda name: _indexed_field_order_key(name, field_meta))
        if not field_names:
            continue

        # One header column, multiple value rows: Water1/Water2 stacked vertically under one header.
        if len(cols) == 1 and len(value_rows) >= 1:
            col_idx = cols[0]
            for offset, field_name in enumerate(field_names):
                if offset >= len(value_rows):
                    break
                assignments[field_name] = (value_rows[offset], col_idx)
            continue

        # Multiple header columns: walk columns left-to-right, then next value row.
        if len(cols) >= 2:
            cursor = 0
            for row_idx in value_rows:
                for col_idx in cols:
                    if cursor >= len(field_names):
                        break
                    assignments[field_names[cursor]] = (row_idx, col_idx)
                    cursor += 1
                if cursor >= len(field_names):
                    break
            continue

    return assignments


def build_schema_repeating_main_seed(
    mapping: Dict[str, Any],
    workbook_snapshot: WorkbookSnapshot | None,
    main_field_hints: list[Dict[str, Any]] | None = None,
) -> Dict[str, Any]:
    sheet = workbook_snapshot.first_sheet if workbook_snapshot is not None else None
    if sheet is None:
        return _empty_rule_seed()

    groups = _main_indexed_groups(mapping, main_field_hints)
    if len(groups) < 2:
        return _empty_rule_seed()

    header_row, columns_by_prefix = _match_header_columns(sheet, groups)
    if not header_row:
        return _empty_rule_seed()

    field_meta = _field_meta_by_name(mapping, main_field_hints)
    data = {"mainTableData": {}, "subTableData": []}
    locked_fields: set[str] = set()
    locked_paths: list[str] = []
    details: list[Dict[str, Any]] = []
    max_index = max(max(group["fields"].keys()) for group in groups.values() if group.get("fields"))
    first_value_col = min(columns_by_prefix.values())
    unbound_prefixes = [prefix for prefix in groups if prefix not in columns_by_prefix]
    index_col = _find_index_column(sheet, header_row, first_value_col, max_index) if len(unbound_prefixes) == 1 else 0
    if index_col:
        columns_by_prefix[unbound_prefixes[0]] = index_col

    def add_value(field_name: str, value: Any, row_idx: int, col_idx: int, source: str) -> None:
        field = field_meta.get(field_name)
        if value not in (None, "") and _looks_like_form_code_text(value):
            return
        if not _value_compatible_for_field(field, value):
            return
        is_empty = value in (None, "")
        # seed 只产候选，不直接锁定。
        details.append({
            "key": field_name,
            "table": "main",
            "value": None if is_empty else value,
            "confidence": 0.9,
            "bindingType": source,
            "valueRange": sheet.cell(row_idx, col_idx).coordinate,
            "sheetName": sheet.title,
            "isNullSlot": is_empty,
        })

    all_header_cols = sorted(set(columns_by_prefix.values()))
    horizontal_value_rows = _detect_horizontal_value_rows(sheet, header_row, all_header_cols)
    horizontal_mode = False
    multi_label_columns = _collect_same_label_header_columns(sheet, header_row, groups)
    # Only treat as horizontal matrix when the same family label repeats across columns
    # (design/construction zones or multi-size headers). Single-column families with many
    # value rows stay in vertical mode (Climate1..N / DayTimes1..N).
    has_repeated_header_family = any(len(cols) >= 2 for cols in multi_label_columns.values())
    if horizontal_value_rows and has_repeated_header_family:
        horizontal_assignments = _assign_horizontal_field_columns(
            groups, multi_label_columns, horizontal_value_rows, field_meta
        )
        if len(horizontal_assignments) >= 4:
            horizontal_mode = True
            for field_name, (row_idx, col_idx) in horizontal_assignments.items():
                add_value(
                    field_name,
                    _sheet_value(sheet, row_idx, col_idx),
                    row_idx,
                    col_idx,
                    "schema_repeating_main_horizontal",
                )

    if not horizontal_mode:
        for prefix, group in groups.items():
            col_idx = columns_by_prefix.get(prefix)
            if not col_idx:
                continue
            consecutive_misses = 0
            for index, field_name in sorted(group["fields"].items()):
                row_idx = header_row + index
                if row_idx > sheet.max_row:
                    break
                value = _sheet_value(sheet, row_idx, col_idx)
                # Stop vertical scan after blank/header-like breaks so material sections
                # under mix tables are not consumed as indexed values.
                if value in (None, "") or _is_error_cell_value(value):
                    consecutive_misses += 1
                    if consecutive_misses >= 1 and index > 1:
                        break
                    continue
                if not _value_compatible_for_field(field_meta.get(field_name), value):
                    consecutive_misses += 1
                    if consecutive_misses >= 1:
                        break
                    continue
                consecutive_misses = 0
                add_value(field_name, value, row_idx, col_idx, "schema_repeating_main")

    # 重复字段族候选太少时不输出，避免碎片噪声。
    if len(details) < 4:
        return _empty_rule_seed()

    return {
        "data": {"mainTableData": {}, "subTableData": []},
        "lockedMainFields": [],
        "lockedSubFields": [],
        "lockedPaths": [],
        "details": details,
        "summary": {
            "candidateMain": len(details),
            "lockedMain": 0,
            "lockedSub": 0,
            "lockedTotal": 0,
        },
    }


# 统一置信门槛：高置信本地锁定，中置信留给 LLM，低置信丢弃。
# 赋值准确性优先：宁可不锁，也不用模糊高分强锁。
LOCAL_LOCK_CONFIDENCE = 0.86
LLM_CANDIDATE_MIN_CONFIDENCE = 0.70
LOCAL_LOCK_SCORE_GAP = 0.08
LOCAL_LOCK_HARD_GAP = 0.03  # 分差极小且双方都高时，强制不本地锁


def _detail_confidence(detail: Dict[str, Any]) -> float:
    try:
        if detail.get("score") is not None:
            return float(detail.get("score") or 0.0)
        return float(detail.get("confidence") or 0.0)
    except Exception:
        return 0.0


def _detail_is_null_slot(detail: Dict[str, Any]) -> bool:
    return bool(detail.get("isNullSlot")) and detail.get("value") in (None, "")


def _detail_value_range(detail: Dict[str, Any]) -> str:
    return str(detail.get("valueRange") or "").strip()


def _detail_source(detail: Dict[str, Any]) -> str:
    return str(detail.get("bindingType") or detail.get("source") or "")


def _source_stability_rank(source: str) -> int:
    return {
        "schema_subtable_matrix": 6,
        "schema_axis_pair_main": 5,
        "schema_repeating_main_horizontal": 5,
        "schema_repeating_main": 4,
        "schema_row_key_value_main": 3,
        "schema_label_value_main": 3,
        "key_value": 3,
        "long_text": 2,
        "matrix_header": 2,
    }.get(str(source or ""), 1)


def _clamp_score(score: float) -> float:
    if score < 0.0:
        return 0.0
    if score > 0.99:
        return 0.99
    return round(score, 4)


def _rescore_candidate(detail: Dict[str, Any]) -> Dict[str, Any]:
    """确定性重打分：几何/语义/来源/冲突风险。seed 原始 confidence 仅作初值。"""
    item = dict(detail)
    base = 0.0
    try:
        base = float(detail.get("confidence") or 0.0)
    except Exception:
        base = 0.0
    score = base
    value = item.get("value")
    source = _detail_source(item)
    value_range = _detail_value_range(item)
    label_range = str(item.get("labelRange") or "").strip()
    penalties: list[str] = []
    bonuses: list[str] = []

    # 硬性语义：这些值不该高置信锁定。
    if value not in (None, "") and _looks_like_form_code_text(value):
        item["score"] = 0.0
        item["scoreReasons"] = ["行政表号"]
        item["confidence"] = 0.0
        return item
    if value not in (None, "") and _looks_like_axis_header_text(value):
        item["score"] = 0.0
        item["scoreReasons"] = ["坐标轴表头"]
        item["confidence"] = 0.0
        return item
    if value not in (None, "") and _looks_like_empty_form_label(value):
        score -= 0.35
        penalties.append("空签名/标签槽")
    if value not in (None, "") and _looks_like_field_label_text(value):
        score -= 0.28
        penalties.append("疑似字段标签")
    if value not in (None, "") and _is_unit_text(value):
        score -= 0.35
        penalties.append("单位文本")
    if value not in (None, "") and _is_error_cell_value(value):
        score = 0.0
        penalties.append("Excel错误值")

    # 几何证据：有坐标/标签坐标更稳。
    if value_range:
        score += 0.03
        bonuses.append("有值坐标")
    else:
        score -= 0.08
        penalties.append("缺值坐标")
    if label_range:
        score += 0.02
        bonuses.append("有标签坐标")

    # 来源稳定性微调（结构证据优先于弱邻近）。
    rank = _source_stability_rank(source)
    if rank >= 5:
        score += 0.03
        bonuses.append("结构证据来源")
    elif rank <= 1:
        score -= 0.04
        penalties.append("弱来源")

    # 空槽：必须有坐标，且不额外加分。
    if _detail_is_null_slot(item):
        if not value_range:
            score -= 0.2
            penalties.append("空槽缺坐标")
        else:
            # 空槽锁定更保守，压一点分。
            score -= 0.02

    # 非空值基本加分。
    if value not in (None, "") and not _detail_is_null_slot(item):
        score += 0.01

    # 长串拼接文本不像单元格业务值。
    text = str(value or "").strip()
    if text and (len(text) > 48 or text.count(" ") >= 3):
        score -= 0.2
        penalties.append("疑似整行拼接")

    score = _clamp_score(score)
    item["score"] = score
    item["confidence"] = score  # 后续决策统一读 confidence/score
    item["baseConfidence"] = base
    item["scoreReasons"] = bonuses + penalties
    return item


def _detail_priority(detail: Dict[str, Any]) -> tuple:
    """同字段冲突时的排序：重打分 > 非空值 > 有坐标 > 来源稳定性。"""
    source = _detail_source(detail)
    source_rank = _source_stability_rank(source)
    has_value = 1 if detail.get("value") not in (None, "") or _detail_is_null_slot(detail) else 0
    has_range = 1 if _detail_value_range(detail) else 0
    return (
        _detail_confidence(detail),
        has_value,
        has_range,
        source_rank,
    )


def _collect_seed_candidates(*seeds: Dict[str, Any]) -> list[Dict[str, Any]]:
    """把各 seed 的 details 统一收成候选；不再依赖后写覆盖。"""
    candidates: list[Dict[str, Any]] = []
    for seed_index, seed in enumerate(seeds):
        if not isinstance(seed, dict):
            continue
        seed_details = seed.get("details") or []
        if not isinstance(seed_details, list):
            continue
        for detail in seed_details:
            if not isinstance(detail, dict):
                continue
            key = str(detail.get("key") or "").strip()
            if not key:
                continue
            table = str(detail.get("table") or "main").strip() or "main"
            item = dict(detail)
            item["key"] = key
            item["table"] = table
            item["seedIndex"] = seed_index
            item["candidateSource"] = _detail_source(detail)
            item = _rescore_candidate(item)
            if float(item.get("score") or 0.0) <= 0.0 and item.get("value") not in (None, ""):
                # 重打分为0的脏值直接不进候选池。
                continue
            candidates.append(item)
    return candidates


def _candidate_equivalence_key(item: Dict[str, Any]) -> tuple:
    value = item.get("value")
    value_text = "" if value is None else str(value).strip()
    return (
        value_text,
        _detail_value_range(item),
        str(item.get("labelRange") or "").strip(),
        bool(_detail_is_null_slot(item)),
    )


def _dedupe_equivalent_candidates(items: list[Dict[str, Any]]) -> list[Dict[str, Any]]:
    groups: dict[tuple, Dict[str, Any]] = {}
    source_groups: dict[tuple, set[str]] = {}
    for item in items:
        key = _candidate_equivalence_key(item)
        current = groups.get(key)
        if current is None or _detail_priority(item) > _detail_priority(current):
            groups[key] = dict(item)
        source = _detail_source(item)
        if source:
            source_groups.setdefault(key, set()).add(source)

    result: list[Dict[str, Any]] = []
    for key, item in groups.items():
        sources = sorted(source_groups.get(key) or [])
        if len(sources) > 1:
            merged = dict(item)
            merged["mergedSources"] = sources
            reasons = list(merged.get("scoreReasons") or [])
            if "多来源同值同坐标" not in reasons:
                reasons.append("多来源同值同坐标")
            merged["scoreReasons"] = reasons
            result.append(merged)
        else:
            result.append(item)
    return sorted(result, key=_detail_priority, reverse=True)


def _decide_main_field_candidates(
    field_key: str,
    field_candidates: list[Dict[str, Any]],
) -> Dict[str, Any]:
    ordered = sorted(field_candidates, key=_detail_priority, reverse=True)
    best = ordered[0]
    best_score = _detail_confidence(best)
    second_score = _detail_confidence(ordered[1]) if len(ordered) > 1 else 0.0
    score_gap = best_score - second_score if len(ordered) > 1 else best_score

    # 空槽需要更高置信，避免把“找不到值”误锁成空。
    if _detail_is_null_slot(best):
        if best_score >= LOCKED_NULL_SLOT_CONFIDENCE and _detail_value_range(best):
            return {
                "action": "lock",
                "selected": best,
                "reason": "高置信空槽位锁定",
                "scoreGap": round(score_gap, 4),
            }
        if best_score >= LLM_CANDIDATE_MIN_CONFIDENCE:
            return {
                "action": "llm",
                "selected": best,
                "reason": "空槽位置信不足，留给低置信裁决",
                "scoreGap": round(score_gap, 4),
            }
        return {
            "action": "drop",
            "selected": best,
            "reason": "空槽位置信过低",
            "scoreGap": round(score_gap, 4),
        }

    if best.get("value") in (None, ""):
        return {
            "action": "drop",
            "selected": best,
            "reason": "候选无有效值",
            "scoreGap": round(score_gap, 4),
        }

    # 唯一候选且高置信 → 锁定。
    if best_score >= LOCAL_LOCK_CONFIDENCE and len(ordered) == 1:
        return {
            "action": "lock",
            "selected": best,
            "reason": "唯一高置信候选锁定",
            "scoreGap": round(score_gap, 4),
        }

    # 多候选：必须分差足够，且第二名不能同属高置信胶着。
    if best_score >= LOCAL_LOCK_CONFIDENCE:
        if score_gap >= LOCAL_LOCK_SCORE_GAP:
            return {
                "action": "lock",
                "selected": best,
                "reason": "高置信且分差足够锁定",
                "scoreGap": round(score_gap, 4),
            }
        if second_score < LLM_CANDIDATE_MIN_CONFIDENCE:
            return {
                "action": "lock",
                "selected": best,
                "reason": "高置信且竞争者过低锁定",
                "scoreGap": round(score_gap, 4),
            }
        if score_gap < LOCAL_LOCK_HARD_GAP and second_score >= LOCAL_LOCK_CONFIDENCE:
            return {
                "action": "llm",
                "selected": best,
                "reason": "多候选高分胶着，不本地强锁",
                "scoreGap": round(score_gap, 4),
            }
        # 分差中等：仍优先本地锁（准确性与召回平衡），但要求 best 明显高于 LLM 门槛。
        if score_gap >= LOCAL_LOCK_HARD_GAP and best_score >= (LOCAL_LOCK_CONFIDENCE + 0.02):
            return {
                "action": "lock",
                "selected": best,
                "reason": "高置信优势候选锁定",
                "scoreGap": round(score_gap, 4),
            }

    if best_score >= LLM_CANDIDATE_MIN_CONFIDENCE:
        return {
            "action": "llm",
            "selected": best,
            "reason": "中置信或存在竞争，留给 LLM",
            "scoreGap": round(score_gap, 4),
        }

    return {
        "action": "drop",
        "selected": best,
        "reason": "置信过低",
        "scoreGap": round(score_gap, 4),
    }


def _choose_subtable_seed(*seeds: Dict[str, Any]) -> Dict[str, Any] | None:
    """子表矩阵以整块结构为准：选行数最多、锁定字段最多的 seed。"""
    best = None
    best_score = (-1, -1, -1)
    for seed in seeds:
        if not isinstance(seed, dict):
            continue
        seed_data = seed.get("data") if isinstance(seed.get("data"), dict) else {}
        sub_rows = seed_data.get("subTableData") if isinstance(seed_data.get("subTableData"), list) else []
        if not sub_rows:
            continue
        locked_sub = len(seed.get("lockedSubFields") or [])
        filled = 0
        for row in sub_rows:
            if isinstance(row, dict):
                filled += sum(1 for value in row.values() if value not in (None, ""))
        score = (len(sub_rows), locked_sub, filled)
        if score > best_score:
            best_score = score
            best = seed
    return best


def _llm_rejection_reason_for_field(
    field_key: str,
    field_by_name: dict[str, Dict[str, Any]],
    hints: dict[str, Dict[str, Any]],
    group_sizes: dict[str, int],
    indexed_group_cutoff: int,
) -> str | None:
    if not field_by_name:
        return None
    field = field_by_name.get(field_key)
    if field is None:
        return "字段不在schema"
    if _is_llm_excluded_type(field):
        return "字段类型不适合LLM"
    label = _meaningful_label(field, hints) or str(field.get("label") or "").strip()
    if not label:
        return "缺少有效标签"
    if _is_weak_llm_label(label):
        return "标签过弱"
    prefix, index = split_name_suffix(field_key)
    if index is not None and group_sizes.get(prefix, 0) >= indexed_group_cutoff:
        return "大批量重复字段"
    return None


def decide_schema_rule_candidates(
    *seeds: Dict[str, Any],
    mapping: Dict[str, Any] | None = None,
    main_field_hints: list[Dict[str, Any]] | None = None,
) -> Dict[str, Any]:
    """通用裁决层：候选聚合 → 按字段竞争决策 → 输出锁定 seed。"""
    candidates = _collect_seed_candidates(*seeds)
    main_groups: dict[str, list[Dict[str, Any]]] = {}
    decision_log: list[Dict[str, Any]] = []
    source_main_fields = [
        field
        for field in (mapping or {}).get("main_fields") or []
        if isinstance(field, dict) and _field_name(field)
    ]
    field_by_name = {_field_name(field): field for field in source_main_fields}
    hints = _hint_by_field(main_field_hints)
    group_sizes = _indexed_group_sizes(source_main_fields)
    large_form = len(source_main_fields) >= 80
    indexed_group_cutoff = 4 if large_form else 6
    llm_rejected_reasons: dict[str, int] = {}

    for item in candidates:
        if str(item.get("table") or "main") != "main":
            continue
        # 行政表号候选一律丢弃，不进入字段竞争。
        if item.get("value") not in (None, "") and _looks_like_form_code_text(item.get("value")):
            decision_log.append({
                "key": str(item.get("key") or ""),
                "table": "main",
                "action": "drop",
                "reason": "行政表号不是业务值",
                "confidence": _detail_confidence(item),
                "value": item.get("value"),
                "valueRange": item.get("valueRange"),
                "source": _detail_source(item),
                "candidateCount": 1,
            })
            continue
        key = str(item.get("key") or "")
        if not key:
            continue
        main_groups.setdefault(key, []).append(item)

    for key, items in list(main_groups.items()):
        main_groups[key] = _dedupe_equivalent_candidates(items)

    data = {"mainTableData": {}, "subTableData": []}
    locked_main: set[str] = set()
    locked_sub: set[str] = set()
    locked_paths: list[str] = []
    locked_details: list[Dict[str, Any]] = []
    llm_main_candidates: list[Dict[str, Any]] = []

    # 同格占用：同一 valueRange 被多字段候选争抢时，仅保留各字段最优，并压低非独占候选。
    range_owners: dict[str, list[tuple[str, float]]] = {}
    for key, items in main_groups.items():
        for item in items:
            vr = _detail_value_range(item)
            if not vr:
                continue
            range_owners.setdefault(vr, []).append((key, _detail_confidence(item)))
    contested_ranges = {
        vr for vr, owners in range_owners.items()
        if len({field for field, _ in owners}) >= 2
    }
    if contested_ranges:
        for key, items in main_groups.items():
            adjusted: list[Dict[str, Any]] = []
            for item in items:
                vr = _detail_value_range(item)
                if vr and vr in contested_ranges:
                    # 非独占格子降权，避免两字段同时高置信锁同一格。
                    item = dict(item)
                    item["score"] = _clamp_score(_detail_confidence(item) - 0.06)
                    item["confidence"] = item["score"]
                    reasons = list(item.get("scoreReasons") or [])
                    reasons.append("同格多字段争抢")
                    item["scoreReasons"] = reasons
                adjusted.append(item)
            main_groups[key] = adjusted

    for key in sorted(main_groups.keys()):
        decision = _decide_main_field_candidates(key, main_groups[key])
        selected = decision.get("selected") or {}
        action = str(decision.get("action") or "drop")
        effective_action = action
        effective_reason = decision.get("reason")
        llm_reject_reason = None
        if action == "llm":
            llm_reject_reason = _llm_rejection_reason_for_field(
                key,
                field_by_name,
                hints,
                group_sizes,
                indexed_group_cutoff,
            )
            if llm_reject_reason:
                effective_action = "drop"
                effective_reason = f"不进入LLM：{llm_reject_reason}"
                _skip_reason_add(llm_rejected_reasons, llm_reject_reason)

        decision_log.append({
            "key": key,
            "table": "main",
            "action": effective_action,
            "reason": effective_reason,
            "originalAction": action if effective_action != action else None,
            "llmRejectReason": llm_reject_reason,
            "scoreGap": decision.get("scoreGap"),
            "confidence": _detail_confidence(selected),
            "baseConfidence": selected.get("baseConfidence"),
            "scoreReasons": selected.get("scoreReasons") or [],
            "value": selected.get("value"),
            "valueRange": selected.get("valueRange"),
            "source": _detail_source(selected),
            "candidateCount": len(main_groups[key]),
        })
        if effective_action != "lock":
            if effective_action == "llm":
                ordered_cands = sorted(main_groups[key], key=_detail_priority, reverse=True)
                llm_main_candidates.append({
                    "field": key,
                    "selected": selected,
                    "candidates": ordered_cands,
                    "reason": effective_reason,
                    "scoreGap": decision.get("scoreGap"),
                })
            continue

        locked_main.add(key)
        locked_paths.append(f"mainTableData.{key}")
        locked_details.append(selected)
        if _detail_is_null_slot(selected):
            # 空槽锁定只占字段锁，不写假值。
            continue
        data["mainTableData"][key] = selected.get("value")

    sub_seed = _choose_subtable_seed(*seeds)
    if sub_seed is not None:
        seed_data = sub_seed.get("data") if isinstance(sub_seed.get("data"), dict) else {}
        sub_rows = seed_data.get("subTableData") if isinstance(seed_data.get("subTableData"), list) else []
        data["subTableData"] = sub_rows
        locked_sub = set(sub_seed.get("lockedSubFields") or [])
        locked_paths.extend(sub_seed.get("lockedPaths") or [])
        for detail in sub_seed.get("details") or []:
            if isinstance(detail, dict):
                locked_details.append(detail)
        decision_log.append({
            "key": "__subTable__",
            "table": "sub",
            "action": "lock",
            "reason": "选择最完整子表矩阵候选",
            "confidence": 0.94,
            "value": f"rows={len(sub_rows)}",
            "source": "schema_subtable_matrix",
            "candidateCount": 1,
        })

    locked_null_slots = _locked_null_slot_count(locked_details)
    return {
        "data": data,
        "lockedMainFields": sorted(locked_main),
        "lockedSubFields": sorted(locked_sub),
        "lockedPaths": locked_paths,
        "details": locked_details,
        "decisionLog": decision_log,
        "llmMainCandidates": llm_main_candidates,
        "candidatePool": candidates,
        "summary": {
            "lockedMain": len(locked_main),
            "lockedSub": len(locked_sub),
            "lockedTotal": len(locked_main) + len(locked_sub),
            "lockedNullSlots": locked_null_slots,
            "mainCandidateFields": len(main_groups),
            "llmCandidateFields": len(llm_main_candidates),
            "llmRejectedFields": sum(llm_rejected_reasons.values()),
            "llmRejectedReasons": llm_rejected_reasons,
            "droppedFields": sum(1 for item in decision_log if item.get("action") == "drop"),
        },
    }


def merge_schema_rule_seeds(
    *seeds: Dict[str, Any],
    mapping: Dict[str, Any] | None = None,
    main_field_hints: list[Dict[str, Any]] | None = None,
) -> Dict[str, Any]:
    """兼容入口：内部改为统一候选裁决，避免后写覆盖。"""
    return decide_schema_rule_candidates(*seeds, mapping=mapping, main_field_hints=main_field_hints)

def _meaningful_label(field: Dict[str, Any], hints: dict[str, Dict[str, Any]]) -> str:
    name = _field_name(field)
    hint_label = str((hints.get(name) or {}).get("label") or "").strip()
    field_label = str(field.get("label") or "").strip()
    label = hint_label or field_label
    normalized = normalize_text(label)
    if not normalized or "${" in label or normalized.isdigit() or len(normalized) < 2:
        return ""
    return label


def _indexed_group_sizes(fields: list[Dict[str, Any]]) -> dict[str, int]:
    sizes: dict[str, int] = {}
    for field in fields:
        prefix, index = split_name_suffix(_field_name(field))
        if index is None:
            continue
        sizes[prefix] = sizes.get(prefix, 0) + 1
    return sizes


def _field_for_llm(field: Dict[str, Any], label: str) -> Dict[str, Any]:
    result = deepcopy(field)
    result["label"] = label
    return result


def _skip_reason_add(skip_reasons: dict[str, int], reason: str) -> None:
    skip_reasons[reason] = skip_reasons.get(reason, 0) + 1


def _is_llm_excluded_type(field: Dict[str, Any]) -> bool:
    field_type = str(field.get("type") or "").lower()
    return field_type in {
        "checkbox",
        "select",
        "select-text",
        "argument-select",
        "input-tag",
        "picker-custom",
        "radios",
        "radio",
    }


def _is_weak_llm_label(label: str) -> bool:
    normalized = normalize_text(label)
    if not normalized:
        return True
    if len(normalized) <= 2:
        return True
    weak_patterns = (
        r"^日期[a-z]?$",
        r"^时间\d+$",
        r"^单位\d+$",
        r"^平均值?$",
        r"^差\d+$",
        r"^读数\d+$",
        r"^状态\d+$",
        r"^符号\d+$",
    )
    return any(re.match(pattern, normalized) for pattern in weak_patterns)


def _number_tokens(value: Any) -> list[str]:
    return re.findall(r"\d+", normalize_text(value))


def _numbers_compatible(label: str, evidence_text: str) -> bool:
    label_numbers = _number_tokens(label)
    if not label_numbers:
        return True
    evidence_numbers = set(_number_tokens(evidence_text))
    return all(number in evidence_numbers for number in label_numbers)


def _looks_like_only_number(value: Any) -> bool:
    return bool(re.fullmatch(r"\d+", normalize_text(value)))


def _looks_like_field_label_text(value: Any) -> bool:
    """识别另一个字段标签本身，避免把邻近标签误当候选值。"""
    text = str(value or "").strip()
    if not text:
        return False
    if _looks_like_empty_form_label(text):
        return True
    value_norm = normalize_text(text)
    if not value_norm:
        return False
    # 表头常见形态：中文标签 + 单位括号，例如 气温（℃）、深度（m）。
    if re.fullmatch(r"[\u4e00-\u9fffA-Za-z]{1,16}[（(][^）)]{1,12}[）)]", text.strip()) and not re.search(r"\d", text):
        return True
    # 纯标签短语且带常见标签后缀，通常不是填写值。
    if re.fullmatch(r"[\u4e00-\u9fffA-Za-z]{2,24}", value_norm) and not re.search(r"\d", value_norm):
        if re.search(r"(编号|名称|日期|时间|单位|方法|部位|里程|标高|规格|强度|用量|型号|批号|报告|气候|气温|温度|湿度)$", value_norm):
            return True
    return False


def _looks_like_form_code_text(value: Any) -> bool:
    """识别独立行政表号，例如 施表46、测表10。"""
    normalized = normalize_text(value)
    if not normalized:
        return False
    return bool(re.fullmatch(r"[\u4e00-\u9fff]{0,3}表\d+[a-z]?", normalized))


def _looks_like_axis_header_text(value: Any) -> bool:
    text = str(value or "").strip()
    if not text:
        return False
    return bool(re.fullmatch(r"(?:△|Δ|δ)?[XYZxyz](?:[′'’]?)", text))


def _looks_like_report_code_text(value: Any) -> bool:
    text = str(value or "").strip()
    if not text:
        return False
    # 常见检验/报告编号：含字母、数字、连字符，长度适中。
    if re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_\-/.]{4,}", text) and re.search(r"\d", text) and re.search(r"[A-Za-z]", text):
        return True
    return False


def _looks_like_datetime_text(value: Any) -> bool:
    text = str(value or "").strip()
    if not text:
        return False
    if re.search(r"\d{4}[-/年.]\d{1,2}[-/月.]\d{1,2}", text):
        return True
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}(?::\d{2})?)?", text):
        return True
    if re.fullmatch(r"\d{1,2}:\d{2}(?::\d{2})?", text):
        return True
    return False


def _infer_candidate_value_kind(value: Any) -> str:
    """根据候选值文本推断语义类型，供确定性兼容校验使用。"""
    text = str(value or "").strip()
    if not text:
        return "empty"
    if _looks_like_empty_form_label(text):
        return "role_label"
    if _looks_like_field_label_text(text):
        return "field_label"
    if _is_unit_text(text):
        return "unit"
    if _looks_like_form_code_text(text):
        return "form_code"
    if _looks_like_axis_header_text(text):
        return "axis_header"
    if _looks_like_datetime_text(text):
        return "datetime"
    if _looks_like_number_token(text):
        if re.search(r"[-~～至到,，]", text) and len(re.findall(r"\d+(?:\.\d+)?", text)) >= 2:
            return "number_range"
        return "number"
    if _looks_like_report_code_text(text):
        return "report_code"
    # 材料/规格常见形态：名称 + 括号规格，或包含数字规格描述。
    if re.search(r"[\u4e00-\u9fff]", text) and (
        re.search(r"[（(].*[）)]", text) or re.search(r"\d", text)
    ):
        return "material_spec"
    if re.search(r"[\u4e00-\u9fff]", text):
        return "text"
    return "text"


def _infer_field_expected_kind(field: Dict[str, Any] | None, label: Any = None) -> str:
    """根据 schema/param 字段类型和标签推断期望值类型。"""
    field = field or {}
    field_type = str(field.get("type") or "").lower()
    field_name = normalize_text(field.get("name") or "")
    label_text = normalize_text(label if label not in (None, "") else field.get("label") or "")
    joined = f"{field_name} {label_text}"

    if field_type in {"date", "datetime", "time"} or any(token in joined for token in ("日期", "时间")):
        return "datetime"
    if field_type == "number":
        if any(token in joined for token in ("坐标", "桩位", "测站", "后视")) and any(
            token in joined for token in ("x", "y", "坐标")
        ):
            return "coordinate"
        if any(token in joined for token in ("位移", "偏差", "偏移")):
            return "displacement"
        return "number"
    if any(token in joined for token in ("签名", "签字", "试验员", "负责人", "监理", "质检")) or field_name.endswith("signer"):
        return "person_name"
    if "坐标" in joined or any(token in field_name for token in ("xpile", "ypile", "xstation", "ystation", "xback", "yback")):
        return "coordinate"
    if any(token in joined for token in ("位移", "偏差")) or "displacement" in field_name:
        return "displacement"
    if any(token in joined for token in ("规格", "材料", "填料", "品牌", "型号")):
        return "material_spec"
    if any(token in joined for token in ("报告", "编号", "单号", "批号", "检验单")):
        return "report_code"
    if any(token in joined for token in ("构件名称", "工程名称", "部位", "桩号")):
        return "name_text"
    return "text"


def _field_value_kind_compatible(field: Dict[str, Any] | None, value: Any, label: Any = None) -> bool:
    """确定性规则：字段期望类型与候选值语义类型明显不兼容时拒绝。"""
    if value in (None, ""):
        return True
    if _is_error_cell_value(value):
        return False

    expected = _infer_field_expected_kind(field, label)
    actual = _infer_candidate_value_kind(value)

    # 这些语义类型永远不能作为普通业务填写值。
    if actual in {"unit", "form_code", "axis_header", "role_label", "field_label", "empty"}:
        return False

    if expected == "datetime":
        return actual == "datetime" or bool(re.search(r"\d", str(value)))
    if expected == "number":
        return actual in {"number", "number_range"}
    if expected in {"coordinate", "displacement"}:
        return actual in {"number", "number_range"}
    if expected == "person_name":
        # 签名字段拒绝角色标签、表号、纯数字、单位。
        return actual in {"text", "material_spec"} and not _looks_like_only_number(value)
    if expected == "material_spec":
        return actual in {"material_spec", "text", "report_code"}
    if expected == "report_code":
        return actual in {"report_code", "text", "number"}
    if expected == "name_text":
        # 名称类字段拒绝表号、轴标签、单位、纯角色标签。
        return actual in {"text", "material_spec", "report_code", "number", "number_range"}
    return True


def _allowed_low_confidence_value(value: Any) -> bool:
    text = str(value or "").strip()
    if not text:
        return False
    if text in {"/", "-", chr(0x2014), "\\"}:
        return False
    if text.endswith(":") or text.endswith(chr(0xff1a)):
        return False
    if _looks_like_field_label_text(text):
        return False
    if _infer_candidate_value_kind(text) in {"unit", "form_code", "axis_header", "role_label", "field_label"}:
        return False
    if re.fullmatch(r"[()\[\]" + chr(0xff08) + chr(0xff09) + chr(0x300a) + chr(0x300b) + r"]+", text):
        return False
    return True


def _field_value_type_compatible(field: Dict[str, Any], value: Any, label: Any = None) -> bool:
    """兼容旧调用：字段 schema 类型 + 语义类型双重确定性校验。"""
    text = str(value or "").strip()
    field_type = str((field or {}).get("type") or "").lower()
    if field_type == "number":
        if not (bool(re.search(r"\d", text)) and not re.search(r"[\u4e00-\u9fff]", text)):
            return False
    if field_type in {"date", "datetime", "time"}:
        if not re.search(r"\d", text):
            return False
    return _field_value_kind_compatible(field, value, label if label is not None else (field or {}).get("label"))


def _extract_unit_context(label_text: Any, value_text: Any) -> Dict[str, Any]:
    """从标签或值周边提取单位上下文，单位不能单独当值。"""
    label = str(label_text or "").strip()
    value = str(value_text or "").strip()
    unit = None
    unit_source = None
    match = re.search(r"[（(]\s*([^（）()]{1,12})\s*[）)]", label)
    if match and _is_unit_text(match.group(1)):
        unit = str(match.group(1)).strip()
        unit_source = "标签括号"
    elif _is_unit_text(value):
        unit = value
        unit_source = "候选值"
    complete_text = value
    if unit and unit not in value:
        complete_text = f"{value}{unit}"
    return {
        "unit": unit,
        "unitSource": unit_source,
        "completeText": complete_text,
    }

def _locked_main_values(rule_seed: Dict[str, Any]) -> set[str]:
    seed_data = rule_seed.get("data") if isinstance(rule_seed.get("data"), dict) else {}
    main_data = seed_data.get("mainTableData") if isinstance(seed_data.get("mainTableData"), dict) else {}
    return {str(value).strip() for value in main_data.values() if value not in (None, "")}


def _neighbor_candidate_blocks(
    sheet,
    rows: dict[int, list[Dict[str, Any]]],
    row_idx: int,
    blocks: list[Dict[str, Any]],
    block_index: int,
    known_labels: set[str],
) -> list[Dict[str, Any]]:
    candidates: list[Dict[str, Any]] = []
    right_block = _right_neighbor_value(sheet, blocks, block_index, known_labels)
    if right_block is not None:
        candidates.append({
            "value": right_block.get("text"),
            "range": right_block.get("range"),
            "direction": "右侧",
        })

    label_block = blocks[block_index]
    below_row = row_idx + 1
    if below_row <= sheet.max_row:
        for below_block in rows.get(below_row, []):
            if below_block.get("start_col") <= label_block.get("start_col") <= below_block.get("end_col"):
                if not _block_is_known_label(below_block, known_labels):
                    candidates.append({
                        "value": below_block.get("text"),
                        "range": below_block.get("range"),
                        "direction": "下方",
                    })
                break
    return [candidate for candidate in candidates if candidate.get("value") not in (None, "")]


def _low_confidence_main_candidates(
    field: Dict[str, Any],
    label: str,
    workbook_snapshot: WorkbookSnapshot | None,
    known_labels: set[str],
    locked_values: set[str],
) -> list[Dict[str, Any]]:
    sheet = workbook_snapshot.first_sheet if workbook_snapshot is not None else None
    if sheet is None:
        return []

    rows = _schema_row_blocks(sheet)
    variants = _label_variants(label)
    if not variants:
        return []

    evidence_items: list[Dict[str, Any]] = []
    seen_values: set[str] = set()
    expected_kind = _infer_field_expected_kind(field, label)
    for row_idx in sorted(rows):
        blocks = rows[row_idx]
        for block_index, block in enumerate(blocks):
            block_text = str(block.get("text") or "")
            block_norm = str(block.get("norm") or "")
            if _number_tokens(label) and _looks_like_only_number(block_text):
                continue
            matched, _self_value_allowed, base_confidence = _block_matches_label(variants, block_norm)
            if not matched:
                similarity = max(text_similarity(variant, block_norm) for variant in variants)
                if similarity < 0.55:
                    continue
                base_confidence = min(similarity, 0.84)

            if not _numbers_compatible(label, block_text):
                continue

            for candidate in _neighbor_candidate_blocks(sheet, rows, row_idx, blocks, block_index, known_labels):
                value = str(candidate.get("value") or "").strip()
                if not _allowed_low_confidence_value(value):
                    continue
                if not _field_value_type_compatible(field, value, label):
                    continue
                if value in locked_values:
                    continue
                if _block_is_known_label({"norm": normalize_text(value)}, known_labels):
                    continue
                if value in seen_values:
                    continue
                confidence = min(float(base_confidence or 0.0), 0.84)
                # 低置信候选阈值：0.70~0.85 才进入 LLM；低于 0.70 不给模型猜。
                if confidence < 0.70:
                    continue
                relation = str(candidate.get("direction") or "邻近")
                unit_ctx = _extract_unit_context(block_text, value)
                value_kind = _infer_candidate_value_kind(value)
                seen_values.add(value)
                evidence_items.append({
                    "value": value,
                    "confidence": round(confidence, 3),
                    "relation": relation,
                    "labelRange": block.get("range"),
                    "valueRange": candidate.get("range"),
                    "sheetName": getattr(sheet, "title", None),
                    "valueKind": value_kind,
                    "expectedKind": expected_kind,
                    "unit": unit_ctx.get("unit"),
                    "unitSource": unit_ctx.get("unitSource"),
                    "completeText": unit_ctx.get("completeText") or value,
                    "evidence": (
                        f"标签 {block.get('range')}={block_text}，"
                        f"{relation} {candidate.get('range')}={value}"
                        + (f"，单位={unit_ctx.get('unit')}" if unit_ctx.get("unit") else "")
                    ),
                    "reason": "邻近原则找到候选值，但未达到高置信锁定阈值",
                })

    evidence_items.sort(key=lambda item: item.get("confidence", 0), reverse=True)
    return evidence_items[:5]


def _llm_main_field_priority(
    field: Dict[str, Any],
    label: str,
    hints: dict[str, Dict[str, Any]],
    group_sizes: dict[str, int],
) -> tuple:
    """Lower tuple sorts first: prefer bean-labeled, non-indexed, short business names."""
    name = _field_name(field)
    prefix, index = split_name_suffix(name)
    has_bean_label = 0 if name in hints else 1
    is_indexed = 0 if index is None else 1
    group_size = group_sizes.get(prefix, 0) if index is not None else 0
    large_group = 0 if group_size < 3 else 1
    # Prefer shorter plain labels over long template-ish phrases.
    label_len_bucket = 0 if len(label) <= 12 else 1 if len(label) <= 24 else 2
    return (has_bean_label, is_indexed, large_group, label_len_bucket, name)


def _candidate_to_llm_evidence_item(candidate: Dict[str, Any], field: Dict[str, Any] | None = None, label: str = "") -> Dict[str, Any] | None:
    """把统一裁决后的候选格式化为 LLM 证据项；不再重新扫描 Excel。"""
    if not isinstance(candidate, dict):
        return None
    value = candidate.get("value")
    if value in (None, ""):
        return None
    if not _allowed_low_confidence_value(value):
        return None
    if field is not None and not _field_value_type_compatible(field, value, label or field.get("label")):
        return None
    score = _detail_confidence(candidate)
    if score < LLM_CANDIDATE_MIN_CONFIDENCE:
        return None
    # 高置信应在裁决层已锁定；这里再保险压到中置信展示上限。
    score = min(score, LOCAL_LOCK_CONFIDENCE - 0.01)
    relation = str(candidate.get("relation") or candidate.get("direction") or "邻近")
    label_range = candidate.get("labelRange")
    value_range = candidate.get("valueRange")
    unit_ctx = _extract_unit_context(label, value)
    value_kind = candidate.get("valueKind") or _infer_candidate_value_kind(value)
    expected_kind = candidate.get("expectedKind") or _infer_field_expected_kind(field, label)
    evidence = candidate.get("evidence")
    if not evidence:
        evidence = (
            f"来源={_detail_source(candidate) or '统一裁决'}"
            + (f"，标签坐标={label_range}" if label_range else "")
            + (f"，值坐标={value_range}" if value_range else "")
            + f"，值={value}"
        )
    return {
        "value": value,
        "confidence": round(float(score), 3),
        "relation": relation,
        "labelRange": label_range,
        "valueRange": value_range,
        "sheetName": candidate.get("sheetName"),
        "valueKind": value_kind,
        "expectedKind": expected_kind,
        "unit": unit_ctx.get("unit") or candidate.get("unit"),
        "unitSource": unit_ctx.get("unitSource") or candidate.get("unitSource"),
        "completeText": unit_ctx.get("completeText") or candidate.get("completeText") or value,
        "evidence": evidence,
        "reason": candidate.get("reason") or "统一裁决判定为低/中置信，仅供 LLM 从候选中择一",
        "scoreReasons": candidate.get("scoreReasons") or [],
        "source": _detail_source(candidate),
    }


def filter_mapping_for_llm(
    mapping: Dict[str, Any],
    rule_seed: Dict[str, Any],
    main_field_hints: list[Dict[str, Any]] | None = None,
    workbook_snapshot: WorkbookSnapshot | None = None,
    max_main_fields: int = 20,
    max_sub_fields: int = 20,
) -> Dict[str, Any]:
    """只消费统一裁决结果中的低置信候选；不再另起一套 Excel 邻近扫描。"""
    locked_main = set(rule_seed.get("lockedMainFields") or [])
    locked_sub = set(rule_seed.get("lockedSubFields") or [])
    seq_field = mapping.get("seq_field", "Seqnum")
    index_field = mapping.get("index_field", "index")
    hints = _hint_by_field(main_field_hints)

    source_main_fields = [field for field in mapping.get("main_fields") or [] if _field_name(field)]
    field_by_name = {_field_name(field): field for field in source_main_fields}
    group_sizes = _indexed_group_sizes(source_main_fields)
    large_form = len(source_main_fields) >= 80
    indexed_group_cutoff = 4 if large_form else 6
    effective_max_main = min(max_main_fields, 20) if large_form else max_main_fields

    skip_reasons: dict[str, int] = {}
    # 已锁定字段计入跳过原因，便于日志。
    for name in locked_main:
        if name in field_by_name:
            _skip_reason_add(skip_reasons, "规则已锁定")

    # 唯一候选来源：裁决层 llmMainCandidates。
    decision_llm_items = rule_seed.get("llmMainCandidates")
    if not isinstance(decision_llm_items, list):
        decision_llm_items = []
        _skip_reason_add(skip_reasons, "无统一裁决低置信列表")

    candidates: list[tuple[tuple, Dict[str, Any]]] = []
    candidate_evidence_by_field: dict[str, Dict[str, Any]] = {}

    for item in decision_llm_items:
        if not isinstance(item, dict):
            continue
        name = str(item.get("field") or "").strip()
        if not name:
            continue
        if name in locked_main:
            _skip_reason_add(skip_reasons, "规则已锁定")
            continue
        field = field_by_name.get(name)
        if field is None:
            _skip_reason_add(skip_reasons, "字段不在schema")
            continue
        if _is_llm_excluded_type(field):
            _skip_reason_add(skip_reasons, "字段类型不适合LLM")
            continue
        label = _meaningful_label(field, hints) or str(field.get("label") or "").strip()
        if not label:
            _skip_reason_add(skip_reasons, "缺少有效标签")
            continue
        if _is_weak_llm_label(label):
            _skip_reason_add(skip_reasons, "标签过弱")
            continue
        prefix, index = split_name_suffix(name)
        if index is not None and group_sizes.get(prefix, 0) >= indexed_group_cutoff:
            _skip_reason_add(skip_reasons, "大批量重复字段")
            continue

        raw_candidates = item.get("candidates") or []
        if not isinstance(raw_candidates, list):
            raw_candidates = []
        # selected 优先放前面。
        selected = item.get("selected")
        ordered_raw: list[Dict[str, Any]] = []
        if isinstance(selected, dict):
            ordered_raw.append(selected)
        for cand in raw_candidates:
            if isinstance(cand, dict):
                ordered_raw.append(cand)

        evidence_items: list[Dict[str, Any]] = []
        seen_values: set[str] = set()
        for cand in ordered_raw:
            evidence = _candidate_to_llm_evidence_item(cand, field, label)
            if evidence is None:
                continue
            value_key = str(evidence.get("value") or "").strip()
            if not value_key or value_key in seen_values:
                continue
            seen_values.add(value_key)
            evidence_items.append(evidence)
        if not evidence_items:
            _skip_reason_add(skip_reasons, "裁决候选清洗后为空")
            continue

        priority = _llm_main_field_priority(field, label, hints, group_sizes)
        candidates.append((priority, _field_for_llm(field, label)))
        candidate_evidence_by_field[name] = {
            "field": name,
            "label": label,
            "type": field.get("type"),
            "decisionReason": item.get("reason"),
            "scoreGap": item.get("scoreGap"),
            "candidates": evidence_items[:5],
        }

    # 未进入裁决 llm 列表的未锁定字段：明确记为“统一裁决未给出低置信候选”，禁止旁路扫描。
    llm_names = set(candidate_evidence_by_field.keys())
    decided_llm_names = {
        str(item.get("field") or "").strip()
        for item in decision_llm_items
        if isinstance(item, dict)
    }
    for field in source_main_fields:
        name = _field_name(field)
        if name in locked_main or name in llm_names or name in decided_llm_names:
            continue
        if _is_llm_excluded_type(field):
            _skip_reason_add(skip_reasons, "字段类型不适合LLM")
            continue
        _skip_reason_add(skip_reasons, "统一裁决未给出低置信候选")

    candidates.sort(key=lambda item: item[0])
    main_fields = [field for _, field in candidates[:effective_max_main]]
    candidate_evidence = [
        candidate_evidence_by_field[_field_name(field)]
        for field in main_fields
        if _field_name(field) in candidate_evidence_by_field
    ]

    source_sub_fields = [
        field
        for field in mapping.get("sub_fields") or []
        if _field_name(field)
        and _field_name(field) not in locked_sub
        and _field_name(field) not in {seq_field, index_field}
    ]
    sub_fields: list[Dict[str, Any]] = []
    if source_sub_fields:
        _skip_reason_add(skip_reasons, "子表未生成低置信候选")

    return {
        "main_fields": main_fields,
        "sub_fields": sub_fields,
        "seq_field": seq_field,
        "index_field": index_field,
        "candidateEvidence": candidate_evidence,
        "candidateSummary": {
            "sourceMainFields": len(source_main_fields),
            "lockedMainFields": len(locked_main),
            "lockedNullSlots": _locked_null_slot_count(rule_seed.get("details") or []),
            "decisionLlmFields": len(decision_llm_items),
            "candidateMainFields": len(main_fields),
            "sourceSubFields": len(source_sub_fields),
            "candidateSubFields": len(sub_fields),
            "skipReasons": skip_reasons,
            "mode": "统一裁决低置信候选",
        },
    }


def _candidate_allowed_values(candidate_evidence: list[Dict[str, Any]] | None) -> dict[str, set[str]]:
    allowed: dict[str, set[str]] = {}
    for item in candidate_evidence or []:
        if not isinstance(item, dict):
            continue
        field = str(item.get("field") or "")
        if not field:
            continue
        values = allowed.setdefault(field, set())
        for candidate in item.get("candidates") or []:
            if not isinstance(candidate, dict):
                continue
            value = candidate.get("value")
            if value not in (None, ""):
                values.add(str(value).strip())
    return allowed


def merge_schema_rule_and_llm_result(
    rule_data: Dict[str, Any],
    llm_data: Dict[str, Any],
    rule_seed: Dict[str, Any],
    candidate_evidence: list[Dict[str, Any]] | None = None,
) -> Dict[str, Any]:
    result = deepcopy(rule_data) if isinstance(rule_data, dict) else {}
    if not isinstance(result.get("mainTableData"), dict):
        result["mainTableData"] = {}
    if not isinstance(result.get("subTableData"), list):
        result["subTableData"] = []

    locked_main = set(rule_seed.get("lockedMainFields") or [])
    locked_sub = set(rule_seed.get("lockedSubFields") or [])
    allowed_main_values = _candidate_allowed_values(candidate_evidence)

    llm_main = llm_data.get("mainTableData", {}) if isinstance(llm_data, dict) else {}
    if isinstance(llm_main, dict):
        for key, value in llm_main.items():
            if key in locked_main:
                continue
            if value in (None, ""):
                continue
            if candidate_evidence is not None and str(value).strip() not in allowed_main_values.get(str(key), set()):
                continue
            result["mainTableData"][key] = value

    llm_sub = llm_data.get("subTableData", []) if isinstance(llm_data, dict) else []
    if isinstance(llm_sub, list):
        result_rows = result["subTableData"]
        for index, llm_row in enumerate(llm_sub):
            if not isinstance(llm_row, dict):
                continue
            while len(result_rows) <= index:
                result_rows.append({})
            if not isinstance(result_rows[index], dict):
                result_rows[index] = {}
            for key, value in llm_row.items():
                if index == 0 and key in locked_sub:
                    continue
                result_rows[index][key] = value

    return result

