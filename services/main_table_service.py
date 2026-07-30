import io
import json
import re
from typing import Any, Dict, Optional

from openpyxl import load_workbook

from services.postprocess_service import normalize_datetime
from services.workbook_snapshot import WorkbookSnapshot
from utils.excel_parser import format_cell_value


def reverse_mojibake_text(value: str) -> str:
    if not isinstance(value, str) or not value:
        return value
    try:
        return value.encode("latin1").decode("utf-8")
    except Exception:
        return value


def row_values(sheet, row_idx: int) -> list[str]:
    return [
        reverse_mojibake_text(format_cell_value(sheet.cell(row_idx, col_idx).value))
        for col_idx in range(1, sheet.max_column + 1)
    ]


def row_text(sheet, row_idx: int) -> str:
    return " ".join(value for value in row_values(sheet, row_idx) if value)


def row_cells(sheet, row_idx: int) -> list[tuple[int, str]]:
    cells: list[tuple[int, str]] = []
    for col_idx in range(1, sheet.max_column + 1):
        value = reverse_mojibake_text(format_cell_value(sheet.cell(row_idx, col_idx).value))
        if value:
            cells.append((col_idx, value))
    return cells


def normalize_semantic_text(value: Any) -> str:
    return re.sub(r"[^\w\u4e00-\u9fff]+", "", str(value or "").lower().strip())


def contains_any_semantic(text: Any, words: tuple[str, ...]) -> bool:
    normalized = normalize_semantic_text(text)
    return any(word in normalized for word in words)


def main_label_tokens(label: str) -> list[str]:
    text = normalize_semantic_text(label)
    if not text:
        return []
    tokens = [text]
    if contains_any_semantic(text, ("日期", "签名", "签字")):
        token = re.sub(r"(签名日期|签字日期|日期|签名|签字)$", "", text)
        if token and token != text:
            tokens.append(token)
    return sorted(set(tokens), key=len, reverse=True)


def semantic_similarity(left: str, right: str) -> float:
    left_set = {char for char in normalize_semantic_text(left) if char}
    right_set = {char for char in normalize_semantic_text(right) if char}
    if not left_set or not right_set:
        return 0.0
    intersection = len(left_set & right_set)
    jaccard = intersection / len(left_set | right_set)
    containment = intersection / len(left_set)
    return max(jaccard, containment)


def number_tokens(value: Any) -> list[str]:
    return re.findall(r"\d+", normalize_semantic_text(value))


def numbers_compatible(label_text: Any, evidence_text: Any) -> bool:
    label_numbers = number_tokens(label_text)
    if not label_numbers:
        return True
    evidence_numbers = set(number_tokens(evidence_text))
    return all(number in evidence_numbers for number in label_numbers)


def token_match_score(tokens: list[str], text: str) -> float:
    normalized = normalize_semantic_text(text)
    if not normalized:
        return 0.0
    best = 0.0
    for token in tokens:
        if not token or not numbers_compatible(token, normalized):
            continue
        if token == normalized or token in normalized:
            # 完整包含优先；短 token 被长标题吞并时降权。
            if token == normalized:
                best = max(best, 1.0)
            elif len(token) >= 4 and len(normalized) <= len(token) + 8:
                best = max(best, 0.98)
            elif len(token) >= 4:
                best = max(best, 0.9)
            else:
                best = max(best, 0.85)
            continue
        sim = semantic_similarity(token, normalized)
        # 仅高相似才算命中，避免“检测尺数”≈“检测工具/检测日期”。
        if sim >= 0.86 and abs(len(token) - len(normalized)) <= 2:
            best = max(best, sim)
    return best


def is_semantic_match(tokens: list[str], text: str, threshold: float = 0.5) -> bool:
    return token_match_score(tokens, text) >= threshold


def looks_like_form_code_text(value: Any) -> bool:
    """识别行政表号（测表11/施表46/监表30），不能当业务字段值。"""
    normalized = normalize_semantic_text(value)
    if not normalized:
        return False
    return bool(re.fullmatch(r"[\u4e00-\u9fff]{0,3}表\d+[a-z]?", normalized))


def is_usable_main_value(value: Any) -> bool:
    text = str(value or "").strip()
    if not text:
        return False
    if looks_like_form_code_text(text):
        return False
    if text.endswith(":") or text.endswith("："):
        return False
    # 拒绝整行拼接文本（多个字段被空格拼成一串）。
    if len(text) > 40:
        return False
    if text.count(" ") >= 2 and len(text) > 20:
        return False
    return True


def first_value_after_token(sheet, row_idx: int, tokens: list[str], label_threshold: float = 0.9) -> Optional[str]:
    cells = row_cells(sheet, row_idx)
    if not cells:
        return None
    # 选本行最强标签单元格，避免弱相似（检测尺数→检测工具）误取右侧值。
    best_label = None
    for col_idx, value in cells:
        score = token_match_score(tokens, value)
        if score < label_threshold:
            continue
        if best_label is None or score > best_label[0]:
            best_label = (score, col_idx, value)
    if best_label is None:
        return None
    label_col = best_label[1]
    for col_idx, value in cells:
        if col_idx <= label_col:
            continue
        if token_match_score(tokens, value) >= 0.75:
            continue
        if not is_usable_main_value(value):
            continue
        return value
    return None


def first_date_in_values(values: list[str], reverse: bool = False) -> Optional[str]:
    iterable = reversed(values) if reverse else values
    for value in iterable:
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}(?: \d{2}:\d{2}:\d{2})?", value):
            return normalize_datetime(value)
    return None


def date_after_token(sheet, row_idx: int, tokens: list[str]) -> Optional[str]:
    cells = row_cells(sheet, row_idx)
    label_cols = [
        col_idx
        for col_idx, value in cells
        if is_semantic_match(tokens, value)
    ]
    date_cells = [
        (col_idx, normalize_datetime(value))
        for col_idx, value in cells
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}(?: \d{2}:\d{2}:\d{2})?", value)
    ]
    if not date_cells:
        return None
    if not label_cols:
        return date_cells[-1][1]
    label_col = label_cols[0]
    for col_idx, value in date_cells:
        if col_idx > label_col:
            return value
    return min(date_cells, key=lambda item: abs(item[0] - label_col))[1]


def extract_main_value_by_hint(sheet, hint: Dict[str, Any]) -> Optional[Any]:
    label = str(hint.get("label") or "")
    tokens = main_label_tokens(label)
    if not tokens:
        return None

    display_type = str(hint.get("displayType") or "")
    is_date = display_type.startswith("DATE") or contains_any_semantic(label, ("日期",))
    label_cell_threshold = 0.55 if is_date else 0.9
    row_match_threshold = 0.55 if is_date else 0.9

    best: tuple[float, Any] | None = None
    for row_idx in range(1, sheet.max_row + 1):
        cells = row_cells(sheet, row_idx)
        if not cells:
            continue
        # 以单元格级最强标签分为准，不用整行弱相似。
        cell_scores = [(token_match_score(tokens, value), col_idx, value) for col_idx, value in cells]
        strong = [item for item in cell_scores if item[0] >= label_cell_threshold]
        if not strong:
            # 日期允许整行弱匹配；普通字段必须有强标签单元格。
            if not is_date:
                continue
            row_score = token_match_score(tokens, row_text(sheet, row_idx))
            if row_score < row_match_threshold:
                continue
        else:
            row_score = max(item[0] for item in strong)

        if any(looks_like_form_code_text(value) for _, value in cells) and not strong and not is_date:
            continue

        if is_date:
            value = date_after_token(sheet, row_idx, tokens)
            if value and (best is None or row_score > best[0]):
                best = (row_score, value)
            continue

        value = first_value_after_token(sheet, row_idx, tokens, label_threshold=label_cell_threshold)
        if value and is_usable_main_value(value):
            if best is None or row_score > best[0]:
                best = (row_score, value)
            continue

        if row_idx < sheet.max_row and strong:
            next_text = row_text(sheet, row_idx + 1)
            if (
                next_text
                and token_match_score(tokens, next_text) < 0.75
                and is_usable_main_value(next_text)
                and len(str(next_text).strip()) <= 40
            ):
                if best is None or row_score > best[0]:
                    best = (row_score, next_text)

    return best[1] if best else None


def extract_main_values_from_workbook(
    file_bytes: bytes,
    main_field_hints: Optional[list[Dict[str, Any]]],
    debug_import: bool = False,
    workbook_snapshot: Optional[WorkbookSnapshot] = None,
) -> Dict[str, Any]:
    if not file_bytes or not main_field_hints:
        print(
            f"[调试][回退] 主表提取跳过: "
            f"文件字节数={len(file_bytes or b'')}, 提示数={len(main_field_hints or [])}"
        )
        return {}
    wb = None
    should_close_workbook = False
    try:
        if debug_import:
            print(f"[调试][回退] 开始主表提取: 提示={json.dumps(main_field_hints, ensure_ascii=False)}")
        if workbook_snapshot is not None:
            wb = workbook_snapshot.workbook
        else:
            wb = load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=False)
            should_close_workbook = True
        sheet = wb.worksheets[0] if wb.worksheets else None
        if sheet is None:
            print("[调试][回退] 主表提取跳过: 没有工作表")
            return {}

        date_candidates = []
        for row_idx in range(1, sheet.max_row + 1):
            values = row_values(sheet, row_idx)
            dates = [value for value in values if re.fullmatch(r"\d{4}-\d{2}-\d{2}(?: \d{2}:\d{2}:\d{2})?", value)]
            if dates:
                date_candidates.append({"row": row_idx, "dates": dates, "text": row_text(sheet, row_idx)[:200]})
        if debug_import:
            print(f"[调试][回退] 主表日期候选: {json.dumps(date_candidates, ensure_ascii=False)}")

        updates: Dict[str, Any] = {}
        for hint in main_field_hints:
            field = hint.get("field")
            label = str(hint.get("label") or "")
            if not field or not label:
                continue

            value = extract_main_value_by_hint(sheet, hint)
            if value not in (None, "") and is_usable_main_value(value):
                updates[field] = value
                if debug_import:
                    print(
                        f"[调试][回退] 主表提示匹配: "
                        f"字段={field}, 标签={label}, 值={value}"
                    )
            else:
                if debug_import:
                    print(
                        f"[调试][回退] 主表提示未命中: "
                        f"字段={field}, 标签={label}, 分词={main_label_tokens(label)}"
                    )

        print(
            f"[日志] 回退主表提取: "
            f"提示数={len(main_field_hints or [])}, 更新数={len(updates)}, 日期行数={len(date_candidates)}"
        )
        if debug_import:
            print(f"[调试][回退] 主表提取更新: {json.dumps(updates, ensure_ascii=False)}")
        return updates
    except Exception as exc:
        print(f"[告警] 规则主表提取失败: {exc}")
        return {}
    finally:
        if should_close_workbook and wb is not None:
            wb.close()


def enrich_main_table_values(
    result: Dict[str, Any],
    file_bytes: Optional[bytes],
    main_field_hints: Optional[list[Dict[str, Any]]],
    debug_import: bool = False,
    workbook_snapshot: Optional[WorkbookSnapshot] = None,
) -> Dict[str, Any]:
    main_data = result.get("mainTableData")
    if not isinstance(main_data, dict):
        print("[调试][回退] 主表增强跳过: mainTableData 不是对象")
        return result
    updates = extract_main_values_from_workbook(file_bytes or b"", main_field_hints, debug_import, workbook_snapshot)
    applied: Dict[str, Any] = {}
    skipped: Dict[str, Any] = {}
    date_fields = {
        hint.get("field")
        for hint in (main_field_hints or [])
        if isinstance(hint, dict) and str(hint.get("displayType") or "").startswith("DATE")
    }
    for key, value in updates.items():
        current = main_data.get(key)
        if key in main_data and (current in (None, "") or key in date_fields):
            main_data[key] = value
            applied[key] = value
        else:
            skipped[key] = {"current": current, "candidate": value, "exists": key in main_data}

    for key in date_fields:
        if key in main_data and isinstance(main_data.get(key), str):
            normalized = normalize_datetime(main_data[key])
            if normalized != main_data[key]:
                main_data[key] = normalized

    print(
        f"[日志] 回退主表增强: "
        f"提示数={len(main_field_hints or [])}, 已应用={len(applied)}, 已跳过={len(skipped)}, "
        f"更新字段={list(updates.keys())}"
    )
    if debug_import:
        print(
            f"[调试][回退] 主表增强详情: "
            f"已应用={json.dumps(applied, ensure_ascii=False)}, 已跳过={json.dumps(skipped, ensure_ascii=False)}"
        )
    return result
