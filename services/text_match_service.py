import re
from difflib import SequenceMatcher
from typing import Any


def normalize_text(value: Any) -> str:
    return re.sub(r"[^\w\u4e00-\u9fff]+", "", str(value or "").lower().strip())


def split_name_suffix(value: str) -> tuple[str, int | None]:
    match = re.match(r"^(.+?)(\d+)$", str(value or ""))
    if not match:
        return str(value or ""), None
    return match.group(1), int(match.group(2))


def text_similarity(left: Any, right: Any) -> float:
    left_norm = normalize_text(left)
    right_norm = normalize_text(right)
    if not left_norm or not right_norm:
        return 0.0
    if left_norm == right_norm:
        return 1.0
    if left_norm in right_norm or right_norm in left_norm:
        short_len = min(len(left_norm), len(right_norm))
        long_len = max(len(left_norm), len(right_norm))
        return max(0.86, short_len / long_len)
    left_set = set(left_norm)
    right_set = set(right_norm)
    overlap = len(left_set & right_set) / max(len(left_set), 1)
    sequence = SequenceMatcher(None, left_norm, right_norm).ratio()
    return max(overlap * 0.92, sequence)


def looks_like_label_value(value: Any, labels: set[str]) -> bool:
    text = normalize_text(value)
    if not text:
        return False
    if text in labels:
        return True
    return any(len(label) >= 3 and (text in label or label in text) for label in labels)
