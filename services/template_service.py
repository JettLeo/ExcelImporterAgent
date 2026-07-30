import json
from typing import Any, Dict, Optional, Tuple

from fastapi import HTTPException


def reverse_mojibake_text(value: str) -> str:
    if not isinstance(value, str) or not value:
        return value
    try:
        return value.encode("latin1").decode("utf-8")
    except Exception:
        return value


def reverse_mojibake_payload(value: Any) -> Any:
    if isinstance(value, str):
        return reverse_mojibake_text(value)
    if isinstance(value, list):
        return [reverse_mojibake_payload(item) for item in value]
    if isinstance(value, dict):
        return {key: reverse_mojibake_payload(item) for key, item in value.items()}
    return value


def parse_form_json(raw: Optional[str], field_name: str) -> Tuple[Any, Optional[str]]:
    if raw is None or raw == "":
        return None, None
    try:
        return json.loads(raw), None
    except json.JSONDecodeError as exc:
        return raw, f"{field_name} JSON parse failed: {exc}"


def parse_frontend_templates(
    main_table_data: Optional[str],
    sub_table_data: Optional[str],
) -> Tuple[Dict[str, Any], list[Dict[str, Any]]]:
    if not main_table_data and not sub_table_data:
        raise HTTPException(status_code=400, detail="schema 为空时必须提供 mainTableData 或 subTableData")

    parsed_main, main_error = parse_form_json(main_table_data, "mainTableData")
    parsed_sub, sub_error = parse_form_json(sub_table_data, "subTableData")
    if main_error:
        raise HTTPException(status_code=400, detail=main_error)
    if sub_error:
        raise HTTPException(status_code=400, detail=sub_error)

    decoded_main = reverse_mojibake_payload(parsed_main)
    decoded_sub = reverse_mojibake_payload(parsed_sub)

    if decoded_main is None:
        decoded_main = {}
    if decoded_sub is None:
        decoded_sub = []
    if not isinstance(decoded_main, dict):
        raise HTTPException(status_code=400, detail="mainTableData 必须是 JSON 对象")
    if not isinstance(decoded_sub, list) or any(not isinstance(row, dict) for row in decoded_sub):
        raise HTTPException(status_code=400, detail="subTableData 必须是 JSON 对象数组")

    return decoded_main, decoded_sub
