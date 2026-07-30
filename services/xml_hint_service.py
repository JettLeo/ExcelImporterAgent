import re
from typing import Any, Callable, Dict


def clean_xml_column_label(value: Any, reverse_mojibake_text: Callable[[str], str]) -> str:
    text = reverse_mojibake_text(str(value or "")).strip()
    text = text.lstrip("$")
    for char in ("_", "＿", ":", "：", "?", "？", "值"):
        text = text.replace(char, "")
    return re.sub(r"\s+", "", text).strip()


def extract_main_field_hints(
    xml_data_bean: Any,
    reverse_mojibake_payload: Callable[[Any], Any],
    reverse_mojibake_text: Callable[[str], str],
) -> list[Dict[str, Any]]:
    xml_data_bean = reverse_mojibake_payload(xml_data_bean)
    if not isinstance(xml_data_bean, list):
        return []
    hints: list[Dict[str, Any]] = []
    for table in xml_data_bean:
        if not isinstance(table, dict) or table.get("tableType") != "main":
            continue
        for item in table.get("tableDetail") or []:
            if not isinstance(item, dict) or not item.get("dbColumnName"):
                continue
            hints.append({
                "field": item.get("dbColumnName"),
                "label": clean_xml_column_label(item.get("xmlColumnName"), reverse_mojibake_text),
                "displayType": item.get("displayType"),
                "mergeField": item.get("mergeDbColumnName"),
            })
    return hints
