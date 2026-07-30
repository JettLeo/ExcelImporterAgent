import json
from typing import Any, Dict, Optional


def _to_int(value: Any) -> Optional[int]:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, str):
        value = value.strip()
        if value.lstrip("-").isdigit():
            return int(value)
    return None


def _is_inserted_row(row: Dict[str, Any]) -> bool:
    children_index = _to_int(row.get("childrenIndex")) or 0
    abs_row = _to_int(row.get("absRow")) or 0
    return children_index > 0 or abs_row < 0


def log_response_data_summary(stage: str, data: Dict[str, Any], debug_import: bool = False) -> None:
    main_data = data.get("mainTableData") if isinstance(data, dict) else {}
    sub_rows = data.get("subTableData") if isinstance(data, dict) else []
    if not isinstance(main_data, dict):
        main_data = {}
    if not isinstance(sub_rows, list):
        sub_rows = []

    if not debug_import:
        inserted_count = sum(1 for row in sub_rows if isinstance(row, dict) and _is_inserted_row(row))
        print(
            f"[日志][响应摘要][{stage}] "
            f"子表行数={len(sub_rows)}, 插入行数={inserted_count}, "
            f"主表日期={json.dumps({key: main_data.get(key) for key in ['data1', 'data2', 'date3', 'date4']}, ensure_ascii=False)}"
        )
        return

    sample = []
    interesting_rows = sub_rows[:5]
    inserted_rows = [row for row in sub_rows if isinstance(row, dict) and _is_inserted_row(row)]
    for row in inserted_rows:
        if row not in interesting_rows:
            interesting_rows.append(row)

    for row in interesting_rows:
        if not isinstance(row, dict):
            continue
        sample.append({
            "checkList": row.get("checkList"),
            "absRow": row.get("absRow"),
            "childrenIndex": row.get("childrenIndex"),
            "curDesign": row.get("curDesign"),
            "detailList": row.get("detailList"),
            "detailLabelList": row.get("detailLabelList"),
            "detailIdList": row.get("detailIdList"),
            "hasCheckListDetailList": "checkListDetailList" in row,
        })

    print(
        f"[调试][响应摘要][{stage}] "
        f"主表日期={json.dumps({key: main_data.get(key) for key in ['data1', 'data2', 'date3', 'date4']}, ensure_ascii=False)}, "
        f"子表行数={len(sub_rows)}, 样例={json.dumps(sample, ensure_ascii=False)}"
    )
