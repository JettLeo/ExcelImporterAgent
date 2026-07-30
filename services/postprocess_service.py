import re
from typing import Any, Optional


PLACEHOLDER_VALUES = {"/", "-", "\\"}


def normalize_datetime(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    if re.match(r"^\d{2}:\d{2}(:\d{2})?$", value):
        return value
    if re.match(r"^\d{4}-\d{2}-\d{2}$", value):
        return value + " 00:00:00"
    if re.match(r"^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$", value):
        return value + ":00"
    return value


def parse_precision(value: Any) -> Optional[int]:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return max(value, 0)
    if isinstance(value, float) and value.is_integer():
        return max(int(value), 0)
    if isinstance(value, str) and re.match(r"^\d+$", value.strip()):
        return max(int(value.strip()), 0)
    return None


def _normalize_field_value(field: dict, val: Any, scope: str) -> Any:
    field_name = field.get("name")
    field_type = field.get("type")
    if field_type in ("date", "datetime") and isinstance(val, str):
        new_val = normalize_datetime(val)
        if new_val != val:
            print(f"[日志] {scope}日期时间规范化: 字段={field_name}, 原值='{val}', 新值='{new_val}'")
        return new_val
    if field_type == "number" and field.get("precision") is not None and val is not None:
        if isinstance(val, str):
            stripped = val.strip()
            if stripped in PLACEHOLDER_VALUES:
                return stripped
            return val
        try:
            num_val = float(val)
            precision = parse_precision(field.get("precision"))
            if precision is not None:
                rounded = round(num_val, precision)
                if rounded != num_val:
                    print(f"[日志] {scope}数字精度规范化: 字段={field_name}, 原值={num_val}, 新值={rounded}")
                return rounded
            return num_val
        except (TypeError, ValueError):
            print(f"[告警] {scope}数字字段转换失败: 字段={field_name}, 值={val}")
    return val


def _build_sub_row_skeleton(
    sub_fields: list,
    seq_field: str,
    index_field: str,
    idx: int,
    source_row: dict | None = None,
) -> dict:
    row = dict(source_row or {})
    sub_allowed = {f["name"] for f in sub_fields} | {seq_field, index_field}
    for key in list(row.keys()):
        if key not in sub_allowed:
            print(f"[告警] 子表移除 schema 未定义字段: 字段={key}")
            del row[key]

    ordered: dict = {}
    for field in sub_fields:
        fname = field["name"]
        if fname in {index_field, seq_field}:
            continue
        val = row.get(fname, None)
        if fname in row:
            val = _normalize_field_value(field, val, "子表")
        ordered[fname] = val

    return {index_field: idx, seq_field: idx + 1, **ordered}


def postprocess_json(data: dict, mapping: dict) -> dict:
    """按 schema 字段定义重组最终返回结构。"""
    main_fields = mapping.get("main_fields", [])
    sub_fields = mapping.get("sub_fields", [])
    seq_field = mapping.get("seq_field", "Seqnum")
    index_field = mapping.get("index_field", "index")

    raw_main = data.get("mainTableData", {})
    if not isinstance(raw_main, dict):
        raw_main = {}
    main_allowed = {f["name"] for f in main_fields}
    for key in list(raw_main.keys()):
        if key not in main_allowed:
            print(f"[告警] 主表移除 schema 未定义字段: 字段={key}")
            del raw_main[key]

    main_data: dict = {}
    for field in main_fields:
        fname = field["name"]
        if fname not in raw_main:
            main_data[fname] = None
        else:
            main_data[fname] = _normalize_field_value(field, raw_main[fname], "主表")
    data["mainTableData"] = main_data

    if not sub_fields:
        data["subTableData"] = []
        return data

    sub_table = data.get("subTableData", [])
    if not isinstance(sub_table, list):
        sub_table = []

    cleaned_sub = []
    for idx, row in enumerate(sub_table):
        if not isinstance(row, dict):
            print(f"[告警] 子表跳过非对象行: index={idx}, value={row}")
            continue
        cleaned_sub.append(_build_sub_row_skeleton(sub_fields, seq_field, index_field, idx, row))

    if not cleaned_sub:
        cleaned_sub.append(_build_sub_row_skeleton(sub_fields, seq_field, index_field, 0, None))
        print(f"[日志] schema 子表无数据，已补充空骨架行: 子表字段数={len(sub_fields)}, 行数=1")

    data["subTableData"] = cleaned_sub
    return data


def ensure_param_structure(
    data: dict,
    main_template: dict,
    sub_template: list,
) -> dict:
    """按前端 param 模板重组最终返回结构。"""
    if not isinstance(data, dict):
        data = {}

    raw_main = data.get("mainTableData", {})
    if not isinstance(raw_main, dict):
        raw_main = {}
    if not isinstance(main_template, dict):
        main_template = {}

    main_data = {}
    for key in main_template.keys():
        main_data[key] = raw_main[key] if key in raw_main else main_template.get(key)
    data["mainTableData"] = main_data

    raw_sub = data.get("subTableData", [])
    if not isinstance(raw_sub, list):
        raw_sub = []
    if not isinstance(sub_template, list):
        sub_template = []

    source_rows = raw_sub if raw_sub else sub_template
    cleaned_sub = []
    for idx, source in enumerate(source_rows):
        if not isinstance(source, dict):
            continue
        template_row = sub_template[idx] if idx < len(sub_template) and isinstance(sub_template[idx], dict) else (
            sub_template[0] if sub_template and isinstance(sub_template[0], dict) else {}
        )
        ordered_keys = list(template_row.keys())
        for key in source.keys():
            if key not in ordered_keys and any(isinstance(t, dict) and key in t for t in sub_template):
                ordered_keys.append(key)
        row = {}
        for key in ordered_keys:
            if key in source:
                row[key] = source[key]
            elif key in template_row:
                row[key] = template_row.get(key)
            else:
                row[key] = None
        cleaned_sub.append(row)

    data["subTableData"] = cleaned_sub
    return data
