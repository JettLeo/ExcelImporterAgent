import re
import html
from typing import Dict, Any, List


def clean_label(value: Any) -> str:
    if value is None or value is False:
        return ""
    text = html.unescape(str(value))
    text = re.sub(r"<[^>]+>", "", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_field_type(value: Any) -> str:
    field_type = str(value or "text")
    if field_type in {"input-number", "number"}:
        return "number"
    if field_type in {"input-date", "date"}:
        return "date"
    if field_type in {"input-datetime", "datetime"}:
        return "datetime"
    if field_type in {"input-time", "time"}:
        return "time"
    return field_type


def normalize_precision(value: Any) -> Any:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return max(value, 0)
    if isinstance(value, float) and value.is_integer():
        return max(int(value), 0)
    if isinstance(value, str) and re.match(r"^\d+$", value.strip()):
        return max(int(value.strip()), 0)
    return None


def extract_field_mapping(amis_config: Dict[str, Any]) -> Dict[str, Any]:
    main_fields = []
    sub_fields = []
    seq_field = "Seqnum"          # 默认序号字段（整数，从1开始）
    index_field = "index"         # 默认索引字段（字符串，从'0'开始）

    def traverse(controls: List[Dict], context_label: str = ""):
        nonlocal seq_field, index_field
        if not isinstance(controls, list):
            return
        for control in controls:
            if not isinstance(control, dict):
                continue

            # 静态文本 -> 上下文标签
            if control.get("type") == "static" and control.get("tpl"):
                context_label = clean_label(control.get("tpl", ""))
                if "controls" in control:
                    traverse(control["controls"], context_label)
                continue

            # 主表字段 (mainTableData.)
            if control.get("name") and isinstance(control["name"], str) and control["name"].startswith("mainTableData."):
                field_name = control["name"].replace("mainTableData.", "")
                label = clean_label(control.get("label", ""))
                if not label:
                    label = context_label
                field_type = normalize_field_type(control.get("type", "text"))
                precision = None
                if field_type == "number":
                    precision = normalize_precision(control.get("precision"))
                main_fields.append({
                    "name": field_name,
                    "label": label,
                    "type": field_type,
                    "precision": precision,
                })
                context_label = ""

            # 子表字段 - 平铺定义 (subTableData[0].xxx)
            if control.get("name") and isinstance(control["name"], str) and re.match(r'subTableData\[\d+\]\.', control["name"]):
                field_name = re.sub(r'subTableData\[\d+\]\.', '', control["name"])
                label = clean_label(control.get("label", ""))
                if not label:
                    label = context_label
                quick_edit = control.get("quickEdit")
                if isinstance(quick_edit, dict):
                    field_type = normalize_field_type(quick_edit.get("type", "text"))
                    precision = normalize_precision(quick_edit.get("precision")) if field_type == "number" else None
                else:
                    field_type = normalize_field_type(control.get("type", "text"))
                    precision = normalize_precision(control.get("precision")) if field_type == "number" else None
                sub_fields.append({
                    "name": field_name,
                    "label": label,
                    "type": field_type,
                    "precision": precision,
                })
                context_label = ""

            # 子表字段 - form-tables 标准组件
            if control.get("type") == "form-tables" and control.get("name") == "subTableData":
                seq_field = control.get("seqFieldName", "Seqnum")
                columns = control.get("columns", [])
                for col in columns:
                    col_name = col.get("name")
                    if not col_name:
                        continue
                    col_label = clean_label(col.get("label", col_name))
                    # 修复点：quickEdit 可能是 false，需要安全处理
                    quick_edit = col.get("quickEdit")
                    if isinstance(quick_edit, dict):
                        field_type = normalize_field_type(quick_edit.get("type", "text"))
                        precision = normalize_precision(quick_edit.get("precision")) if field_type == "number" else None
                    else:
                        field_type = normalize_field_type(col.get("type", "text"))
                        precision = normalize_precision(col.get("precision")) if field_type == "number" else None
                    sub_fields.append({
                        "name": col_name,
                        "label": col_label,
                        "type": field_type,
                        "precision": precision
                    })
                continue

            # 递归处理嵌套结构
            if "controls" in control:
                traverse(control["controls"], context_label)
            if "body" in control:
                body = control["body"]
                if isinstance(body, dict):
                    traverse([body], context_label)
                elif isinstance(body, list):
                    traverse(body, context_label)
            if "columns" in control and isinstance(control["columns"], list):
                for col in control["columns"]:
                    if "controls" in col:
                        traverse(col["controls"], context_label)

    body = amis_config.get("body", [])
    traverse(body)

    # 主表字段去重
    seen = set()
    unique_main = []
    for f in main_fields:
        if f["name"] not in seen:
            seen.add(f["name"])
            unique_main.append(f)
    main_fields = unique_main

    # 子表字段去重
    seen = set()
    unique_sub = []
    for f in sub_fields:
        if f["name"] not in seen:
            seen.add(f["name"])
            unique_sub.append(f)
    sub_fields = unique_sub

    # 只有配置中真实存在子表字段时，才补全序号字段。
    if sub_fields:
        existing_names = {f["name"] for f in sub_fields}
        if index_field not in existing_names:
            sub_fields.append({
                "name": index_field,
                "label": "索引",
                "type": "text",      # 字符串类型
                "precision": None
            })
            existing_names.add(index_field)
        if seq_field not in existing_names:
            sub_fields.append({
                "name": seq_field,
                "label": "序号",
                "type": "number",
                "precision": 0       # 整数
            })

    print(f"[日志] 提取到主表字段: {len(main_fields)} 个")
    print(f"[日志] 提取到子表字段: {len(sub_fields)} 个")
    if sub_fields:
        print(f"[日志] 子表字段示例: {[f['name'] for f in sub_fields[:10]]}")

    return {
        "main_fields": main_fields,
        "sub_fields": sub_fields,
        "seq_field": seq_field,
        "index_field": index_field
    }

def build_field_description(mapping: Dict[str, Any]) -> str:
    lines = []
    main_fields = mapping.get("main_fields", [])
    sub_fields = mapping.get("sub_fields", [])
    seq_field = mapping.get("seq_field", "Seqnum")
    index_field = mapping.get("index_field", "index")

    if main_fields:
        lines.append("## 主表字段列表")
        lines.append("每个字段有一个「标签」（label），请在 Excel 中寻找与该标签文本最相似的单元格作为标签位置。")
        lines.append("取值规则：标签单元格的**右侧相邻单元格**（同一行下一列）或**下方相邻单元格**（下一行同一列）的值。")
        lines.append("如果找不到匹配，设为 null。")
        lines.append("")
        for f in main_fields:
            label = f.get("label", "")
            type_info = f"类型: {f['type']}"
            if f.get("precision") is not None:
                type_info += f", 保留 {f['precision']} 位小数"
            if label:
                lines.append(f"- 标签「{label}」 → 字段 `{f['name']}` ({type_info})")
            else:
                lines.append(f"- 字段 `{f['name']}` (无明确标签，需根据上下文推断) ({type_info})")
        lines.append("")

    if sub_fields:
        lines.append("## 子表字段列表")
        lines.append("子表每行对应一个逻辑记录（例如一组强度数据）。你需要识别 Excel 中的表格结构，根据字段标签找到对应列，然后逐行提取数据。")
        lines.append(f"每行必须包含两个自动生成的序号字段：")
        lines.append(f"  - `{index_field}`: 字符串类型，从 \"0\" 开始递增（\"0\", \"1\", \"2\", ...）")
        lines.append(f"  - `{seq_field}`: 整数类型，从 1 开始递增（1, 2, 3, ...）")
        lines.append("这两个字段不来自 Excel，请直接按顺序生成。")
        lines.append("只输出以下定义的字段，不要自创字段。")
        lines.append("")
        for f in sub_fields:
            type_info = f"类型: {f['type']}"
            if f.get("precision") is not None:
                type_info += f", 保留 {f['precision']} 位小数"
            note = ""
            if f["name"] == seq_field:
                note = " (此为显示序号字段，自动生成)"
            elif f["name"] == index_field:
                note = " (此为内部索引字段，自动生成)"
            lines.append(f"- `{f['name']}`: 标签「{f['label']}」 ({type_info}){note}")
        lines.append("")
    else:
        lines.append("## 子表字段说明")
        lines.append("配置中未定义子表字段，`subTableData` 必须返回空数组。")
        lines.append("")

    return "\n".join(lines)
