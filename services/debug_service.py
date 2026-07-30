import json
from pathlib import Path
from typing import Any, Optional, Tuple

from services.template_service import reverse_mojibake_payload, reverse_mojibake_text


def write_debug_file(request_id: str, name: str, content: Any, debug_dir: Path) -> None:
    try:
        target_dir = debug_dir / request_id
        target_dir.mkdir(parents=True, exist_ok=True)
        target_file = target_dir / name
        if isinstance(content, str):
            target_file.write_text(content, encoding="utf-8")
        else:
            target_file.write_text(json.dumps(content, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception as exc:
        print(f"[告警] 调试文件写入失败: {name}, 错误={exc}")


def debug_import_log(message: str) -> None:
    print(message)


def parse_form_json_debug(raw: Optional[str], field_name: str) -> Tuple[Any, Optional[str]]:
    if raw is None or raw == "":
        return None, None
    try:
        return json.loads(raw), None
    except json.JSONDecodeError as exc:
        return raw, f"{field_name} JSON parse failed: {exc}"


def preview_debug_value(value: Any, max_chars: int = 1200) -> str:
    text = json.dumps(value, ensure_ascii=False, indent=2) if not isinstance(value, str) else value
    if len(text) <= max_chars:
        return text
    return f"{text[:max_chars]}... <已截断, 总字符数={len(text)}>"


def log_incoming_params_debug(
    request_id: str,
    filename: str,
    table_id: str,
    lib_name: str,
    main_table_data: Optional[str],
    sub_table_data: Optional[str],
    debug_import: bool,
    write_debug_file_fn,
) -> None:
    decoded_filename = reverse_mojibake_text(filename)
    if not debug_import:
        print(
            f"[部署] 导入参数: request_id={request_id}, table_id={table_id}, "
            f"lib_name={lib_name}, filename={decoded_filename}, "
            f"mainTableData_chars={len(main_table_data or '')}, "
            f"subTableData_chars={len(sub_table_data or '')}"
        )
        return

    parsed_main, main_error = parse_form_json_debug(main_table_data, "mainTableData")
    parsed_sub, sub_error = parse_form_json_debug(sub_table_data, "subTableData")
    decoded_main = reverse_mojibake_payload(parsed_main)
    decoded_sub = reverse_mojibake_payload(parsed_sub)

    print("[调试] ===== 接收到的导入参数 =====")
    print(f"[调试] request_id={request_id}")
    print(f"[调试] table_id={table_id}")
    print(f"[调试] lib_name={lib_name}")
    print(f"[调试] 原始文件名={filename}")
    print(f"[调试] 解码后文件名={decoded_filename}")
    print(f"[调试] mainTableData 原始字符数={len(main_table_data or '')}")
    print(f"[调试] subTableData 原始字符数={len(sub_table_data or '')}")
    if main_error:
        print(f"[调试] {main_error}")
    if sub_error:
        print(f"[调试] {sub_error}")
    print(f"[调试] mainTableData 解码预览={preview_debug_value(decoded_main)}")
    print(f"[调试] subTableData 解码预览={preview_debug_value(decoded_sub)}")
    print("[调试] ==================================")

    write_debug_file_fn(request_id, "incoming_params.json", {
        "request_id": request_id,
        "filename": filename,
        "decoded_filename": decoded_filename,
        "table_id": table_id,
        "lib_name": lib_name,
        "mainTableData": decoded_main,
        "subTableData": decoded_sub,
        "mainTableData_raw": main_table_data,
        "subTableData_raw": sub_table_data,
    })
