import os
import json
import time
import re
import asyncio
import httpx
import logging
import io
import sys
from copy import deepcopy
from contextlib import asynccontextmanager
from pathlib import Path
from uuid import uuid4
from dotenv import load_dotenv
from fastapi import FastAPI, UploadFile, File, HTTPException, Form, APIRouter, Request
from fastapi.middleware.cors import CORSMiddleware
from langchain_openai import ChatOpenAI
from pydantic import BaseModel
from typing import Dict, Any, Optional, Tuple, List
from starlette.concurrency import run_in_threadpool
from utils.excel_parser import parse_excel_to_text, format_cell_value
from utils.schema_utils import build_field_description
from java_client import JavaServiceClient
from services.llm_service import call_llm_with_retry, try_fix_json
from services.schema_service import get_schema_context
from services.postprocess_service import postprocess_json, ensure_param_structure
from services.response_log_service import log_response_data_summary
from services.main_table_service import enrich_main_table_values, extract_main_values_from_workbook
from services.excel_layout_service import analyze_workbook_layout
from services.layout_binding_shadow_service import build_layout_binding_shadow
from services.layout_value_shadow_service import extract_layout_values_shadow
from services.target_plan_service import (
    TargetPlan,
    build_param_target_plan,
    build_schema_target_plan,
)
from services.schema_rule_service import (
    build_schema_axis_pair_main_seed,
    build_schema_label_value_main_seed,
    build_schema_repeating_main_seed,
    build_schema_rule_seed,
    build_schema_subtable_matrix_seed,
    decide_schema_rule_candidates,
    filter_mapping_for_llm,
    merge_schema_rule_and_llm_result,
    merge_schema_rule_seeds,
)
from services.template_service import parse_frontend_templates
from services.subtable_definition_service import restore_subtable_definition_fields
from services.subtable_normalizer_service import (
    is_inserted_sub_row,
    normalize_schema_less_sub_rows,
    same_parent_hint,
    to_int,
)
from services.workbook_snapshot import WorkbookSnapshot
from services.xml_hint_service import extract_main_field_hints as extract_main_field_hints_from_xml
from services.debug_service import (
    write_debug_file as write_debug_file_to_dir,
    debug_import_log as emit_debug_import_log,
    parse_form_json_debug,
    preview_debug_value,
    log_incoming_params_debug as log_incoming_params_debug_impl,
)

load_dotenv()

logger = logging.getLogger("excel_importer")
logging.basicConfig(level=os.getenv("LOG_LEVEL", "INFO").upper())


def configure_stdio_encoding() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


configure_stdio_encoding()


def normalize_project_prefix(prefix: str) -> str:
    prefix = (prefix or "").strip()
    if not prefix or prefix == "/":
        return ""
    if not prefix.startswith("/"):
        prefix = f"/{prefix}"
    return prefix.rstrip("/")


def env_bool(name: str, default: bool = False) -> bool:
    value = os.getenv(name)
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "yes", "on"}


PROJECT_PREFIX = normalize_project_prefix(os.getenv("PROJECT_PREFIX", "/"))
DEBUG_IMPORT = env_bool("DEBUG_IMPORT", False)
DEBUG_DIR = Path(os.getenv("DEBUG_DIR", "debug"))
SCHEMA_CACHE_TTL_SECONDS = int(os.getenv("SCHEMA_CACHE_TTL_SECONDS", "60"))
MAX_UPLOAD_SIZE_BYTES = int(os.getenv("MAX_UPLOAD_SIZE_MB", "20")) * 1024 * 1024
MAX_EXCEL_TEXT_CHARS = int(os.getenv("MAX_EXCEL_TEXT_CHARS", "120000"))
_schema_cache: Dict[Tuple[str, str], Tuple[float, Dict[str, Any], Dict[str, Any], str]] = {}
_schema_cache_lock = asyncio.Lock()
_schema_inflight: Dict[Tuple[str, str], asyncio.Task] = {}


def write_debug_file(request_id: str, name: str, content: Any) -> None:
    write_debug_file_to_dir(request_id, name, content, DEBUG_DIR)


def debug_import_log(message: str) -> None:
    if DEBUG_IMPORT:
        emit_debug_import_log(message)


def log_incoming_params_debug(
    request_id: str,
    filename: str,
    table_id: str,
    lib_name: str,
    main_table_data: Optional[str],
    sub_table_data: Optional[str],
) -> None:
    log_incoming_params_debug_impl(
        request_id=request_id,
        filename=filename,
        table_id=table_id,
        lib_name=lib_name,
        main_table_data=main_table_data,
        sub_table_data=sub_table_data,
        debug_import=DEBUG_IMPORT,
        write_debug_file_fn=write_debug_file,
    )

SILICONFLOW_API_KEY = os.getenv("SILICONFLOW_API_KEY")
SILICONFLOW_BASE_URL = os.getenv("SILICONFLOW_BASE_URL", "https://api.siliconflow.cn/v1")
MODEL_NAME = os.getenv("MODEL_NAME", "Pro/MiniMaxAI/MiniMax-M2.5")


def log_deployment_config() -> None:
    print(
        "[启动] 运行配置: "
        f"python={sys.version.split()[0]}, "
        f"项目前缀={PROJECT_PREFIX or '/'}, "
        f"日志级别={os.getenv('LOG_LEVEL', 'INFO').upper()}, "
        f"导入调试={DEBUG_IMPORT}, "
        f"调试目录={DEBUG_DIR}, "
        f"schema缓存秒数={SCHEMA_CACHE_TTL_SECONDS}s, "
        f"上传上限MB={MAX_UPLOAD_SIZE_BYTES // 1024 // 1024}, "
        f"Excel文本上限字符={MAX_EXCEL_TEXT_CHARS}"
    )
    print(
        "[启动] LLM 配置: "
        f"模型={MODEL_NAME}, "
        f"地址={SILICONFLOW_BASE_URL}, "
        f"密钥已配置={bool(SILICONFLOW_API_KEY)}, "
        f"密钥长度={len(SILICONFLOW_API_KEY or '')}"
    )


log_deployment_config()
if not SILICONFLOW_API_KEY:
    print("[启动][错误] 缺少 SILICONFLOW_API_KEY，服务无法启动")
    raise ValueError("SILICONFLOW_API_KEY is required")

llm = ChatOpenAI(
    model=MODEL_NAME,
    temperature=0,
    openai_api_key=SILICONFLOW_API_KEY,
    openai_api_base=SILICONFLOW_BASE_URL,
    max_retries=1,
    max_tokens=16000,
    model_kwargs={"response_format": {"type": "json_object"}}
)


@asynccontextmanager
async def lifespan(app: FastAPI):
    java_client = JavaServiceClient()
    app.state.java_client = java_client
    print(
        "[启动] Java 客户端配置: "
        f"地址={java_client.base_url}, "
        f"系统类型={java_client.system_type}, "
        f"超时={java_client.timeout}, "
        f"最大重试={java_client.max_retries}"
    )
    print(
        "[启动] FastAPI 已就绪: "
        f"文档地址={app.docs_url}, OpenAPI地址={app.openapi_url}, "
        f"路由前缀={PROJECT_PREFIX or '/'}"
    )
    try:
        yield
    finally:
        print("[启动] 正在关闭 Java 客户端")
        await app.state.java_client.close()


app = FastAPI(title="Excel 导入接口",
              docs_url=f"{PROJECT_PREFIX}/docs" if PROJECT_PREFIX else "/docs",
              redoc_url=f"{PROJECT_PREFIX}/redoc" if PROJECT_PREFIX else "/redoc",
              openapi_url=f"{PROJECT_PREFIX}/openapi.json" if PROJECT_PREFIX else "/openapi.json",
              lifespan=lifespan)
router = APIRouter(prefix=PROJECT_PREFIX)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


class ImportResponse(BaseModel):
    success: bool
    data: Dict[str, Any]
    error: Optional[str] = None


def normalize_datetime(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    if re.match(r'^\d{2}:\d{2}(:\d{2})?$', value):
        return value
    if re.match(r'^\d{4}-\d{2}-\d{2}$', value):
        return f"{value} 00:00:00"
    if re.match(r'^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$', value):
        return value
    return value



def reverse_mojibake_text(value: str) -> str:
    if not isinstance(value, str) or not value:
        return value
    try:
        return value.encode("latin1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        pass
    try:
        latin1_mojibake = value.encode("gbk").decode("utf-8")
        return latin1_mojibake.encode("latin1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return value


def reverse_mojibake_payload(value: Any) -> Any:
    if isinstance(value, str):
        return reverse_mojibake_text(value)
    if isinstance(value, list):
        return [reverse_mojibake_payload(item) for item in value]
    if isinstance(value, dict):
        return {key: reverse_mojibake_payload(item) for key, item in value.items()}
    return value



def extract_main_field_hints(xml_data_bean: Any) -> list[Dict[str, Any]]:
    return extract_main_field_hints_from_xml(
        xml_data_bean,
        reverse_mojibake_payload,
        reverse_mojibake_text,
    )

def as_list(value: Any) -> list[Any]:
    return value if isinstance(value, list) else []


def first_non_empty(*values: Any) -> Any:
    for value in values:
        if value not in (None, ""):
            return value
    return None


def parse_int_like(value: Any) -> Optional[int]:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, str):
        text = value.strip()
        if re.fullmatch(r"-?\d+", text):
            return int(text)
        if re.fullmatch(r"-?\d+\.0+", text):
            return int(float(text))
    return None


TEXT_VALUE_OPTIONS = {
    1: {"0": "不通过", "1": "通过"},
    2: {"0": "不满足设计要求", "1": "满足设计要求"},
    3: {"0": "不符合", "1": "符合"},
    4: {"0": "有空洞有杂物", "1": "无空洞无杂物"},
    5: {"0": "不满足设计要求", "1": "满足设计要求"},
}

def value_type_of(row: Dict[str, Any]) -> int:
    return parse_int_like(raw_value_type_of(row)) or 0


def should_assign_cur_design(row: Dict[str, Any]) -> bool:
    rule_id = parse_int_like(first_non_empty(
        row.get("ruleId"),
        row.get("ruleID"),
        row.get("RuleID"),
        row.get("ruleid"),
    ))
    need_design = parse_int_like(first_non_empty(
        row.get("needDesign"),
        row.get("needdesign"),
        row.get("NeedDesign"),
        row.get("need_design"),
    ))
    return rule_id != 0 and need_design != 0


def raw_value_type_of(row: Dict[str, Any]) -> Any:
    return first_non_empty(
        row.get("valueType"),
        row.get("valuetype"),
        row.get("value_type"),
        row.get("ValueType"),
    )


def normalize_text_measurement_value(value: Any, value_type: int) -> tuple[str, str]:
    options = TEXT_VALUE_OPTIONS.get(value_type) or TEXT_VALUE_OPTIONS[1]
    raw = str(value).strip()
    normalized = normalize_semantic_text(raw)
    if raw in options:
        return raw, options[raw]

    reverse_options = {normalize_semantic_text(label): code for code, label in options.items()}
    if normalized in reverse_options:
        code = reverse_options[normalized]
        return code, options[code]

    number_match = re.fullmatch(r"-?\d+(?:\.\d+)?", normalized)
    if number_match:
        code = "1" if float(normalized) > 0 else "0"
        return code, options[code]

    return raw, raw


def normalize_row_measurement_values(row: Dict[str, Any], values: list[str]) -> tuple[list[str], list[str], Optional[list[str]]]:
    cleaned_values = compact_measurement_values(values)
    value_type = value_type_of(row)
    if DEBUG_IMPORT:
        print(
            f"[调试][回退] 实测值归一化: "
            f"检查项={row.get('checkList')}, 原始类型={raw_value_type_of(row)}, "
            f"解析类型={value_type}, 值={cleaned_values}"
        )
    if value_type <= 0:
        return cleaned_values, [], None

    detail_ids: list[str] = []
    detail_labels: list[str] = []
    for value in cleaned_values:
        detail_id, label = normalize_text_measurement_value(value, value_type)
        detail_ids.append(detail_id)
        detail_labels.append(label)
    return detail_ids, detail_labels, detail_ids


def normalize_template_key_part(value: Any) -> str:
    return normalize_semantic_text(value)


# ========== 层级匹配核心改动 ==========
def check_name_level(field_name: str) -> Optional[int]:
    if field_name == "checkName":
        return 0
    match = re.fullmatch(r"checkName(\d+)", field_name)
    if not match:
        return None
    return int(match.group(1))


def is_check_name_field(field_name: str) -> bool:
    return check_name_level(field_name) is not None


def check_name_fields(row: Dict[str, Any]) -> list[str]:
    fields = [key for key in row.keys() if is_check_name_field(str(key))]
    return sorted(fields, key=lambda key: check_name_level(str(key)) or 0)


def check_name_path(row: Dict[str, Any]) -> list[str]:
    path: list[str] = []
    for field in check_name_fields(row):
        value = normalize_semantic_text(row.get(field))
        if value and not is_empty_measurement(value):
            path.append(value)
    return path


def check_name_path_depth(row: Dict[str, Any]) -> int:
    return len(check_name_path(row))


def deepest_check_name_level(row: Dict[str, Any]) -> int:
    deepest = -1
    for field in check_name_fields(row):
        value = normalize_semantic_text(row.get(field))
        if value and not is_empty_measurement(value):
            level = check_name_level(field)
            if level is not None:
                deepest = max(deepest, level)
    return deepest


def get_checklist_hierarchy(check_list: str) -> List[str]:
    """
    将编号拆分为前缀列表，例如 '7.2.1' -> ['7', '7.2', '7.2.1']
    """
    if not check_list:
        return []
    parts = check_list.split('.')
    return ['.'.join(parts[:i+1]) for i in range(len(parts))]


def subtable_template_key(row: Dict[str, Any]) -> tuple[str, ...]:
    """
    使用编号 + 动态 checkName 层级 + 关键定义字段定位模板行。
    只用 checkList 前缀会让同编号、多层级的检查项恢复到同一行。
    """
    parts = [
        normalize_check_list_value(row.get("checkList")),
        normalize_check_list_value(row.get("ownCheckList")),
        *check_name_path(row),
        normalize_template_key_part(row.get("aSelfId")),
        normalize_template_key_part(row.get("ruleId")),
        normalize_template_key_part(row.get("sortList")),
        normalize_template_key_part(row.get("orgCheckValue")),
        normalize_template_key_part(row.get("checkValue")),
        normalize_template_key_part(row.get("checkMM")),
    ]
    return tuple(parts)


def measurement_candidate_keys(row: Dict[str, Any]) -> List[str]:
    """
    生成候选匹配键：基于编号的各层前缀。
    """
    check_list = normalize_check_list_value(row.get("checkList"))
    hierarchy = get_checklist_hierarchy(check_list)
    # 优先返回最长前缀（最具体），然后逐渐缩短。
    return list(reversed(hierarchy)) if hierarchy else []


def select_measurement_key(
    row: Dict[str, Any],
    measurement_rows: Dict[str, list[list[str]]],
    assigned_keys: set[str],
) -> Optional[str]:
    """
    在 measurement_rows 中根据编号前缀选择匹配的 key。
    """
    for key in measurement_candidate_keys(row):
        if key in measurement_rows and key not in assigned_keys:
            return key
    return None


def select_exact_measurement_key(
    row: Dict[str, Any],
    measurement_rows: Dict[str, list[list[str]]],
    assigned_keys: set[str],
) -> Optional[str]:
    check_list = normalize_check_list_value(row.get("checkList"))
    if check_list and check_list in measurement_rows and check_list not in assigned_keys:
        return check_list
    return None


def measurement_record_score(row: Dict[str, Any], record: Dict[str, Any]) -> float:
    """
    计算模板行与实测记录的匹配分数：
    主要依据编号前缀匹配，语义相似度作为辅助（仅当编号无法匹配时使用）。
    """
    row_cl = normalize_check_list_value(row.get("checkList"))
    record_cl = normalize_check_list_value(record.get("checkList"))

    # 编号能确定大组，最终归属仍要看 checkName 层级路径。
    if row_cl and record_cl and row_cl != record_cl and not row_cl.startswith(f"{record_cl}."):
        return 0.0

    template_text = template_measurement_text(row)
    record_text = normalize_semantic_text(record.get("contextText"))
    if not template_text or not record_text:
        return 0.0

    score = 0.0
    if row_cl and record_cl and (row_cl == record_cl or row_cl.startswith(f"{record_cl}.")):
        score += 1.0

    name_path = check_name_path(row)
    matched_depth = 0
    for name in name_path:
        if name and name in record_text:
            matched_depth += 1
        else:
            break

    if name_path:
        if matched_depth == 0:
            return 0.0
        # 层级匹配越深，越接近最终 checkName，优先级越高。
        score += matched_depth * 2.0
        if matched_depth == len(name_path):
            score += 0.5

    for value_field in ("orgCheckValue", "checkValue", "checkMM"):
        value = normalize_semantic_text(row.get(value_field))
        if value and not is_empty_measurement(value) and value in record_text:
            score += 0.8
            break

    score += semantic_similarity(template_text, record_text) * 0.2
    return score


def row_parent_check_list(row: Dict[str, Any]) -> str:
    """
    返回当前行的父级编号（去掉最后一级）
    """
    check_list = normalize_check_list_value(row.get("checkList"))
    parts = check_list.split('.')
    if len(parts) <= 1:
        return check_list
    return '.'.join(parts[:-1])


def has_specific_measurement_definition(row: Dict[str, Any]) -> bool:
    """
    判断该模板行是否包含具体检查定义。
    checkName 层级越深，越接近最终检查项；规定值字段作为补充。
    """
    if deepest_check_name_level(row) > 0:
        return True
    for field in ("orgCheckValue", "checkValue", "checkMM"):
        value = normalize_semantic_text(row.get(field))
        if value and not is_empty_measurement(value):
            return True
    return False


def template_measurement_text(row: Dict[str, Any]) -> str:
    """
    生成用于语义匹配的模板文本，动态包含 checkName/checkName1/checkName2...
    """
    parts = [
        row.get("ownCheckList"),
        *check_name_path(row),
        row.get("orgCheckValue"),
        row.get("checkValue"),
        row.get("checkMM"),
        row.get("checkMethod"),
    ]
    return " ".join(normalize_semantic_text(part) for part in parts if normalize_semantic_text(part))


def measurement_record_path_match_depth(row: Dict[str, Any], record: Dict[str, Any]) -> int:
    record_text = normalize_semantic_text(record.get("contextText"))
    matched_depth = 0
    for name in check_name_path(row):
        if name and name in record_text:
            matched_depth += 1
        else:
            break
    return matched_depth


def clear_measurement_fields(row: Dict[str, Any]) -> None:
    row["detailList"] = []
    row["detailLabelList"] = []
    row["detailListResult"] = []
    row.pop("detailIdList", None)
    row.pop("curDesign", None)


# ========== 以下函数保持原有逻辑 ==========
def normalize_semantic_text(value: Any) -> str:
    text = reverse_mojibake_text(str(value or ""))
    return re.sub(r"\s+", "", text).strip()


def contains_any_semantic(text: Any, words: tuple[str, ...]) -> bool:
    normalized = normalize_semantic_text(text)
    return any(word in normalized for word in words)


def normalize_check_list_value(value: Any) -> str:
    text = normalize_semantic_text(value)
    match = re.match(r"^(\d+(?:\.\d+)*)", text)
    return match.group(1) if match else ""


def check_list_prefixes(check_list: str) -> list[str]:
    parts = [part for part in check_list.split(".") if part]
    prefixes: list[str] = []
    for end in range(1, len(parts) + 1):
        prefixes.append(".".join(parts[:end]))
    return prefixes


def unique_ordered(values: list[str]) -> list[str]:
    seen: set[str] = set()
    ordered: list[str] = []
    for value in values:
        if value and value not in seen:
            seen.add(value)
            ordered.append(value)
    return ordered


def effective_cell_value(sheet, row_idx: int, col_idx: int) -> str:
    value = format_cell_value(sheet.cell(row_idx, col_idx).value)
    if value:
        return reverse_mojibake_text(value)
    for merged_range in sheet.merged_cells.ranges:
        if (
            merged_range.min_row <= row_idx <= merged_range.max_row
            and merged_range.min_col <= col_idx <= merged_range.max_col
        ):
            return reverse_mojibake_text(format_cell_value(sheet.cell(merged_range.min_row, merged_range.min_col).value))
    return ""


def extract_left_context_values(sheet, row_idx: int, first_measurement_col: int) -> list[str]:
    values: list[str] = []
    for col_idx in range(1, first_measurement_col):
        value = effective_cell_value(sheet, row_idx, col_idx)
        if value and value not in values:
            values.append(value)
    return values


def measurement_context_key(check_list: str, context_values: list[str]) -> str:
    semantic_parts = [
        normalize_semantic_text(value)
        for value in context_values
        if normalize_semantic_text(value) and not re.fullmatch("\\d+[△]?", normalize_semantic_text(value))
    ]
    return f"{check_list}|{'|'.join(semantic_parts)}"


def measurement_value_type_from_context(context_values: list[str]) -> str:
    context_text = normalize_semantic_text(" ".join(context_values))
    if "实测值" in context_text or "实测" in context_text:
        return "actual"
    if "偏差值" in context_text or "偏差" in context_text:
        return "deviation"
    return "unknown"


def paired_measurement_context_key(record: Dict[str, Any]) -> str:
    semantic_parts: list[str] = []
    for value in record.get("contextValues") or []:
        normalized = normalize_semantic_text(value)
        if not normalized:
            continue
        if normalized in {"实测", "实测值", "偏差", "偏差值"}:
            continue
        if re.fullmatch("\\d+[△]?", normalized):
            continue
        semantic_parts.append(normalized)
    return "|".join([
        f"sheet:{record.get('sheetIndex')}",
        normalize_check_list_value(record.get("checkList")),
        str(record.get("curDesign") or ""),
        *semantic_parts,
    ])


def filter_paired_actual_deviation_records(records: list[Dict[str, Any]]) -> list[Dict[str, Any]]:
    grouped: Dict[str, list[Dict[str, Any]]] = {}
    for record in records:
        grouped.setdefault(paired_measurement_context_key(record), []).append(record)

    filtered: list[Dict[str, Any]] = []
    removed_count = 0
    for group_records in grouped.values():
        types = {record.get("measurementType") for record in group_records}
        if not ("actual" in types and "deviation" in types):
            filtered.extend(group_records)
            continue

        has_design = any(record.get("curDesign") not in (None, "") for record in group_records)
        preferred_type = "actual" if has_design else "deviation"
        kept = [record for record in group_records if record.get("measurementType") == preferred_type]
        removed_count += len(group_records) - len(kept)
        filtered.extend(kept)

    filtered.sort(key=lambda record: (to_int(record.get("sheetIndex")) or 0, to_int(record.get("row")) or 0))
    if removed_count:
        print(
            f"[日志] 回退实测值/偏差值成对过滤: "
            f"分组数={len(grouped)}, 移除数={removed_count}"
        )
    return filtered


def group_measurement_records(records: list[Dict[str, Any]]) -> Dict[str, list[Dict[str, Any]]]:
    grouped: Dict[str, list[Dict[str, Any]]] = {}
    for record in records:
        key = str(record.get("contextKey") or f"{record.get('checkList')}|row:{record.get('row')}")
        grouped.setdefault(key, []).append(record)
    return grouped


def measurement_group_values(records: list[Dict[str, Any]]) -> list[list[str]]:
    return [compact_measurement_values(record.get("values") or []) for record in records]


def measurement_group_payloads(records: list[Dict[str, Any]]) -> list[Dict[str, Any]]:
    return [
        {
            "values": compact_measurement_values(record.get("values") or []),
            "curDesign": record.get("curDesign"),
        }
        for record in records
    ]


def select_semantic_measurement_group(
    row: Dict[str, Any],
    grouped_records: Dict[str, list[Dict[str, Any]]],
    assigned_keys: set[str],
) -> tuple[Optional[str], float]:
    best_key = None
    best_score = 0.0
    for key, records in grouped_records.items():
        if key in assigned_keys or not records:
            continue
        score = max(measurement_record_score(row, record) for record in records)
        if score > best_score:
            best_key = key
            best_score = score
    return best_key, best_score


def measurement_group_sort_key(records: list[Dict[str, Any]]) -> tuple[int, int]:
    if not records:
        return (10**9, 10**9)
    first = records[0]
    return (to_int(first.get("sheetIndex")) or 0, to_int(first.get("row")) or 0)


def select_semantic_measurement_groups(
    row: Dict[str, Any],
    grouped_records: Dict[str, list[Dict[str, Any]]],
    assigned_keys: set[str],
    threshold: float = 0.65,
) -> tuple[list[str], float]:
    scored: list[tuple[str, float, int, tuple[int, int]]] = []
    for key, records in grouped_records.items():
        if key in assigned_keys or not records:
            continue
        best_record_score = 0.0
        best_match_depth = 0
        for record in records:
            record_score = measurement_record_score(row, record)
            record_depth = measurement_record_path_match_depth(row, record)
            if record_score > best_record_score or (
                record_score == best_record_score and record_depth > best_match_depth
            ):
                best_record_score = record_score
                best_match_depth = record_depth
        score = best_record_score
        if score >= threshold:
            scored.append((key, score, best_match_depth, measurement_group_sort_key(records)))
    if not scored:
        return [], 0.0

    path_depth = check_name_path_depth(row)
    if path_depth > 1:
        max_depth = max(depth for _key, _score, depth, _sort_key in scored)
        scored = [item for item in scored if item[2] == max_depth]

    scored.sort(key=lambda item: item[3])
    return [key for key, _score, _depth, _sort_key in scored], max(score for _key, score, _depth, _sort_key in scored)


def find_item_columns(sheet, header_row: int, first_measurement_col: int) -> list[int]:
    item_cols: list[int] = []
    for row_idx in range(max(1, header_row - 3), header_row + 1):
        for col_idx in range(1, first_measurement_col):
            value = normalize_semantic_text(format_cell_value(sheet.cell(row_idx, col_idx).value))
            if value in {"项次", "序号"} or value.endswith("项次"):
                item_cols.append(col_idx)
    if item_cols:
        return sorted(set(item_cols))
    return list(range(1, min(first_measurement_col, 4)))


def find_check_list_before_measurements(sheet, row_idx: int, item_cols: list[int], first_measurement_col: int) -> str:
    for col_idx in item_cols:
        if col_idx >= first_measurement_col:
            continue
        normalized = normalize_check_list_value(format_cell_value(sheet.cell(row_idx, col_idx).value))
        if normalized:
            return normalized
    for col_idx in range(1, min(first_measurement_col, 4)):
        normalized = normalize_check_list_value(format_cell_value(sheet.cell(row_idx, col_idx).value))
        if normalized:
            return normalized
    return ""


def find_design_value(sheet, row_idx: int, design_col: Optional[int]) -> Optional[str]:
    if not design_col:
        return None
    value = effective_cell_value(sheet, row_idx, design_col)
    if is_empty_measurement(value):
        return None
    return value


def find_design_column(sheet, header_row: int, first_measurement_col: int) -> Optional[int]:
    for row_idx in range(max(1, header_row - 4), header_row + 1):
        for col_idx in range(1, first_measurement_col):
            value = normalize_semantic_text(effective_cell_value(sheet, row_idx, col_idx))
            if "设计" in value and "规定值" not in value and "允许偏差" not in value:
                return col_idx
    return None


def is_empty_measurement(value: str) -> bool:
    return normalize_semantic_text(value) in {"", "/", "-", "\\"}


def compact_measurement_values(values: list[Any]) -> list[str]:
    return [
        str(value).strip()
        for value in values
        if not is_empty_measurement(str(value))
    ]


def parse_numeric_measurements(values: list[str]) -> list[float]:
    numbers: list[float] = []
    for value in values:
        if is_empty_measurement(value):
            continue
        match = re.search(r"-?\d+(?:\.\d+)?", str(value))
        if match:
            numbers.append(float(match.group(0)))
    return numbers


def apply_measurement_stats(row: Dict[str, Any], values: list[str]) -> None:
    numbers = parse_numeric_measurements(values)
    if not numbers:
        return
    decimal_num = to_int(row.get("decimalNum"))
    row["checkAll"] = len(numbers)
    row["minDis"] = min(numbers)
    row["maxDis"] = max(numbers)
    avg_value = sum(numbers) / len(numbers)
    if decimal_num is not None:
        avg_value = round(avg_value, max(decimal_num, 0))
    row["avgValue"] = int(avg_value) if isinstance(avg_value, float) and avg_value.is_integer() else avg_value


def read_workbook_first_sheet(file_bytes: bytes, workbook_snapshot: Optional[WorkbookSnapshot] = None):
    if workbook_snapshot is not None:
        return None, workbook_snapshot.first_sheet
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=False)
    return wb, wb.worksheets[0] if wb.worksheets else None


def find_measurement_header(sheet) -> tuple[Optional[int], list[int], Optional[int], list[Dict[str, Any]]]:
    header_row = None
    measurement_cols: list[int] = []
    candidates: list[Dict[str, Any]] = []
    for row_idx in range(1, sheet.max_row + 1):
        numeric_cols = []
        numeric_values = []
        for col_idx in range(1, sheet.max_column + 1):
            value = format_cell_value(sheet.cell(row_idx, col_idx).value)
            if re.fullmatch(r"\d+", value):
                numeric_cols.append(col_idx)
                numeric_values.append(value)
        if len(numeric_cols) >= 3:
            context = " ".join(
                row_text(sheet, ctx_row)
                for ctx_row in range(max(1, row_idx - 2), min(sheet.max_row, row_idx + 1) + 1)
            )
            is_sequence = numeric_values[:3] == ["1", "2", "3"]
            has_measure_context = contains_any_semantic(
                context,
                ("实测", "偏差", "检查项目", "检验项目", "规定值", "允许偏差"),
            )
            candidates.append({
                "row": row_idx,
                "cols": numeric_cols,
                "values": numeric_values,
                "context": context[:200],
                "hasMeasureContext": has_measure_context,
                "isSequence": is_sequence,
            })
            if is_sequence and has_measure_context:
                header_row = row_idx
                measurement_cols = numeric_cols
                break

    if header_row is None and candidates:
        preferred = next((item for item in candidates if item["isSequence"]), candidates[0])
        header_row = preferred["row"]
        measurement_cols = preferred["cols"]
    design_col = find_design_column(sheet, header_row, measurement_cols[0]) if header_row and measurement_cols else None
    return header_row, measurement_cols, design_col, candidates


def extract_measurement_records(
    file_bytes: bytes,
    workbook_snapshot: Optional[WorkbookSnapshot] = None,
) -> list[Dict[str, Any]]:
    wb = None
    should_close_workbook = False
    try:
        import openpyxl

        debug_import_log(f"[调试][回退] 语义实测值提取开始: 文件字节数={len(file_bytes)}")
        if workbook_snapshot is not None:
            wb = workbook_snapshot.workbook
        else:
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=False)
            should_close_workbook = True
        if not wb.worksheets:
            debug_import_log("[调试][回退] 跳过语义实测值提取: 工作簿没有工作表")
            return []

        records: list[Dict[str, Any]] = []
        for sheet_idx, sheet in enumerate(wb.worksheets):
            header_row, measurement_cols, design_col, candidates = find_measurement_header(sheet)
            if DEBUG_IMPORT:
                print(
                    f"[调试][回退] 语义实测值工作表探测: "
                    f"工作表序号={sheet_idx}, 工作表名称={sheet.title}, 表头行={header_row}, "
                    f"实测值列={measurement_cols}, 设计值列={design_col}, "
                    f"候选数={len(candidates)}"
                )
            if not header_row or not measurement_cols:
                continue

            item_cols = find_item_columns(sheet, header_row, measurement_cols[0])
            current_check_list = ""
            for row_idx in range(header_row + 1, sheet.max_row + 1):
                current_text = row_text(sheet, row_idx)
                if contains_any_semantic(current_text, ("外观", "自检意见", "监理意见", "签名")):
                    break
                row_check_list = find_check_list_before_measurements(sheet, row_idx, item_cols, measurement_cols[0])
                if row_check_list:
                    current_check_list = row_check_list
                if not current_check_list:
                    continue

                raw_values = [format_cell_value(sheet.cell(row_idx, col_idx).value) for col_idx in measurement_cols]
                values = compact_measurement_values(raw_values)
                if not values:
                    continue

                context_values = extract_left_context_values(sheet, row_idx, measurement_cols[0])
                context_text = " ".join(context_values)
                measurement_type = measurement_value_type_from_context(context_values)
                record = {
                    "sheetIndex": sheet_idx,
                    "sheetTitle": sheet.title,
                    "row": row_idx,
                    "checkList": current_check_list,
                    "rowCheckList": row_check_list,
                    "values": values,
                    "curDesign": find_design_value(sheet, row_idx, design_col),
                    "measurementType": measurement_type,
                    "rawValues": raw_values,
                    "contextValues": context_values,
                    "contextText": context_text,
                    "contextKey": f"sheet:{sheet_idx}|{measurement_context_key(current_check_list, context_values)}",
                }
                if DEBUG_IMPORT:
                    print(
                        f"[调试][回退] 语义实测值记录: "
                        f"工作表序号={sheet_idx}, 行号={row_idx}, 检查项={current_check_list}, "
                        f"行检查项={row_check_list}, 类型={measurement_type}, 上下文={context_text[:220]}, "
                        f"设计值={record.get('curDesign')}, 实测值={values}"
                    )
                records.append(record)

        before_filter_count = len(records)
        records = filter_paired_actual_deviation_records(records)
        print(
            f"[日志] 回退语义实测值提取完成: "
            f"工作表数={len(wb.worksheets)}, 记录数={len(records)}, 过滤数={before_filter_count - len(records)}"
        )
        if DEBUG_IMPORT:
            print(
                f"[调试][回退] 已提取语义实测值记录: "
                f"{json.dumps([{'sheetIndex': r.get('sheetIndex'), 'row': r['row'], 'checkList': r['checkList'], 'measurementType': r.get('measurementType'), 'contextKey': r['contextKey'], 'values': r['values']} for r in records], ensure_ascii=False)}"
            )
        return records
    except Exception as exc:
        print(f"[告警] 语义实测值提取失败: {exc}")
        return []
    finally:
        if should_close_workbook and wb is not None:
            wb.close()


def extract_measurement_rows(
    file_bytes: bytes,
    workbook_snapshot: Optional[WorkbookSnapshot] = None,
) -> Dict[str, list[list[str]]]:
    wb = None
    try:
        debug_import_log(f"[调试][回退] 规则实测值提取开始: 文件字节数={len(file_bytes)}")
        wb, sheet = read_workbook_first_sheet(file_bytes, workbook_snapshot)
        if sheet is None:
            debug_import_log("[调试][回退] 跳过规则实测值提取: 工作簿没有工作表")
            return {}

        header_row, measurement_cols, design_col, candidates = find_measurement_header(sheet)
        if DEBUG_IMPORT:
            print(f"[调试][回退] 实测值表头候选: {json.dumps(candidates, ensure_ascii=False)}")

        if not header_row or not measurement_cols:
            debug_import_log("[调试][回退] 跳过规则实测值提取: 未找到表头行或实测值列")
            return {}

        item_cols = find_item_columns(sheet, header_row, measurement_cols[0])
        if DEBUG_IMPORT:
            print(f"[调试][回退] 实测值表头行={header_row}, 实测值列={measurement_cols}, 项目列={item_cols}")

        records: list[Dict[str, Any]] = []
        current_check_list = ""
        for row_idx in range(header_row + 1, sheet.max_row + 1):
            current_text = row_text(sheet, row_idx)
            if contains_any_semantic(current_text, ("外观", "自检意见", "监理意见", "签名")):
                break
            row_check_list = find_check_list_before_measurements(sheet, row_idx, item_cols, measurement_cols[0])
            if row_check_list:
                current_check_list = row_check_list
            if not current_check_list:
                debug_import_log(f"[调试][回退] 跳过实测值行: 未识别检查项, 行号={row_idx}, 文本={current_text[:160]}")
                continue

            raw_values = [format_cell_value(sheet.cell(row_idx, col_idx).value) for col_idx in measurement_cols]
            values = compact_measurement_values(raw_values)
            context_values = extract_left_context_values(sheet, row_idx, measurement_cols[0])
            measurement_type = measurement_value_type_from_context(context_values)
            if DEBUG_IMPORT:
                print(
                    f"[调试][回退] 扫描实测值行: 行号={row_idx}, 检查项={current_check_list}, "
                    f"行检查项={row_check_list}, 类型={measurement_type}, 原始值={raw_values}, 有效值={values}, 文本={current_text[:160]}"
                )
            if values:
                records.append({
                    "sheetIndex": 0,
                    "sheetTitle": getattr(sheet, "title", ""),
                    "row": row_idx,
                    "checkList": current_check_list,
                    "rowCheckList": row_check_list,
                    "values": values,
                    "curDesign": find_design_value(sheet, row_idx, design_col),
                    "measurementType": measurement_type,
                    "contextValues": context_values,
                })

        before_filter_count = len(records)
        records = filter_paired_actual_deviation_records(records)
        rows_by_check_list: Dict[str, list[list[str]]] = {}
        for record in records:
            rows_by_check_list.setdefault(str(record.get("checkList") or ""), []).append(
                compact_measurement_values(record.get("values") or [])
            )
        print(
            f"[日志] 回退检查项实测值提取完成: "
            f"分组数={len(rows_by_check_list)}, 行数={sum(len(rows) for rows in rows_by_check_list.values())}, "
            f"过滤数={before_filter_count - len(records)}"
        )
        if DEBUG_IMPORT:
            print(f"[调试][回退] 已提取实测值行: {json.dumps(rows_by_check_list, ensure_ascii=False)}")
        return rows_by_check_list
    except Exception as exc:
        print(f"[告警] 规则实测值提取失败: {exc}")
        return {}
    finally:
        if wb is not None:
            wb.close()


def measurement_rows_from_records(records: list[Dict[str, Any]]) -> Dict[str, list[list[str]]]:
    rows_by_check_list: Dict[str, list[list[str]]] = {}
    for record in records:
        if to_int(record.get("sheetIndex")) not in (None, 0):
            continue
        rows_by_check_list.setdefault(str(record.get("checkList") or ""), []).append(
            compact_measurement_values(record.get("values") or [])
        )
    print(
        f"[日志] 回退检查项实测值复用完成: "
        f"分组数={len(rows_by_check_list)}, 行数={sum(len(rows) for rows in rows_by_check_list.values())}, "
        f"来源=语义记录复用"
    )
    if DEBUG_IMPORT:
        print(f"[调试][回退] 已复用实测值行: {json.dumps(rows_by_check_list, ensure_ascii=False)}")
    return rows_by_check_list


def extract_cur_design_records(
    file_bytes: bytes,
    workbook_snapshot: Optional[WorkbookSnapshot] = None,
) -> list[Dict[str, Any]]:
    if not file_bytes:
        return []
    wb = None
    should_close_workbook = False
    try:
        import openpyxl

        debug_import_log(f"[调试][回退] 设计值提取开始: 文件字节数={len(file_bytes)}")
        if workbook_snapshot is not None:
            wb = workbook_snapshot.workbook
        else:
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=False)
            should_close_workbook = True
        records: list[Dict[str, Any]] = []
        for sheet_idx, sheet in enumerate(wb.worksheets):
            header_row, measurement_cols, design_col, candidates = find_measurement_header(sheet)
            if DEBUG_IMPORT:
                print(
                    f"[调试][回退] 设计值工作表探测: "
                    f"工作表序号={sheet_idx}, 工作表名称={sheet.title}, 表头行={header_row}, "
                    f"实测值列={measurement_cols}, 设计值列={design_col}, "
                    f"候选数={len(candidates)}"
                )
            if not header_row or not measurement_cols or not design_col:
                continue

            item_cols = find_item_columns(sheet, header_row, measurement_cols[0])
            current_check_list = ""
            for row_idx in range(header_row + 1, sheet.max_row + 1):
                current_text = row_text(sheet, row_idx)
                if contains_any_semantic(current_text, ("外观", "自检意见", "监理意见", "签名")):
                    break

                row_check_list = find_check_list_before_measurements(sheet, row_idx, item_cols, measurement_cols[0])
                if row_check_list:
                    current_check_list = row_check_list
                if not current_check_list:
                    continue

                cur_design = find_design_value(sheet, row_idx, design_col)
                if cur_design in (None, ""):
                    continue

                raw_values = [format_cell_value(sheet.cell(row_idx, col_idx).value) for col_idx in measurement_cols]
                values = compact_measurement_values(raw_values)
                context_values = extract_left_context_values(sheet, row_idx, measurement_cols[0])
                context_text = " ".join(context_values)
                record = {
                    "sheetIndex": sheet_idx,
                    "sheetTitle": sheet.title,
                    "row": row_idx,
                    "checkList": current_check_list,
                    "rowCheckList": row_check_list,
                    "curDesign": cur_design,
                    "values": values,
                    "contextValues": context_values,
                    "contextText": context_text,
                }
                if DEBUG_IMPORT:
                    print(
                        f"[调试][回退] 设计值记录: "
                        f"工作表序号={sheet_idx}, 行号={row_idx}, 检查项={current_check_list}, "
                        f"行检查项={row_check_list}, 设计值={cur_design}, "
                        f"上下文={context_text[:180]}, 实测值={values}"
                    )
                records.append(record)

        print(
            f"[日志] 回退设计值记录提取完成: "
            f"工作表数={len(wb.worksheets)}, 记录数={len(records)}"
        )
        if DEBUG_IMPORT:
            print(
                f"[调试][回退] 已提取设计值记录: "
                f"{json.dumps([{'sheetIndex': r['sheetIndex'], 'row': r['row'], 'checkList': r['checkList'], 'curDesign': r['curDesign'], 'values': r['values']} for r in records], ensure_ascii=False)}"
            )
        return records
    except Exception as exc:
        print(f"[告警] 规则设计值提取失败: {exc}")
        return []
    finally:
        if should_close_workbook and wb is not None:
            wb.close()


def cur_design_record_score(row: Dict[str, Any], record: Dict[str, Any]) -> float:
    score = measurement_record_score(row, record)
    row_cl = normalize_check_list_value(row.get("checkList"))
    record_cl = normalize_check_list_value(record.get("checkList"))
    checklist_compatible = bool(
        row_cl
        and record_cl
        and (row_cl == record_cl or row_cl.startswith(f"{record_cl}."))
    )

    row_values = {
        normalize_semantic_text(value)
        for value in compact_measurement_values(as_list(row.get("detailList")))
        if normalize_semantic_text(value)
    }
    record_values = {
        normalize_semantic_text(value)
        for value in compact_measurement_values(record.get("values") or [])
        if normalize_semantic_text(value)
    }
    if checklist_compatible and row_values and record_values:
        overlap = len(row_values & record_values)
        if overlap:
            value_score = min(overlap / max(1, len(record_values)), 1.0) * 2.0
            score = max(score, 1.0 + value_score)
        elif score > 0:
            score -= 0.25

    if score <= 0:
        if check_name_path(row):
            return 0.0
        if row_cl and record_cl:
            if row_cl == record_cl:
                score = 1.0
            elif row_cl.startswith(f"{record_cl}."):
                score = 0.8

    if row_values and record_values and not checklist_compatible:
        overlap = len(row_values & record_values)
        if overlap:
            score += min(overlap / max(1, len(record_values)), 1.0) * 2.0
        else:
            score -= 0.25
    return score


def select_cur_design_record(row: Dict[str, Any], records: list[Dict[str, Any]]) -> tuple[Optional[Dict[str, Any]], float]:
    best_record = None
    best_score = 0.0
    for record in records:
        score = cur_design_record_score(row, record)
        if score > best_score:
            best_record = record
            best_score = score
    if best_score < 1.0:
        return None, best_score
    return best_record, best_score


def enrich_subtable_cur_design(
    result: Dict[str, Any],
    file_bytes: Optional[bytes],
    workbook_snapshot: Optional[WorkbookSnapshot] = None,
) -> Dict[str, Any]:
    sub_rows = result.get("subTableData")
    if (not file_bytes and workbook_snapshot is None) or not isinstance(sub_rows, list):
        debug_import_log(
            f"[调试][回退] 跳过设计值增强: "
            f"文件字节数={len(file_bytes or b'')}, 子表是否列表={isinstance(sub_rows, list)}"
        )
        return result

    records = extract_cur_design_records(file_bytes or b"", workbook_snapshot)
    if not records:
        print("[日志] 回退设计值增强: 记录数=0, 已应用=0, 未命中=0, 已阻止=0")
        return result

    applied_count = 0
    corrected_count = 0
    missed_count = 0
    blocked_count = 0
    applied: list[Dict[str, Any]] = []
    missed: list[Dict[str, Any]] = []
    for row in sub_rows:
        if not isinstance(row, dict):
            continue
        if not should_assign_cur_design(row):
            blocked_count += 1
            if row.get("curDesign") not in (None, ""):
                row["curDesign"] = None
                debug_import_log(
                    f"[调试][回退] 设计值被行规则阻止: "
                    f"检查项={row.get('checkList')}, 规则ID={row.get('ruleId')}, "
                    f"是否需要设计值={row.get('needDesign')}"
                )
            continue
        current_cur_design = row.get("curDesign")
        has_detail_values = bool(compact_measurement_values(as_list(row.get("detailList"))))
        if current_cur_design not in (None, "") and not has_detail_values:
            continue

        record, score = select_cur_design_record(row, records)
        if record and record.get("curDesign") not in (None, ""):
            row["curDesign"] = record["curDesign"]
            applied_count += 1
            if current_cur_design not in (None, "") and current_cur_design != row["curDesign"]:
                corrected_count += 1
            if DEBUG_IMPORT:
                applied.append({
                    "checkList": row.get("checkList"),
                    "absRow": row.get("absRow"),
                    "childrenIndex": row.get("childrenIndex"),
                    "curDesign": row.get("curDesign"),
                    "previousCurDesign": current_cur_design,
                    "sourceSheet": record.get("sheetTitle"),
                    "sourceRow": record.get("row"),
                    "score": round(score, 3),
                })
                print(
                    f"[调试][回退] 已应用设计值: "
                    f"检查项={row.get('checkList')}, 绝对行={row.get('absRow')}, "
                    f"子项序号={row.get('childrenIndex')}, 设计值={row.get('curDesign')}, "
                    f"来源工作表={record.get('sheetTitle')}, 来源行={record.get('row')}, 分数={score:.3f}"
                )
        else:
            missed_count += 1
            if DEBUG_IMPORT:
                missed.append({
                    "checkList": row.get("checkList"),
                    "absRow": row.get("absRow"),
                    "childrenIndex": row.get("childrenIndex"),
                    "bestScore": round(score, 3),
                })

    print(
        f"[日志] 回退设计值增强完成: "
        f"记录数={len(records)}, 已应用={applied_count}, 已纠正={corrected_count}, "
        f"未命中={missed_count}, 已阻止={blocked_count}"
    )
    if DEBUG_IMPORT:
        print(
            f"[调试][回退] 设计值增强明细: "
            f"已应用={json.dumps(applied, ensure_ascii=False)}, "
            f"未命中={json.dumps(missed[:8], ensure_ascii=False)}"
        )
    return result


def set_row_measurements(row: Dict[str, Any], payload: Any) -> None:
    if isinstance(payload, dict):
        raw_values = payload.get("values") or []
        cur_design = payload.get("curDesign")
    else:
        raw_values = payload
        cur_design = None

    values, detail_labels, detail_ids = normalize_row_measurement_values(row, compact_measurement_values(raw_values))
    row["detailList"] = values
    row["detailLabelList"] = detail_labels
    if detail_ids is not None:
        row["detailIdList"] = detail_ids
    elif isinstance(row.get("detailIdList"), list) and all(item in (None, "") for item in row["detailIdList"]):
        row.pop("detailIdList", None)
    row["detailListResult"] = []
    row["curCheckMM"] = first_non_empty(row.get("curCheckMM"), row.get("checkMM"))
    if not should_assign_cur_design(row):
        row["curDesign"] = None
    elif cur_design not in (None, ""):
        row["curDesign"] = cur_design
    row.pop("checkListDetailList", None)
    if value_type_of(row) <= 0:
        apply_measurement_stats(row, values)
    if DEBUG_IMPORT:
        print(
            f"[调试][回退] 设置行实测值: "
            f"检查项={row.get('checkList')}, 绝对行={row.get('absRow')}, "
            f"子项序号={row.get('childrenIndex')}, 值类型={row.get('valueType')}, "
            f"设计值={row.get('curDesign')}, 实测值={row.get('detailList')}, "
            f"实测值标签={row.get('detailLabelList')}, 实测值ID={row.get('detailIdList')}"
        )


def enrich_subtable_measurements(
    result: Dict[str, Any],
    file_bytes: Optional[bytes],
    workbook_snapshot: Optional[WorkbookSnapshot] = None,
) -> Dict[str, Any]:
    if not file_bytes and workbook_snapshot is None:
        debug_import_log("[调试][回退] 跳过子表实测值增强: 没有文件内容")
        return result
    measurement_records = extract_measurement_records(file_bytes or b"", workbook_snapshot)
    grouped_records = group_measurement_records(measurement_records)
    measurement_rows = measurement_rows_from_records(measurement_records)
    if not measurement_rows and not grouped_records:
        print("[日志] 回退子表实测值增强: 语义分组=0, 检查项分组=0, 命中=0, 未命中=0, 生成=0")
        return result

    sub_rows = result.get("subTableData")
    if not isinstance(sub_rows, list):
        debug_import_log("[调试][回退] 跳过子表实测值增强: subTableData 不是列表")
        return result

    print(
        f"[日志] 回退子表实测值增强开始: "
        f"子表行数={len(sub_rows)}, 语义分组数={len(grouped_records)}, "
        f"检查项分组数={len(measurement_rows)}"
    )
    enriched: list[Dict[str, Any]] = []
    parent_by_check_list: Dict[str, Dict[str, Any]] = {}
    parent_rows: list[Dict[str, Any]] = []
    parent_measure_key_by_abs: Dict[int, str] = {}
    parent_measure_key_by_check_list: Dict[str, str] = {}
    parent_by_measure_key: Dict[str, Dict[str, Any]] = {}
    rows_by_measure_key: Dict[str, list[Any]] = {
        f"semantic:{key}": measurement_group_payloads(records)
        for key, records in grouped_records.items()
    }
    rows_by_measure_key.update({
        f"checklist:{key}": rows
        for key, rows in measurement_rows.items()
    })
    existing_child_counts: Dict[str, int] = {}
    assigned_semantic_keys: set[str] = set()
    assigned_checklist_keys: set[str] = set()
    parent_has_specific_children: set[str] = set()
    hit_count = 0
    miss_count = 0
    cleared_count = 0
    deferred_count = 0
    generated_count = 0
    orphan_key_count = 0
    for template_row in sub_rows:
        if not isinstance(template_row, dict):
            continue
        check_list = normalize_check_list_value(template_row.get("checkList"))
        parent_check_list = row_parent_check_list(template_row)
        if check_list and parent_check_list and check_list != parent_check_list and has_specific_measurement_definition(template_row):
            parent_has_specific_children.add(parent_check_list)

    for row in sub_rows:
        row = deepcopy(row)
        check_list = normalize_check_list_value(row.get("checkList"))
        children_index = to_int(row.get("childrenIndex")) or 0

        parent_check_list = check_list
        parent_abs = to_int(row.get("absRow"))
        measurement_key: Optional[str] = None
        semantic_score = 0.0
        if is_inserted_sub_row(row):
            for parent in reversed(parent_rows):
                if same_parent_hint(row, parent):
                    parent_check_list = normalize_check_list_value(parent.get("checkList"))
                    parent_abs = to_int(parent.get("absRow"))
                    break
            should_defer_to_child = (
                parent_check_list in parent_has_specific_children
                and not has_specific_measurement_definition(row)
            )
            if should_defer_to_child:
                clear_measurement_fields(row)
                deferred_count += 1
                if DEBUG_IMPORT:
                    print(
                        f"[调试][回退] 延后父级子项实测值赋值: "
                        f"检查项={check_list}, 父级检查项={parent_check_list}, 子项序号={children_index}"
                    )
            else:
                if parent_abs is not None:
                    measurement_key = parent_measure_key_by_abs.get(abs(parent_abs))
                if not measurement_key:
                    measurement_key = parent_measure_key_by_check_list.get(parent_check_list)
        else:
            parent_check_list = row_parent_check_list(row)
            should_defer_to_child = (
                check_list == parent_check_list
                and parent_check_list in parent_has_specific_children
                and not has_specific_measurement_definition(row)
            )
            if should_defer_to_child:
                clear_measurement_fields(row)
                deferred_count += 1
                if DEBUG_IMPORT:
                    print(
                        f"[调试][回退] 延后父级实测值赋值: "
                        f"检查项={check_list}, 父级检查项={parent_check_list}"
                    )
            else:
                if has_specific_measurement_definition(row):
                    semantic_keys, semantic_score = select_semantic_measurement_groups(row, grouped_records, assigned_semantic_keys)
                    if semantic_keys:
                        if len(semantic_keys) == 1:
                            measurement_key = f"semantic:{semantic_keys[0]}"
                        else:
                            measurement_key = f"semantic-combined:{len(rows_by_measure_key)}"
                            rows_by_measure_key[measurement_key] = [
                                payload
                                for semantic_key in semantic_keys
                                for payload in measurement_group_payloads(grouped_records.get(semantic_key, []))
                            ]
                        for semantic_key in semantic_keys:
                            assigned_semantic_keys.add(semantic_key)
                            for record in grouped_records.get(semantic_key, []):
                                record_check_list = normalize_check_list_value(record.get("checkList"))
                                if record_check_list:
                                    assigned_checklist_keys.add(record_check_list)
                    else:
                        candidate_key = select_exact_measurement_key(row, measurement_rows, assigned_checklist_keys)
                        if candidate_key:
                            measurement_key = f"checklist:{candidate_key}"
                            assigned_checklist_keys.add(candidate_key)
                else:
                    candidate_key = select_measurement_key(row, measurement_rows, assigned_checklist_keys)
                    if candidate_key:
                        measurement_key = f"checklist:{candidate_key}"
                        assigned_checklist_keys.add(candidate_key)
                    else:
                        semantic_key, semantic_score = select_semantic_measurement_group(row, grouped_records, assigned_semantic_keys)
                        if semantic_key and semantic_score >= 0.65:
                            measurement_key = f"semantic:{semantic_key}"
                            assigned_semantic_keys.add(semantic_key)
                            for record in grouped_records.get(semantic_key, []):
                                record_check_list = normalize_check_list_value(record.get("checkList"))
                                if record_check_list:
                                    assigned_checklist_keys.add(record_check_list)
            if measurement_key:
                parent_by_measure_key[measurement_key] = row
                if parent_abs is not None:
                    parent_measure_key_by_abs[abs(parent_abs)] = measurement_key
                parent_measure_key_by_check_list[check_list] = measurement_key

        candidate_keys = measurement_candidate_keys(row)
        rows_for_item = rows_by_measure_key.get(measurement_key or "")
        if rows_for_item and children_index < len(rows_for_item):
            hit_count += 1
            if DEBUG_IMPORT:
                print(
                    f"[调试][回退] 实测值命中: 检查项={check_list}, "
                    f"自有检查项={normalize_check_list_value(row.get('ownCheckList'))}, "
                    f"父级检查项={parent_check_list}, 选中键={measurement_key}, "
                    f"语义分数={semantic_score:.3f}, "
                    f"候选键={candidate_keys}, 子项序号={children_index}, "
                    f"值={rows_for_item[children_index]}"
                )
            set_row_measurements(row, rows_for_item[children_index])
        else:
            if measurement_key and rows_for_item and children_index >= len(rows_for_item):
                clear_measurement_fields(row)
            elif not measurement_key and compact_measurement_values(as_list(row.get("detailList"))):
                clear_measurement_fields(row)
                cleared_count += 1
                if DEBUG_IMPORT:
                    print(
                        f"[调试][回退] 清空未匹配实测值载荷: "
                        f"检查项={check_list}, 自有检查项={normalize_check_list_value(row.get('ownCheckList'))}, "
                        f"父级检查项={parent_check_list}, 候选键={candidate_keys}, "
                        f"子项序号={children_index}"
                    )
            miss_count += 1
            if DEBUG_IMPORT:
                print(
                    f"[调试][回退] 实测值未命中: 检查项={check_list}, "
                    f"自有检查项={normalize_check_list_value(row.get('ownCheckList'))}, "
                    f"父级检查项={parent_check_list}, 选中键={measurement_key}, "
                    f"语义分数={semantic_score:.3f}, "
                    f"候选键={candidate_keys}, 子项序号={children_index}, "
                    f"可用行数={len(rows_for_item or [])}"
                )

        if children_index == 0:
            parent_by_check_list[check_list] = row
            parent_rows.append(row)
            if measurement_key:
                parent_by_measure_key[measurement_key] = row
                existing_child_counts[measurement_key] = 0
        else:
            child_count_key = measurement_key or parent_check_list
            existing_child_counts[child_count_key] = max(existing_child_counts.get(child_count_key, 0), children_index)
        enriched.append(row)

    generated_children_by_measure_key: Dict[str, list[Dict[str, Any]]] = {}
    for measurement_key, rows_for_item in rows_by_measure_key.items():
        parent = parent_by_measure_key.get(measurement_key)
        if not parent:
            orphan_key_count += 1
            if DEBUG_IMPORT:
                print(f"[调试][回退] 实测值分组没有模板父行: 键={measurement_key}, 行={rows_for_item}")
            continue
        current_children = existing_child_counts.get(measurement_key, 0)
        parent_abs = to_int(parent.get("absRow")) or 1
        for child_index in range(current_children + 1, len(rows_for_item)):
            child = deepcopy(parent)
            child["key"] = str(uuid4())
            child["absRow"] = -abs(parent_abs)
            child["childrenIndex"] = child_index
            set_row_measurements(child, rows_for_item[child_index])
            generated_count += 1
            if DEBUG_IMPORT:
                print(
                    f"[调试][回退] 追加实测值子行: 选中键={measurement_key}, "
                    f"检查项={normalize_check_list_value(child.get('checkList'))}, "
                    f"子项序号={child_index}, 绝对行={child['absRow']}, 值={rows_for_item[child_index]}"
                )
            generated_children_by_measure_key.setdefault(measurement_key, []).append(child)

    ordered_enriched: list[Dict[str, Any]] = []
    for row in enriched:
        ordered_enriched.append(row)
        check_list = normalize_check_list_value(row.get("checkList"))
        children_index = to_int(row.get("childrenIndex")) or 0
        abs_row = to_int(row.get("absRow"))
        measurement_key = parent_measure_key_by_abs.get(abs(abs_row)) if abs_row is not None else parent_measure_key_by_check_list.get(check_list)
        if children_index == 0 and measurement_key in generated_children_by_measure_key:
            ordered_enriched.extend(generated_children_by_measure_key.pop(measurement_key))
    for children in generated_children_by_measure_key.values():
        ordered_enriched.extend(children)

    result["subTableData"] = cleanup_schema_less_sub_rows(
        normalize_check_detail_payloads(normalize_schema_less_sub_rows(ordered_enriched))
    )
    print(
        f"[日志] 回退子表实测值增强完成: "
        f"子表行数={len(result['subTableData'])}, 命中={hit_count}, 未命中={miss_count}, "
        f"生成={generated_count}, 清空={cleared_count}, 延后={deferred_count}, "
        f"语义分组数={len(grouped_records)}, 检查项分组数={len(measurement_rows)}"
    )
    if DEBUG_IMPORT and orphan_key_count:
        print(f"[调试][回退] 实测值孤立分组数={orphan_key_count}")
    return result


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



def semantic_similarity(left: str, right: str) -> float:
    left_set = {char for char in normalize_semantic_text(left) if char}
    right_set = {char for char in normalize_semantic_text(right) if char}
    if not left_set or not right_set:
        return 0.0
    intersection = len(left_set & right_set)
    jaccard = intersection / len(left_set | right_set)
    containment = intersection / len(left_set)
    return max(jaccard, containment)



def merge_schema_less_result(
    main_template: Dict[str, Any],
    sub_template: list[Dict[str, Any]],
    llm_data: Dict[str, Any],
) -> Dict[str, Any]:
    llm_main = llm_data.get("mainTableData", {})
    llm_sub = llm_data.get("subTableData", [])

    main_result = deepcopy(main_template)
    if isinstance(llm_main, dict):
        for key in main_result:
            if key in llm_main:
                main_result[key] = llm_main[key]

    sub_result = [deepcopy(row) for row in sub_template]
    measurement_keys = {"detailList", "detailLabelList", "detailIdList", "curDesign"}
    if isinstance(llm_sub, list):
        for idx, llm_row in enumerate(llm_sub):
            if not isinstance(llm_row, dict):
                continue
            if idx < len(sub_result):
                for key, value in llm_row.items():
                    if key in measurement_keys:
                        sub_result[idx][key] = value
            else:
                parent_idx = to_int(llm_row.get("parentIndex"))
                if parent_idx is None or parent_idx < 0 or parent_idx >= len(sub_result):
                    parent_idx = max(len(sub_result) - 1, 0)
                base = deepcopy(sub_result[parent_idx]) if sub_result else {}
                parent_abs = to_int(base.get("absRow"))
                for key, value in llm_row.items():
                    if key in measurement_keys:
                        base[key] = value
                base["key"] = str(uuid4())
                base["absRow"] = -(abs(parent_abs) if parent_abs else parent_idx + 1)
                base["childrenIndex"] = 1
                sub_result.append(base)

    sub_result = normalize_schema_less_sub_rows(sub_result)
    sub_result = cleanup_schema_less_sub_rows(normalize_check_detail_payloads(sub_result))
    return {"mainTableData": main_result, "subTableData": sub_result}


async def import_without_schema(
    main_table_data: Optional[str],
    sub_table_data: Optional[str],
    request_id: str,
    main_field_hints: Optional[list[Dict[str, Any]]] = None,
    file_bytes: Optional[bytes] = None,
    workbook_snapshot: Optional[WorkbookSnapshot] = None,
) -> Dict[str, Any]:
    print(
        f"[日志][回退] 开始无 schema 导入: "
        f"主表参数字符数={len(main_table_data or '')}, 子表参数字符数={len(sub_table_data or '')}, "
        f"主表提示数={len(main_field_hints or [])}, 文件字节数={len(file_bytes or b'')}"
    )
    main_template, sub_template = parse_frontend_templates(main_table_data, sub_table_data)
    print(
        f"[日志][回退] 前端模板解析完成: "
        f"主表键数={len(main_template)}, 子表行数={len(sub_template)}"
    )
    if DEBUG_IMPORT:
        print(
            f"[调试][回退] 子表键示例="
            f"{list(sub_template[0].keys())[:12] if sub_template else []}"
        )
    template_payload = {
        "mainTableData": main_template,
        "subTableData": normalize_schema_less_sub_rows(sub_template),
        "mainFieldDefinitions": main_field_hints or [],
    }
    write_debug_file(request_id, "fallback_template.json", template_payload)

    param_mapping = build_param_mapping_from_templates(main_template, sub_template, main_field_hints)
    rule_seed = merge_schema_rule_seeds(
        build_schema_label_value_main_seed(param_mapping, workbook_snapshot, main_field_hints),
        build_schema_repeating_main_seed(param_mapping, workbook_snapshot, main_field_hints),
        mapping=param_mapping,
        main_field_hints=main_field_hints,
    )
    write_debug_file(request_id, "fallback_rule_seed.json", rule_seed)
    result = merge_schema_less_result(main_template, sub_template, rule_seed.get("data", {}))
    print(
        f"[日志][回退] 参数规则优先处理: "
        f"已锁定主表字段={len(rule_seed.get('lockedMainFields', []))}, "
        f"已锁定子表字段={len(rule_seed.get('lockedSubFields', []))}"
    )
    main_date_snapshot = {}
    if isinstance(result.get("mainTableData"), dict):
        main_date_snapshot = {key: result["mainTableData"].get(key) for key in ["data1", "data2", "date3", "date4"]}
    print(
        f"[日志][回退] 模板合并完成: "
        f"规则主表字段数={len(rule_seed.get('lockedMainFields', []))}, "
        f"主表日期快照={json.dumps(main_date_snapshot, ensure_ascii=False)}"
    )

    owned_workbook_snapshot = None
    try:
        active_workbook_snapshot = workbook_snapshot
        if file_bytes and active_workbook_snapshot is None:
            owned_workbook_snapshot = WorkbookSnapshot(file_bytes)
            active_workbook_snapshot = owned_workbook_snapshot
        result = enrich_main_table_values(result, file_bytes, main_field_hints, DEBUG_IMPORT, active_workbook_snapshot)
        result = enrich_subtable_measurements(result, file_bytes, active_workbook_snapshot)
        if isinstance(result.get("subTableData"), list):
            result["subTableData"] = restore_subtable_definition_fields(
                result["subTableData"],
                sub_template,
                subtable_template_key,
                normalize_check_list_value,
                is_check_name_field,
                first_non_empty,
                should_assign_cur_design,
                value_type_of,
            )
        result = enrich_subtable_cur_design(result, file_bytes, active_workbook_snapshot)

        # 参数路径：优先使用统一裁决种子中的低置信列表；锁定字段以 enrich 后结果为准。
        locked_rule_seed = build_locked_main_seed_from_result(result)
        locked_rule_seed["llmMainCandidates"] = rule_seed.get("llmMainCandidates") or []
        locked_rule_seed["decisionLog"] = rule_seed.get("decisionLog") or []
        # 已锁定字段与裁决低置信去重：锁定优先。
        locked_names = set(locked_rule_seed.get("lockedMainFields") or [])
        locked_rule_seed["llmMainCandidates"] = [
            item for item in (locked_rule_seed.get("llmMainCandidates") or [])
            if isinstance(item, dict) and str(item.get("field") or "") not in locked_names
        ]
        llm_mapping = filter_mapping_for_llm(param_mapping, locked_rule_seed, main_field_hints, active_workbook_snapshot)
        llm_candidate_evidence = llm_mapping.get("candidateEvidence", [])
        llm_candidate_summary = llm_mapping.get("candidateSummary", {})
        llm_field_desc = build_field_description(llm_mapping)
        write_debug_file(request_id, "fallback_llm_candidate_evidence.json", llm_candidate_evidence)
        print(
            f"[日志][回退] LLM 候选过滤完成: "
            f"已锁定主表字段={len(locked_rule_seed.get('lockedMainFields', []))}, "
            f"待LLM处理主表字段={len(llm_mapping.get('main_fields', []))}, "
            f"待LLM处理子表字段={len(llm_mapping.get('sub_fields', []))}, "
            f"低置信候选字段={len(llm_candidate_evidence)}"
        )
        print(
            f"[日志][回退] LLM 候选过滤摘要: "
            f"跳过原因={json.dumps(llm_candidate_summary.get('skipReasons', {}), ensure_ascii=False)}"
        )

        llm_status = "skipped_no_candidates"
        llm_applied: Dict[str, Any] = {}
        if has_schema_fields(llm_mapping):
            candidate_payload = {
                "说明": "前端 param 已提供完整结构，规则已完成高置信填充；只允许根据以下低置信候选证据判断字段值。",
                "输出要求": {
                    "mainTableData": "只返回候选字段，值必须等于候选 value 原文；无法确认返回 null。",
                    "subTableData": "当前不处理子表，返回空数组。",
                },
                "字段定义": llm_field_desc,
                "低置信候选证据": llm_candidate_evidence,
            }
            system_prompt = """你是表单导入的低置信候选裁判，不是全表扫描器。

规则：
1. 只处理用户提供的“低置信候选证据”中的字段。
2. 每个字段只能从 candidates[].value 中选择一个原文值，不能改写、推断或自造值。
3. 必须参考 candidates 中的坐标、邻近关系、单位上下文、valueKind/expectedKind 判断是否匹配。
4. 如果候选值语义类型与字段期望类型明显不一致，必须返回 null。
5. 单位只能作为上下文，不能单独作为字段值。
6. select、checkbox、无候选证据字段、已规则锁定字段都不允许填写。
7. 不要根据 Excel 其他位置推断字段值。
8. 返回 JSON only，结构必须是 {"mainTableData": {...}, "subTableData": []}。
"""
            user_prompt = json.dumps(candidate_payload, ensure_ascii=False, indent=2)
            messages = [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ]
            write_debug_file(request_id, "fallback_messages.json", messages)
            print(
                f"[部署][回退] LLM 请求已准备: "
                f"request_id={request_id}, 低置信候选字段数={len(llm_candidate_evidence)}, "
                f"LLM主表字段数={len(llm_mapping.get('main_fields', []))}, "
                f"LLM子表字段数={len(llm_mapping.get('sub_fields', []))}, "
                f"系统提示字符数={len(system_prompt)}, 用户提示字符数={len(user_prompt)}"
            )
            print("[日志][回退] 正在调用 LLM 候选裁判")
            try:
                response = await call_llm_with_retry(llm, messages)
                raw_content = response.content
                write_debug_file(request_id, "fallback_llm_response.txt", raw_content)
                llm_parsed, json_error = try_fix_json(raw_content)
                if llm_parsed is None or not isinstance(llm_parsed, dict):
                    llm_status = "invalid_json"
                    print(
                        f"[告警][回退] LLM 返回不是有效 JSON，仅使用规则结果: "
                        f"request_id={request_id}, 错误={json_error}"
                    )
                else:
                    merged = merge_schema_rule_and_llm_result(
                        {"mainTableData": deepcopy(result.get("mainTableData", {})), "subTableData": []},
                        llm_parsed,
                        locked_rule_seed,
                        llm_candidate_evidence,
                    )
                    merged_main = merged.get("mainTableData", {}) if isinstance(merged, dict) else {}
                    result_main = result.get("mainTableData", {}) if isinstance(result.get("mainTableData"), dict) else {}
                    for key, value in merged_main.items():
                        if key not in result_main or result_main.get(key) not in (None, "") or value in (None, ""):
                            continue
                        result_main[key] = value
                        llm_applied[key] = value
                    result["mainTableData"] = result_main
                    llm_status = "ok"
            except Exception as exc:
                llm_status = "failed"
                print(
                    f"[告警][回退] LLM 调用失败，仅使用规则结果: "
                    f"request_id={request_id}, 错误={exc}"
                )
                write_debug_file(request_id, "fallback_llm_error.txt", str(exc))
        else:
            print(f"[日志][回退] 参数字段没有低置信候选: request_id={request_id}, 跳过 LLM")

        print(
            f"[日志][回退] LLM 候选处理完成: "
            f"状态={llm_status}, 应用字段数={len(llm_applied)}, 应用字段={list(llm_applied.keys())}"
        )
    finally:
        if owned_workbook_snapshot is not None:
            owned_workbook_snapshot.close()
    if DEBUG_IMPORT and isinstance(result.get("subTableData"), list):
        sample = [
            {
                "checkList": row.get("checkList"),
                "absRow": row.get("absRow"),
                "childrenIndex": row.get("childrenIndex"),
                "curDesign": row.get("curDesign"),
                "detailList": row.get("detailList"),
                "detailLabelList": row.get("detailLabelList"),
                "detailIdList": row.get("detailIdList"),
                "hasCheckListDetailList": "checkListDetailList" in row,
            }
            for row in result["subTableData"][:3]
            if isinstance(row, dict)
        ]
        print(f"[调试][回退] 最终子表示例: {json.dumps(sample, ensure_ascii=False)}")
    # Structure-first for param path: always reassemble by frontend templates.
    result = ensure_param_structure(result, main_template, sub_template)
    write_debug_file(request_id, "fallback_result.json", result)
    print(
        f"[日志][回退] 参数结构重组完成: 主表键数={len(result.get('mainTableData', {}))}, "
        f"子表行数={len(result.get('subTableData', []))}"
    )
    return result


def normalize_check_detail_payload(row: Dict[str, Any]) -> Dict[str, Any]:
    row = deepcopy(row)
    detail_list = compact_measurement_values(as_list(row.get("detailList")))
    if detail_list:
        normalized_values, detail_labels, detail_ids = normalize_row_measurement_values(row, detail_list)
        row["detailList"] = normalized_values
        row["detailLabelList"] = detail_labels
        if detail_ids is not None:
            row["detailIdList"] = detail_ids
        elif isinstance(row.get("detailIdList"), list) and all(item in (None, "") for item in row["detailIdList"]):
            row.pop("detailIdList", None)
        row["detailListResult"] = []
        if DEBUG_IMPORT:
            print(
                f"[调试][回退] 顶层实测值载荷已规范化: "
                f"检查项={row.get('checkList')}, 绝对行={row.get('absRow')}, "
                f"子项序号={row.get('childrenIndex')}, 实测值={detail_list}, "
                f"值类型={row.get('valueType')}, 实测值标签={row.get('detailLabelList')}, "
                f"实测值ID={row.get('detailIdList')}"
            )
    else:
        row["detailList"] = []
        row["detailLabelList"] = []
        if value_type_of(row) <= 0 and isinstance(row.get("detailIdList"), list) and all(item in (None, "") for item in row["detailIdList"]):
            row.pop("detailIdList", None)
        row["detailListResult"] = []
        if DEBUG_IMPORT:
            print(
                f"[调试][回退] 顶层实测值载荷为空: "
                f"检查项={row.get('checkList')}, 绝对行={row.get('absRow')}, "
                f"子项序号={row.get('childrenIndex')}, 实测值=[]"
            )
    row.pop("checkListDetailList", None)
    return row


def normalize_check_detail_payloads(rows: list[Dict[str, Any]]) -> list[Dict[str, Any]]:
    return [normalize_check_detail_payload(row) for row in rows]


def cleanup_schema_less_sub_rows(rows: list[Dict[str, Any]]) -> list[Dict[str, Any]]:
    cleaned: list[Dict[str, Any]] = []
    for row in rows:
        row = deepcopy(row)
        row["detailList"] = compact_measurement_values(as_list(row.get("detailList")))
        if value_type_of(row) <= 0:
            row["detailLabelList"] = []
            if isinstance(row.get("detailIdList"), list) and all(item in (None, "") for item in row["detailIdList"]):
                row.pop("detailIdList", None)
        else:
            row["detailList"], row["detailLabelList"], detail_ids = normalize_row_measurement_values(row, row["detailList"])
            row["detailIdList"] = detail_ids or []
        row["detailListResult"] = []
        row.pop("checkListDetailList", None)
        if DEBUG_IMPORT:
            print(
                f"[调试][回退] 清理子表行: 检查项={row.get('checkList')}, "
                f"绝对行={row.get('absRow')}, 子项序号={row.get('childrenIndex')}, "
                f"实测值={row.get('detailList')}, "
                f"顶层实测值标签={row.get('detailLabelList')}, "
                f"是否保留实测值ID={'detailIdList' in row}"
            )
        cleaned.append(row)
    return cleaned


def has_frontend_template_params(main_table_data: Optional[str], sub_table_data: Optional[str]) -> bool:
    return bool(main_table_data or sub_table_data)


def has_schema_fields(mapping: Dict[str, Any]) -> bool:
    return bool(mapping.get("main_fields") or mapping.get("sub_fields"))


def param_field_type_from_hint(hint: Dict[str, Any], value: Any) -> str:
    display_type = str(hint.get("displayType") or "").upper()
    if display_type.startswith("DATE"):
        return "date"
    if isinstance(value, bool):
        return "checkbox"
    if isinstance(value, (int, float)):
        return "number"
    return "text"


def build_param_mapping_from_templates(
    main_template: Dict[str, Any],
    sub_template: list[Dict[str, Any]],
    main_field_hints: Optional[list[Dict[str, Any]]],
) -> Dict[str, Any]:
    hints_by_field = {
        str(hint.get("field")): hint
        for hint in (main_field_hints or [])
        if isinstance(hint, dict) and hint.get("field")
    }
    main_fields = []
    for key, value in main_template.items():
        hint = hints_by_field.get(str(key), {})
        main_fields.append({
            "name": str(key),
            "label": str(hint.get("label") or key),
            "type": param_field_type_from_hint(hint, value),
            "precision": None,
        })

    sub_keys: list[str] = []
    for row in sub_template:
        if not isinstance(row, dict):
            continue
        for key in row.keys():
            if key not in sub_keys:
                sub_keys.append(key)

    sub_fields = [{"name": str(key), "label": str(key), "type": "text", "precision": None} for key in sub_keys]
    return {
        "main_fields": main_fields,
        "sub_fields": sub_fields,
        "seq_field": "Seqnum",
        "index_field": "index",
    }


def build_locked_main_seed_from_result(result: Dict[str, Any]) -> Dict[str, Any]:
    main_data = result.get("mainTableData") if isinstance(result, dict) else {}
    if not isinstance(main_data, dict):
        main_data = {}
    locked_data = {
        key: value
        for key, value in main_data.items()
        if value not in (None, "")
    }
    locked_fields = sorted(locked_data.keys())
    return {
        "data": {"mainTableData": locked_data, "subTableData": []},
        "lockedMainFields": locked_fields,
        "lockedSubFields": [],
        "lockedPaths": [f"mainTableData.{key}" for key in locked_fields],
        "details": [
            {
                "key": key,
                "table": "main",
                "value": locked_data[key],
                "confidence": 0.9,
                "bindingType": "param_rule_or_existing",
            }
            for key in locked_fields
        ],
        "summary": {"lockedMain": len(locked_fields), "lockedSub": 0, "lockedTotal": len(locked_fields)},
    }


def run_target_layout_shadow(
    request_id: str,
    target_plan: TargetPlan,
    workbook_snapshot: Optional[WorkbookSnapshot],
    reason: str,
) -> Optional[Dict[str, Any]]:
    if workbook_snapshot is None:
        return None
    try:
        layout_index = analyze_workbook_layout(workbook_snapshot)
        shadow_result = build_layout_binding_shadow(target_plan, layout_index)
        value_shadow = extract_layout_values_shadow(target_plan, layout_index, shadow_result)
        summary = shadow_result.get("summary", {}) if isinstance(shadow_result, dict) else {}
        value_summary = value_shadow.get("summary", {}) if isinstance(value_shadow, dict) else {}
        print(
            f"[日志] 目标驱动布局影子分析: request_id={request_id}, 原因={reason}, "
            f"目标字段数={summary.get('targetFields', 0)}, "
            f"绑定数={summary.get('bindings', 0)}, "
            f"高置信绑定数={summary.get('highConfidence', 0)}, "
            f"未解析数={summary.get('unresolved', 0)}, "
            f"可本地取值数={value_summary.get('extractableBindings', 0)}, "
            f"空值槽位数={value_summary.get('nullSlots', 0)}"
        )
        write_debug_file(request_id, "target_plan_shadow.json", target_plan.to_dict())
        write_debug_file(request_id, "excel_layout_shadow.json", layout_index.to_dict())
        write_debug_file(request_id, "layout_binding_shadow.json", shadow_result)
        write_debug_file(request_id, "layout_value_shadow.json", value_shadow)
        return value_shadow
    except Exception as exc:
        print(f"[告警] 目标驱动布局影子分析失败: request_id={request_id}, 原因={reason}, 错误={exc}")
        write_debug_file(request_id, "layout_shadow_error.txt", str(exc))
        return None


def schema_main_hint_from_field(field: Dict[str, Any]) -> Dict[str, Any]:
    field_type = str(field.get("type") or "").lower()
    if field_type == "date":
        display_type = "DATE"
    elif field_type == "datetime":
        display_type = "DATETIME"
    else:
        display_type = field_type
    return {
        "field": field.get("name"),
        "label": field.get("label"),
        "displayType": display_type,
    }


def schema_label_norm(value: Any) -> str:
    return re.sub(r"[^\w\u4e00-\u9fff]+", "", str(value or "").lower().strip())


def normalized_schema_labels(mapping: Dict[str, Any]) -> set[str]:
    labels: set[str] = set()
    for field in (mapping.get("main_fields") or []) + (mapping.get("sub_fields") or []):
        label = schema_label_norm(field.get("label"))
        if label:
            labels.add(label)
    return labels


def schema_main_value_looks_like_label(value: Any, label_norms: set[str]) -> bool:
    if value in (None, ""):
        return False
    raw_text = str(value).strip()
    # 行政表号一律视为错误主表值，进入纠偏/清空。
    if re.fullmatch(r"[\u4e00-\u9fff]{0,3}表\d+[a-z]?", schema_label_norm(raw_text) or ""):
        return True
    normalized = schema_label_norm(raw_text)
    if not normalized:
        return False
    if normalized in label_norms:
        return True
    for label in label_norms:
        if len(label) >= 3 and (normalized in label or label in normalized):
            return True
    if len(normalized) > 14:
        return False
    header_keywords = (
        "桩号", "部位", "标号", "养护", "气温", "表面", "情况",
        "时间", "日期", "频率", "次数", "方法", "状态", "备注",
        "名称", "编号", "强度", "设计", "施工", "监理", "天气",
    )
    return any(keyword in normalized for keyword in header_keywords)


def repair_schema_main_table_label_values(
    data: Dict[str, Any],
    mapping: Dict[str, Any],
    file_bytes: bytes,
    request_id: str,
    workbook_snapshot: Optional[WorkbookSnapshot] = None,
) -> Dict[str, Any]:
    main_data = data.get("mainTableData")
    if not isinstance(main_data, dict) or not file_bytes:
        return data

    label_norms = normalized_schema_labels(mapping)
    repair_hints: list[Dict[str, Any]] = []
    for field in mapping.get("main_fields") or []:
        field_name = field.get("name")
        if not field_name or field_name not in main_data:
            continue
        if schema_main_value_looks_like_label(main_data.get(field_name), label_norms):
            repair_hints.append(schema_main_hint_from_field(field))

    if not repair_hints:
        return data

    owned_workbook_snapshot = None
    try:
        active_workbook_snapshot = workbook_snapshot
        if active_workbook_snapshot is None:
            owned_workbook_snapshot = WorkbookSnapshot(file_bytes)
            active_workbook_snapshot = owned_workbook_snapshot
        candidates = extract_main_values_from_workbook(file_bytes, repair_hints, DEBUG_IMPORT, active_workbook_snapshot)
    finally:
        if owned_workbook_snapshot is not None:
            owned_workbook_snapshot.close()

    repaired: Dict[str, Any] = {}
    cleared: Dict[str, Any] = {}
    for hint in repair_hints:
        field_name = hint.get("field")
        if not field_name:
            continue
        original_value = main_data.get(field_name)
        candidate = candidates.get(field_name)
        if (
            candidate not in (None, "")
            and not schema_main_value_looks_like_label(candidate, label_norms)
            and not re.fullmatch(r"[\u4e00-\u9fff]{0,3}表\d+[a-z]?", schema_label_norm(candidate) or "")
        ):
            main_data[field_name] = candidate
            repaired[field_name] = {"old": original_value, "new": candidate}
        else:
            main_data[field_name] = None
            cleared[field_name] = {"old": original_value, "candidate": candidate}

    if repaired or cleared:
        print(
            f"[日志] schema 主表标签值纠偏: request_id={request_id}, "
            f"修正={len(repaired)}, 清空={len(cleared)}"
        )
        write_debug_file(request_id, "schema_main_label_repair.json", {
            "repaired": repaired,
            "cleared": cleared,
            "candidateFields": [hint.get("field") for hint in repair_hints],
        })
    return data


async def parse_excel_text_for_import(contents: bytes, filename: str, request_id: str, reason: str) -> str:
    print(f"[日志] 正在展开 Excel 文本: request_id={request_id}, 原因={reason}")
    try:
        excel_text = await run_in_threadpool(parse_excel_to_text, contents, filename)
    except ValueError as exc:
        print(f"[错误] Excel 解析失败: request_id={request_id}, 原因={reason}, 错误={exc}")
        raise HTTPException(status_code=400, detail=str(exc)) from exc

    print(
        f"[部署] Excel 文本展开完成: request_id={request_id}, 原因={reason}, "
        f"Excel文本字符数={len(excel_text)}, 限制字符数={MAX_EXCEL_TEXT_CHARS}"
    )
    if len(excel_text) > MAX_EXCEL_TEXT_CHARS:
        print(
            f"[错误] Excel 文本超过限制: request_id={request_id}, 原因={reason}, "
            f"字符数={len(excel_text)}, 限制字符数={MAX_EXCEL_TEXT_CHARS}"
        )
        raise HTTPException(status_code=413, detail="Excel 文本过大，请缩小文件内容后重试")
    write_debug_file(request_id, "excel.txt", excel_text)
    return excel_text


async def create_workbook_snapshot_for_import(
    contents: bytes,
    filename: str,
    request_id: str,
    reason: str,
) -> Optional[WorkbookSnapshot]:
    print(f"[日志] 正在创建 Excel 快照: request_id={request_id}, 原因={reason}")
    try:
        snapshot = await run_in_threadpool(WorkbookSnapshot, contents)
    except Exception as exc:
        print(
            f"[告警] Excel 快照创建失败，尝试文本格式校验: "
            f"request_id={request_id}, 原因={reason}, 错误={exc}"
        )
        await parse_excel_text_for_import(contents, filename, request_id, f"{reason} 快照失败兜底")
        print(
            f"[告警] 当前文件无法创建工作簿快照，确定性单元格规则将受限: "
            f"request_id={request_id}, 原因={reason}"
        )
        return None

    print(
        f"[部署] Excel 快照创建完成: request_id={request_id}, 原因={reason}, "
        f"工作表数={len(snapshot.workbook.worksheets)}"
    )
    if DEBUG_IMPORT:
        try:
            await parse_excel_text_for_import(contents, filename, request_id, f"{reason} 调试输出")
        except Exception as exc:
            print(f"[告警] Excel 调试文本输出失败: request_id={request_id}, 原因={reason}, 错误={exc}")
    return snapshot


async def load_main_field_hints_for_frontend_import(
    java_client: Any,
    table_id: str,
    lib_name: str,
    request_id: str,
    reason: str,
) -> list[Dict[str, Any]]:
    try:
        xml_data_bean = await java_client.get_xml_data_bean(table_id, lib_name)
    except Exception as exc:
        print(
            f"[告警] 前端参数链路读取 xmlDataBean 失败，继续使用空主表提示: "
            f"request_id={request_id}, 原因={reason}, 错误={exc}"
        )
        write_debug_file(request_id, "xml_main_field_hints_error.txt", str(exc))
        return []

    main_field_hints = extract_main_field_hints(xml_data_bean)
    bean_table_count = len(xml_data_bean) if isinstance(xml_data_bean, list) else 0
    print(
        f"[日志] 前端参数链路 xmlDataBean 已加载: request_id={request_id}, 原因={reason}, "
        f"bean表数量={bean_table_count}, 主表提示数={len(main_field_hints)}"
    )
    if DEBUG_IMPORT:
        print(f"[调试][回退] 主表字段提示={json.dumps(main_field_hints, ensure_ascii=False)}")
    write_debug_file(request_id, "xml_main_field_hints.json", main_field_hints)
    return main_field_hints


async def import_with_frontend_params(
    request: Request,
    contents: bytes,
    filename: str,
    table_id: str,
    lib_name: str,
    main_table_data: Optional[str],
    sub_table_data: Optional[str],
    request_id: str,
    start_total: float,
    reason: str,
    response_log_label: str,
) -> ImportResponse:
    main_field_hints = await load_main_field_hints_for_frontend_import(
        request.app.state.java_client,
        table_id,
        lib_name,
        request_id,
        reason,
    )
    workbook_snapshot = None
    try:
        workbook_snapshot = await create_workbook_snapshot_for_import(contents, filename, request_id, reason)
        try:
            main_template, sub_template = parse_frontend_templates(main_table_data, sub_table_data)
            target_plan = build_param_target_plan(main_template, sub_template, main_field_hints)
            run_target_layout_shadow(request_id, target_plan, workbook_snapshot, reason)
        except Exception as exc:
            print(f"[告警] 前端参数目标计划影子分析失败: request_id={request_id}, 原因={reason}, 错误={exc}")
            write_debug_file(request_id, "param_target_shadow_error.txt", str(exc))
        data = await import_without_schema(
            main_table_data,
            sub_table_data,
            request_id,
            main_field_hints,
            contents,
            workbook_snapshot,
        )
    finally:
        if workbook_snapshot is not None:
            workbook_snapshot.close()
    print(f"[日志] 总耗时: {time.time() - start_total:.2f}s")
    response = ImportResponse(success=True, data=data)
    log_response_data_summary(response_log_label, response.data, DEBUG_IMPORT)
    return response




@router.post("/import-excel", response_model=ImportResponse)
async def import_excel(
        request: Request,
        file: UploadFile = File(...),
        table_id: str = Form(...),
        lib_name: str = Form(...),
        mainTableData: Optional[str] = Form(None),
        subTableData: Optional[str] = Form(None),
):
    start_total = time.time()
    request_id = uuid4().hex
    print(f"[日志] 导入请求: request_id={request_id}, table_id={table_id}, lib_name={lib_name}")

    filename = file.filename or ""
    log_incoming_params_debug(
        request_id=request_id,
        filename=filename,
        table_id=table_id,
        lib_name=lib_name,
        main_table_data=mainTableData,
        sub_table_data=subTableData,
    )

    if not filename.lower().endswith(('.xlsx', '.xlsm', '.xls')):
        print(f"[错误] 文件类型不支持: request_id={request_id}, 文件名={filename}")
        raise HTTPException(status_code=400, detail="仅支持 .xlsx、.xlsm 或 .xls 文件")

    contents = await file.read()
    print(
        f"[部署] 已接收上传文件: request_id={request_id}, "
        f"文件名={filename}, 内容类型={file.content_type}, 字节数={len(contents)}, "
        f"字节上限={MAX_UPLOAD_SIZE_BYTES}, 是否有mainTableData={mainTableData is not None}, "
        f"是否有subTableData={subTableData is not None}"
    )
    if len(contents) > MAX_UPLOAD_SIZE_BYTES:
        max_mb = MAX_UPLOAD_SIZE_BYTES // 1024 // 1024
        print(
            f"[错误] 上传文件超过大小限制: request_id={request_id}, "
            f"字节数={len(contents)}, 上限MB={max_mb}"
        )
        raise HTTPException(status_code=413, detail="Excel 文件过大，请缩小文件后重试")

    has_frontend_params = has_frontend_template_params(mainTableData, subTableData)

    print("[日志] 正在从 Java 服务获取 AMIS 配置...")
    start_java = time.time()
    try:
        schema_dict, mapping, field_desc, cache_hit = await get_schema_context(
            request.app.state.java_client,
            table_id,
            lib_name,
            _schema_cache,
            _schema_cache_lock,
            _schema_inflight,
            SCHEMA_CACHE_TTL_SECONDS,
        )
    except HTTPException as exc:
        if exc.status_code == 502 and has_frontend_params:
            print("[告警] Java schema 获取失败，改用前端参数链路")
            return await import_with_frontend_params(
                request,
                contents,
                filename,
                table_id,
                lib_name,
                mainTableData,
                subTableData,
                request_id,
                start_total,
                "schema 获取失败",
                "schema-failure-return",
            )
        raise
    print(f"[日志] Java/Schema 耗时: {time.time() - start_java:.2f}s, 缓存命中={cache_hit}")
    write_debug_file(request_id, "schema.json", schema_dict)
    write_debug_file(request_id, "mapping.json", mapping)

    print(f"[日志] 提取到主表字段: {len(mapping.get('main_fields', []))} 个")
    print(f"[日志] 提取到子表字段: {len(mapping.get('sub_fields', []))} 个")
    if len(mapping.get("sub_fields", [])) > 0:
        print(f"[日志] 子表字段示例: {[f['name'] for f in mapping['sub_fields'][:5]]}")

    if not has_schema_fields(mapping):
        if not has_frontend_params:
            raise HTTPException(status_code=400, detail="schema 没有字段，且未提供 mainTableData 或 subTableData")
        print("[告警] Java schema 未提取到字段，改用前端参数链路")
        return await import_with_frontend_params(
            request,
            contents,
            filename,
            table_id,
            lib_name,
            mainTableData,
            subTableData,
            request_id,
            start_total,
            "schema 字段为空",
            "empty-mapping-return",
        )

    schema_workbook_snapshot = await create_workbook_snapshot_for_import(
        contents,
        filename,
        request_id,
        "schema 字段链路",
    )
    target_plan = build_schema_target_plan(mapping)
    value_shadow = None
    skip_layout_shadow = False
    first_sheet = schema_workbook_snapshot.first_sheet if schema_workbook_snapshot is not None else None
    if first_sheet is not None:
        cell_count = int(first_sheet.max_row or 0) * int(first_sheet.max_column or 0)
        merged_count = len(first_sheet.merged_cells.ranges)
        skip_layout_shadow = cell_count > 2000 or int(first_sheet.max_column or 0) > 40
        if skip_layout_shadow:
            print(
                f"[日志] schema 表格过大，跳过目标布局影子分析: request_id={request_id}, "
                f"行数={first_sheet.max_row}, 列数={first_sheet.max_column}, 合并单元格数={merged_count}"
            )
    if not skip_layout_shadow:
        value_shadow = run_target_layout_shadow(request_id, target_plan, schema_workbook_snapshot, "schema 字段链路")
    schema_main_field_hints: list[Dict[str, Any]] = []
    try:
        schema_xml_data_bean = await request.app.state.java_client.get_xml_data_bean(table_id, lib_name)
        schema_main_field_hints = extract_main_field_hints(schema_xml_data_bean)
        write_debug_file(request_id, "schema_xml_main_field_hints.json", schema_main_field_hints)
    except Exception as exc:
        print(f"[告警] schema xmlDataBean 主表提示读取失败: request_id={request_id}, 错误={exc}")
        write_debug_file(request_id, "schema_xml_main_field_hints_error.txt", str(exc))

    layout_rule_seed = build_schema_rule_seed(value_shadow)
    label_value_rule_seed = build_schema_label_value_main_seed(mapping, schema_workbook_snapshot, schema_main_field_hints)
    axis_pair_rule_seed = build_schema_axis_pair_main_seed(mapping, schema_workbook_snapshot, schema_main_field_hints)
    repeating_rule_seed = build_schema_repeating_main_seed(mapping, schema_workbook_snapshot, schema_main_field_hints)
    subtable_matrix_rule_seed = build_schema_subtable_matrix_seed(mapping, schema_workbook_snapshot)
    # 通用链路：各 seed 只产候选证据，merge 内部走统一置信裁决。
    rule_seed = decide_schema_rule_candidates(
        layout_rule_seed,
        label_value_rule_seed,
        axis_pair_rule_seed,
        repeating_rule_seed,
        subtable_matrix_rule_seed,
        mapping=mapping,
        main_field_hints=schema_main_field_hints,
    )
    rule_data = rule_seed.get("data", {"mainTableData": {}, "subTableData": []})
    # LLM 只校验匹配统一裁决给出的低置信候选，不再另扫 Excel。
    llm_mapping = filter_mapping_for_llm(mapping, rule_seed, schema_main_field_hints, schema_workbook_snapshot)
    llm_candidate_evidence = llm_mapping.get("candidateEvidence", [])
    llm_candidate_summary = llm_mapping.get("candidateSummary", {})
    locked_null_slots = int(llm_candidate_summary.get("lockedNullSlots") or 0)
    decision_summary = rule_seed.get("summary") if isinstance(rule_seed.get("summary"), dict) else {}
    llm_field_desc = build_field_description(llm_mapping)
    write_debug_file(request_id, "schema_rule_seed.json", {
        key: rule_seed.get(key)
        for key in (
            "data", "lockedMainFields", "lockedSubFields", "lockedPaths",
            "details", "summary", "decisionLog", "llmMainCandidates",
        )
        if key in rule_seed
    })
    write_debug_file(request_id, "schema_candidate_decision.json", {
        "summary": decision_summary,
        "decisionLog": rule_seed.get("decisionLog") or [],
        "llmMainCandidates": rule_seed.get("llmMainCandidates") or [],
    })
    write_debug_file(request_id, "llm_candidate_evidence.json", llm_candidate_evidence)
    print(
        f"[日志] schema 规则优先处理: request_id={request_id}, "
        f"已锁定主表字段={len(rule_seed.get('lockedMainFields', []))}, "
        f"已锁定子表字段={len(rule_seed.get('lockedSubFields', []))}, "
        f"高置信空槽位={locked_null_slots}, "
        f"待LLM处理主表字段={len(llm_mapping.get('main_fields', []))}, "
        f"待LLM处理子表字段={len(llm_mapping.get('sub_fields', []))}, "
        f"低置信候选字段={len(llm_candidate_evidence)}"
    )
    print(
        f"[日志] 候选统一裁决: request_id={request_id}, "
        f"主表候选字段={decision_summary.get('mainCandidateFields', 0)}, "
        f"本地锁定={decision_summary.get('lockedMain', 0)}, "
        f"留给LLM={decision_summary.get('llmCandidateFields', 0)}, "
        f"LLM准入剔除={decision_summary.get('llmRejectedFields', 0)}, "
        f"丢弃={decision_summary.get('droppedFields', 0)}"
    )
    print(
        f"[日志] LLM候选来源: request_id={request_id}, "
        f"模式={llm_candidate_summary.get('mode', '未知')}, "
        f"裁决低置信字段={llm_candidate_summary.get('decisionLlmFields', 0)}, "
        f"送入LLM字段={len(llm_candidate_evidence)}"
    )
    print(
        f"[日志] LLM 候选过滤摘要: request_id={request_id}, "
        f"跳过原因={json.dumps(llm_candidate_summary.get('skipReasons', {}), ensure_ascii=False)}"
    )

    candidate_payload = {
        "说明": "只允许根据以下低置信候选证据判断字段值；证据含坐标、邻近关系、单位与类型信息。没有候选证据的字段不要填写。",
        "输出要求": {
            "mainTableData": "只返回候选字段，值必须等于候选 value 原文；无法确认返回 null。",
            "subTableData": "当前不处理子表，返回空数组。",
        },
        "字段定义": llm_field_desc,
        "低置信候选证据": llm_candidate_evidence,
    }

    system_prompt = """你是表单导入的低置信候选裁判，不是全表扫描器。

规则：
1. 只处理用户提供的“低置信候选证据”中的字段。
2. 每个字段只能从 candidates[].value 中选择一个原文值，不能改写、推断或自造值。
3. 如果候选证据与字段标签、数字编号、字段类型不一致，必须返回 null。
4. select、checkbox、无候选证据字段、已规则锁定字段都不允许填写。
5. 不要根据 Excel 其他位置推断字段值。
6. 返回 JSON only，结构必须是 {"mainTableData": {...}, "subTableData": []}。
"""
    user_prompt = json.dumps(candidate_payload, ensure_ascii=False, indent=2)

    if not has_schema_fields(llm_mapping):
        print(f"[日志] schema 字段已由规则判定: request_id={request_id}, 跳过 LLM")
        parsed = postprocess_json(rule_data, mapping)
        parsed = repair_schema_main_table_label_values(parsed, mapping, contents, request_id, schema_workbook_snapshot)
        if schema_workbook_snapshot is not None:
            schema_workbook_snapshot.close()
        print(f"[日志] 总耗时: {time.time() - start_total:.2f}s")
        return ImportResponse(success=True, data=parsed)

    messages = [
        {"role": "system", "content": system_prompt},
        {"role": "user", "content": user_prompt},
    ]
    write_debug_file(request_id, "messages.json", messages)

    print("[日志] 正在调用 LLM...")
    start_llm = time.time()
    try:
        print(
            f"[部署][schema] LLM 请求已准备: "
            f"request_id={request_id}, 低置信候选字段数={len(llm_candidate_evidence)}, "
            f"LLM主表字段数={len(llm_mapping.get('main_fields', []))}, "
            f"LLM子表字段数={len(llm_mapping.get('sub_fields', []))}, "
            f"系统提示字符数={len(system_prompt)}, 用户提示字符数={len(user_prompt)}"
        )
        response = await call_llm_with_retry(llm, messages)
        print(f"[日志] LLM 调用耗时: {time.time() - start_llm:.2f}s")
        raw_content = response.content
        write_debug_file(request_id, "llm_response.txt", raw_content)

        parsed, json_error = try_fix_json(raw_content)
        if parsed is None:
            raise ValueError(f"LLM 返回内容不是有效 JSON: {json_error}\nraw={raw_content[:500]}")
        if not isinstance(parsed, dict):
            raise ValueError("LLM 返回 JSON 不是对象")

        main_data = parsed.get("mainTableData", {})
        print(
            f"[日志] LLM 解析结果: "
            f"主表字段数={len(main_data) if isinstance(main_data, dict) else 0}, "
            f"子表行数={len(parsed.get('subTableData', []))}"
        )
        if DEBUG_IMPORT:
            print("\n[调试] ========== LLM 主表结果 ==========")
            for field in mapping.get("main_fields", []):
                fname = field["name"]
                value = main_data.get(fname) if isinstance(main_data, dict) else None
                print(f"  {fname} = {value}")
            print("[调试] ========================================\n")

        parsed = merge_schema_rule_and_llm_result(rule_data, parsed, rule_seed, llm_candidate_evidence)
        write_debug_file(request_id, "schema_rule_merged.json", parsed)
        parsed = postprocess_json(parsed, mapping)
        parsed = repair_schema_main_table_label_values(parsed, mapping, contents, request_id, schema_workbook_snapshot)
        print(f"[日志] 总耗时: {time.time() - start_total:.2f}s")
        return ImportResponse(success=True, data=parsed)
    except (httpx.TimeoutException, TimeoutError) as e:
        print(f"[告警] LLM 调用超时，返回规则结果: request_id={request_id}, 错误={e}")
        parsed = postprocess_json(rule_data, mapping)
        parsed = repair_schema_main_table_label_values(parsed, mapping, contents, request_id, schema_workbook_snapshot)
        print(f"[日志] 总耗时: {time.time() - start_total:.2f}s")
        return ImportResponse(success=True, data=parsed)
    except Exception as e:
        print(f"[告警] LLM 调用失败，返回规则结果: request_id={request_id}, 错误={e}")
        parsed = postprocess_json(rule_data, mapping)
        parsed = repair_schema_main_table_label_values(parsed, mapping, contents, request_id, schema_workbook_snapshot)
        print(f"[日志] 总耗时: {time.time() - start_total:.2f}s")
        return ImportResponse(success=True, data=parsed)
    finally:
        if schema_workbook_snapshot is not None:
            schema_workbook_snapshot.close()




@router.get("/")
async def root():
    return {"message": "Excel 导入接口已就绪"}


app.include_router(router)

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
