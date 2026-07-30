import asyncio
import time
from typing import Any, Dict, Tuple

from fastapi import HTTPException

from utils.schema_utils import extract_field_mapping, build_field_description


async def get_schema_context(
    java_client,
    table_id: str,
    lib_name: str,
    schema_cache: Dict[Tuple[str, str], Tuple[float, Dict[str, Any], Dict[str, Any], str]],
    schema_cache_lock: asyncio.Lock,
    schema_inflight: Dict[Tuple[str, str], asyncio.Task],
    schema_cache_ttl_seconds: int,
) -> Tuple[Dict[str, Any], Dict[str, Any], str, bool]:
    cache_key = (table_id, lib_name)
    now = time.monotonic()

    async with schema_cache_lock:
        cached = schema_cache.get(cache_key)
        if cached and now - cached[0] < schema_cache_ttl_seconds:
            _, schema_dict, mapping, field_desc = cached
            print(
                f"[部署][schema] 命中表单配置缓存: table_id={table_id}, lib_name={lib_name}, "
                f"age={now - cached[0]:.2f}s"
            )
            return schema_dict, mapping, field_desc, True

        task = schema_inflight.get(cache_key)
        is_owner = task is None
        if is_owner:
            print(f"[部署][schema] 缓存未命中，正在获取 Java 表单配置: table_id={table_id}, lib_name={lib_name}")
            task = asyncio.create_task(java_client.get_amis_schema(table_id, lib_name))
            schema_inflight[cache_key] = task
        else:
            print(f"[部署][schema] 等待相同表单配置请求完成: table_id={table_id}, lib_name={lib_name}")

    try:
        schema_dict = await task
        if not schema_dict:
            raise HTTPException(status_code=502, detail="获取或解析 Java 表单配置失败")

        async with schema_cache_lock:
            cached = schema_cache.get(cache_key)
            if cached and time.monotonic() - cached[0] < schema_cache_ttl_seconds:
                _, cached_schema, cached_mapping, cached_field_desc = cached
                return cached_schema, cached_mapping, cached_field_desc, True

            mapping = extract_field_mapping(schema_dict)
            field_desc = build_field_description(mapping)
            schema_cache[cache_key] = (time.monotonic(), schema_dict, mapping, field_desc)
            print(
                f"[部署][schema] 已缓存 Java 表单配置: table_id={table_id}, lib_name={lib_name}, "
                f"主表字段数={len(mapping.get('main_fields', []))}, "
                f"子表字段数={len(mapping.get('sub_fields', []))}"
            )
    finally:
        if is_owner:
            async with schema_cache_lock:
                if schema_inflight.get(cache_key) is task:
                    schema_inflight.pop(cache_key, None)

    return schema_dict, mapping, field_desc, False
