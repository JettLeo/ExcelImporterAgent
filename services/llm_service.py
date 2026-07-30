import asyncio
import json
import os
import re
from typing import Optional, Tuple

import httpx


def is_llm_auth_error(exc: Exception) -> bool:
    text = str(exc).lower()
    return "401" in text or "invalid token" in text or "authentication" in text


async def call_llm_with_retry(llm_client, messages, max_retries=1, timeout_seconds: float | None = None):
    if timeout_seconds is None:
        timeout_seconds = float(os.getenv("LLM_CALL_TIMEOUT_SECONDS", "45"))
    last_exception = None
    for attempt in range(max_retries):
        try:
            response = await asyncio.wait_for(llm_client.ainvoke(messages), timeout=timeout_seconds)
            return response
        except (httpx.TimeoutException, TimeoutError, asyncio.TimeoutError) as e:
            last_exception = e
            wait_time = 2 ** attempt
            print(
                f"[告警] LLM 调用超时: 尝试={attempt + 1}/{max_retries}, "
                f"超时秒数={timeout_seconds}, {wait_time} 秒后重试"
            )
            if attempt < max_retries - 1:
                await asyncio.sleep(wait_time)
        except Exception as e:
            last_exception = e
            print(f"[错误] LLM 调用失败: 尝试={attempt + 1}/{max_retries}, 错误={e}")
            if is_llm_auth_error(e):
                print("[错误] LLM 认证失败，跳过重试")
                break
            if attempt == max_retries - 1:
                break
            await asyncio.sleep(1)
    raise last_exception


def try_fix_json(raw: str) -> Tuple[Optional[dict], str]:
    json_match = re.search(r'\{[\s\S]*\}|\[[\s\S]*\]', raw)
    if not json_match:
        return None, "No JSON object found"

    json_str = json_match.group(0)

    try:
        return json.loads(json_str), ""
    except json.JSONDecodeError as e:
        print(f"[告警] JSON 解析失败，尝试修复: {e}")

    json_str = re.sub(r'//.*?\n', '', json_str)
    json_str = re.sub(r'/\*.*?\*/', '', json_str, flags=re.DOTALL)
    json_str = re.sub(r',\s*}', '}', json_str)
    json_str = re.sub(r',\s*]', ']', json_str)
    json_str = re.sub(r"'([^']+)'\s*:", r'"\1":', json_str)
    json_str = re.sub(r":\s*'([^']*)'", r': "\1"', json_str)

    try:
        return json.loads(json_str), ""
    except json.JSONDecodeError as e:
        return None, f"JSON repair failed: {e}"

# compatibility alias
try_parse_json = try_fix_json

