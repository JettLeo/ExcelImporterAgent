import asyncio
import base64
import json
import logging
import os
from typing import Any, Dict, Optional

import httpx
from dotenv import load_dotenv

load_dotenv()

logger = logging.getLogger("excel_importer.java")


class JavaServiceClient:
    def __init__(self, client: Optional[httpx.AsyncClient] = None):
        self.base_url = os.getenv("JAVA_ADMIN_BASE", "http://localhost:8080").rstrip("/")
        self.system_type = os.getenv("SYSTEM_TYPE", "220test")
        self.timeout = httpx.Timeout(float(os.getenv("JAVA_TIMEOUT_SECONDS", "30")))
        self.max_retries = int(os.getenv("JAVA_MAX_RETRIES", "3"))
        self._client = client
        self._owns_client = client is None
        self._form_config_cache: Dict[tuple[str, str], Dict[str, Any]] = {}

    def _ensure_client(self) -> httpx.AsyncClient:
        if self._client is None:
            self._client = httpx.AsyncClient(
                timeout=self.timeout,
                limits=httpx.Limits(max_connections=20, max_keepalive_connections=10),
            )
        return self._client

    async def close(self) -> None:
        if self._client is not None and self._owns_client:
            await self._client.aclose()
            self._client = None

    async def fetch_ui_data(self, table_id: str, lib_name: str, type_: str = "2") -> Optional[Dict[str, Any]]:
        url = f"{self.base_url}/tableform/getJson"
        params = {"tableId": table_id, "libName": lib_name, "type": type_}
        headers = {
            "systemType": self.system_type,
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        }

        client = self._ensure_client()
        last_exception: Exception | None = None
        for attempt in range(self.max_retries):
            try:
                logger.info("请求 Java 服务: %s params=%s attempt=%s/%s", url, params, attempt + 1, self.max_retries)
                resp = await client.post(url, params=params, headers=headers)
                resp.raise_for_status()
                return resp.json()
            except httpx.TimeoutException as exc:
                last_exception = exc
                wait_time = 2 ** attempt
                logger.warning("Java 服务请求超时，%s 秒后重试", wait_time)
                await asyncio.sleep(wait_time)
            except Exception as exc:
                last_exception = exc
                logger.warning("Java 服务请求异常: %s", exc)
                if attempt == self.max_retries - 1:
                    break
                await asyncio.sleep(1)

        logger.error("调用 Java 服务失败: base_url=%s table_id=%s lib_name=%s error=%s", self.base_url, table_id, lib_name, last_exception)
        return None

    async def get_form_config(self, table_id: str, lib_name: str) -> Optional[Dict[str, Any]]:
        cache_key = (table_id, lib_name)
        if cache_key in self._form_config_cache:
            return self._form_config_cache[cache_key]

        full_response = await self.fetch_ui_data(table_id, lib_name)
        if not full_response:
            return None

        data_field = full_response.get("data") if isinstance(full_response, dict) and "code" in full_response else full_response
        if not isinstance(data_field, dict):
            return None

        raw_ui_data = data_field.get("uiData")
        amis_schema = None
        if raw_ui_data and isinstance(raw_ui_data, str):
            try:
                decoded_str = base64.b64decode(raw_ui_data).decode("utf-8")
                if decoded_str.lstrip().startswith(("{", "[")):
                    amis_schema = json.loads(decoded_str)
            except Exception as exc:
                logger.exception("解码 uiData 失败: %s", exc)

        form_config = {
            "amis_schema": amis_schema,
            "xml_data_bean": data_field.get("xmLDataBean") if isinstance(data_field.get("xmLDataBean"), list) else [],
        }
        self._form_config_cache[cache_key] = form_config
        return form_config

    async def get_xml_data_bean(self, table_id: str, lib_name: str) -> list[Dict[str, Any]]:
        form_config = await self.get_form_config(table_id, lib_name)
        if not form_config:
            return []

        xml_data_bean = form_config.get("xml_data_bean")
        return xml_data_bean if isinstance(xml_data_bean, list) else []

    async def get_amis_schema(self, table_id: str, lib_name: str) -> Optional[Dict[str, Any]]:
        form_config = await self.get_form_config(table_id, lib_name)
        if not form_config:
            return None
        return form_config.get("amis_schema")
