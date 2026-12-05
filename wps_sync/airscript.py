"""AirScript 脚本令牌（Webhook）调用封装。

协议要点：
- POST https://www.kdocs.cn/api/v3/ide/file/{file_id}/script/{script_id}/sync_task
- Header: AirScript-Token
- Body:   {"Context": {"argv": {...}}}
- 脚本最后一个表达式作为 data.result 返回
"""

from __future__ import annotations

import json
from typing import Any

import requests


class AirScriptError(RuntimeError):
    pass


def _endpoint(webhook: str) -> str:
    """把 webhook 链接规范成同步执行接口地址。"""
    url = (webhook or "").strip()
    if not url:
        raise AirScriptError("未配置 webhook 链接")
    if url.endswith("/sync_task") or url.endswith("/task"):
        return url
    return url.rstrip("/") + "/sync_task"


def _decode(raw: Any) -> Any:
    """解析脚本返回值，兼容字符串、JSON 字符串和二次编码。"""
    if isinstance(raw, (dict, list)):
        return raw
    text = str(raw).strip() if raw is not None else ""
    if not text or text == "[Undefined]":
        return None
    for _ in range(2):
        try:
            value = json.loads(text)
        except json.JSONDecodeError:
            return text
        if isinstance(value, str):
            text = value.strip()
            continue
        return value
    return text


def call(
    webhook: str,
    token: str,
    argv: dict[str, Any],
    context: dict[str, Any] | None = None,
    timeout: int = 120,
) -> Any:
    """同步执行脚本，返回最后一个表达式的值（已解析）。"""
    if not token:
        raise AirScriptError("未配置 AirScript 令牌")

    payload = {"Context": {**(context or {}), "argv": argv}}
    resp = requests.post(
        _endpoint(webhook),
        json=payload,
        headers={"AirScript-Token": token, "Content-Type": "application/json"},
        timeout=timeout,
    )
    if resp.status_code != 200:
        raise AirScriptError(f"HTTP {resp.status_code}: {resp.text[:500]}")

    try:
        body = resp.json()
    except ValueError as exc:
        raise AirScriptError(f"接口返回不是 JSON：{resp.text[:500]}") from exc

    code = body.get("code")
    if code not in (None, 0):
        raise AirScriptError(
            f"脚本执行失败 code={code}：{json.dumps(body, ensure_ascii=False)[:800]}"
        )

    data = body.get("data")
    if isinstance(data, str):
        data = _decode(data)
    if not isinstance(data, dict):
        data = {}

    # 兼容 {"data": {"result": ...}} 与 {"data": {"data": {"result": ...}}}
    inner = data.get("data")
    if isinstance(inner, dict) and "result" in inner:
        data = inner

    value = _decode(data.get("result"))
    if isinstance(value, list) and len(value) == 1:
        value = value[0]
    if isinstance(value, dict) and value.get("success") is False:
        raise AirScriptError(
            str(value.get("error") or value.get("message") or "脚本执行失败")
        )
    return value
