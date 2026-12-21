"""腾讯文档 sheet-mcp 最小客户端（仅标准库），用 TENCENT_DOCS_TOKEN 读表。"""
from __future__ import annotations

import json
import ssl
import urllib.error
import urllib.request

SHEET_MCP_URL = "https://docs.qq.com/api/v6/sheet/mcp"


def _ssl_ctx():
    try:
        import certifi

        return ssl.create_default_context(cafile=certifi.where())
    except Exception:
        return ssl.create_default_context()


class SheetMCP:
    def __init__(self, token: str, url: str = SHEET_MCP_URL, timeout: int = 90):
        if not token:
            raise ValueError("缺少 TENCENT_DOCS_TOKEN")
        self.token = token
        self.url = url
        self.timeout = timeout
        self.session_id: str | None = None
        self._id = 0
        self._ctx = _ssl_ctx()

    def _post(self, payload: dict, expect_reply: bool = True):
        headers = {
            "Authorization": self.token,
            "Content-Type": "application/json",
            "Accept": "application/json, text/event-stream",
            "User-Agent": "BeianSync/2.0",
        }
        if self.session_id:
            headers["Mcp-Session-Id"] = self.session_id
        req = urllib.request.Request(
            self.url, data=json.dumps(payload).encode("utf-8"), headers=headers, method="POST"
        )
        try:
            with urllib.request.urlopen(req, context=self._ctx, timeout=self.timeout) as resp:
                sid = resp.headers.get("Mcp-Session-Id")
                if sid:
                    self.session_id = sid
                body = resp.read().decode("utf-8", errors="replace")
                ctype = resp.headers.get("Content-Type", "")
        except urllib.error.HTTPError as e:
            detail = e.read().decode("utf-8", errors="replace")[:300]
            raise RuntimeError(f"sheet-mcp HTTP {e.code}: {detail}") from None
        if not expect_reply:
            return None
        return self._parse(body, ctype, payload.get("id"))

    @staticmethod
    def _parse(body: str, ctype: str, want_id):
        msgs = []
        if "text/event-stream" in ctype or body.lstrip().startswith(("event:", "data:")):
            for line in body.splitlines():
                if line.startswith("data:"):
                    chunk = line[5:].strip()
                    if chunk:
                        try:
                            msgs.append(json.loads(chunk))
                        except json.JSONDecodeError:
                            pass
        else:
            msgs.append(json.loads(body))
        for m in msgs:
            if m.get("id") == want_id:
                if "error" in m:
                    raise RuntimeError(f"sheet-mcp error: {m['error']}")
                return m.get("result")
        raise RuntimeError(f"sheet-mcp 无有效响应: {body[:300]}")

    def _next_id(self) -> int:
        self._id += 1
        return self._id

    def initialize(self):
        self._post(
            {
                "jsonrpc": "2.0",
                "id": self._next_id(),
                "method": "initialize",
                "params": {
                    "protocolVersion": "2025-03-26",
                    "capabilities": {},
                    "clientInfo": {"name": "beian-sync", "version": "2.0"},
                },
            }
        )
        try:
            self._post({"jsonrpc": "2.0", "method": "notifications/initialized"}, expect_reply=False)
        except RuntimeError:
            pass

    def call(self, name: str, arguments: dict) -> dict:
        result = self._post(
            {
                "jsonrpc": "2.0",
                "id": self._next_id(),
                "method": "tools/call",
                "params": {"name": name, "arguments": arguments},
            }
        )
        if result is None:
            raise RuntimeError(f"{name} 无返回")
        if result.get("isError"):
            text = "".join(c.get("text", "") for c in result.get("content", []))
            if "400006" in text:
                raise PermissionError("TENCENT_DOCS_TOKEN 鉴权失败（400006），请重新获取 token")
            raise RuntimeError(f"{name} 失败: {text[:300]}")
        if isinstance(result.get("structuredContent"), dict):
            return result["structuredContent"]
        text = "".join(c.get("text", "") for c in result.get("content", []) if c.get("type") == "text")
        try:
            return json.loads(text)
        except json.JSONDecodeError:
            raise RuntimeError(f"{name} 返回无法解析: {text[:300]}") from None
