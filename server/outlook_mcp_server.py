#!/usr/bin/env python3
"""Stdio Model Context Protocol (MCP) server for Microsoft Outlook via Microsoft Graph."""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any, Dict, Optional

# Ensure parent plugin directory is importable when invoked directly as a script.
_PLUGIN_ROOT = Path(__file__).resolve().parent.parent
if str(_PLUGIN_ROOT) not in sys.path:
    sys.path.insert(0, str(_PLUGIN_ROOT))

from server import __version__
from server.auth import AuthRequiredError, ConfigError, OAuthError, OutlookAuthManager
from server.graph import GraphAPIError, GraphClient
from server.permissions import PermissionDeniedError
from server.tools import OutlookToolbox

SUPPORTED_PROTOCOL_VERSIONS = {"2025-06-18", "2025-03-26", "2024-11-05"}
DEFAULT_PROTOCOL_VERSION = "2025-03-26"


class OutlookMCPServer:
    """JSON-RPC 2.0 MCP server communicating over stdio."""

    def __init__(self, toolbox: Optional[OutlookToolbox] = None) -> None:
        if toolbox is None:
            auth = OutlookAuthManager()
            graph = GraphClient(auth)
            toolbox = OutlookToolbox(auth, graph)
        self.toolbox = toolbox

    def handle_message(self, message: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        """Handle a single JSON-RPC 2.0 request/notification. Returns None for notifications."""
        if not isinstance(message, dict) or message.get("jsonrpc") != "2.0":
            return self._error(None, -32600, "Invalid Request: expected JSON-RPC 2.0 object.")

        msg_id = message.get("id")
        method = message.get("method")
        params = message.get("params") or {}
        is_notification = "id" not in message

        if not isinstance(method, str):
            return None if is_notification else self._error(msg_id, -32600, "Invalid Request: missing method.")

        if method == "initialize":
            client_version = params.get("protocolVersion")
            negotiated = (
                client_version
                if isinstance(client_version, str) and client_version in SUPPORTED_PROTOCOL_VERSIONS
                else DEFAULT_PROTOCOL_VERSION
            )
            return self._result(
                msg_id,
                {
                    "protocolVersion": negotiated,
                    "capabilities": {
                        "tools": {"listChanged": False},
                    },
                    "serverInfo": {
                        "name": "outlook-graph",
                        "version": __version__,
                    },
                },
            )

        if method in ("notifications/initialized", "notifications/cancelled"):
            return None

        if method == "ping":
            return None if is_notification else self._result(msg_id, {})

        if method == "tools/list":
            return self._result(msg_id, {"tools": self.toolbox.list_tools()})

        if method == "tools/call":
            tool_name = params.get("name")
            arguments = params.get("arguments") or {}
            if not isinstance(tool_name, str) or not tool_name:
                return self._error(msg_id, -32602, "Invalid params: `name` must be a non-empty string.")
            if not isinstance(arguments, dict):
                return self._error(msg_id, -32602, "Invalid params: `arguments` must be an object.")
            return self._call_tool(msg_id, tool_name, arguments)

        if method == "resources/list":
            return self._result(msg_id, {"resources": []})

        if method == "prompts/list":
            return self._result(msg_id, {"prompts": []})

        if is_notification:
            return None
        return self._error(msg_id, -32601, f"Method not found: {method}")

    def _call_tool(self, msg_id: Any, tool_name: str, arguments: Dict[str, Any]) -> Dict[str, Any]:
        try:
            payload = self.toolbox.call_tool(tool_name, arguments)
            return self._result(
                msg_id,
                {
                    "content": [
                        {
                            "type": "text",
                            "text": json.dumps(payload, indent=2, ensure_ascii=False),
                        }
                    ],
                    "isError": False,
                },
            )
        except (
            ConfigError,
            AuthRequiredError,
            OAuthError,
            GraphAPIError,
            PermissionDeniedError,
            ValueError,
        ) as exc:
            error_payload = {
                "error": type(exc).__name__,
                "message": str(exc),
            }
            return self._result(
                msg_id,
                {
                    "content": [
                        {
                            "type": "text",
                            "text": json.dumps(error_payload, indent=2, ensure_ascii=False),
                        }
                    ],
                    "isError": True,
                },
            )
        except Exception as exc:  # noqa: BLE001
            sys.stderr.write(f"[outlook-graph] Unexpected error in {tool_name}: {exc!r}\n")
            sys.stderr.flush()
            return self._result(
                msg_id,
                {
                    "content": [
                        {
                            "type": "text",
                            "text": json.dumps(
                                {"error": "InternalError", "message": str(exc)},
                                indent=2,
                                ensure_ascii=False,
                            ),
                        }
                    ],
                    "isError": True,
                },
            )

    @staticmethod
    def _result(msg_id: Any, result: Dict[str, Any]) -> Dict[str, Any]:
        return {"jsonrpc": "2.0", "id": msg_id, "result": result}

    @staticmethod
    def _error(msg_id: Any, code: int, message: str) -> Dict[str, Any]:
        return {"jsonrpc": "2.0", "id": msg_id, "error": {"code": code, "message": message}}

    def serve_stdio(self) -> None:
        """Main stdio loop reading newline-delimited JSON-RPC messages."""
        for raw_line in sys.stdin:
            line = raw_line.strip()
            if not line:
                continue
            try:
                message = json.loads(line)
            except json.JSONDecodeError as exc:
                response = self._error(None, -32700, f"Parse error: {exc}")
            else:
                response = self.handle_message(message)

            if response is not None:
                sys.stdout.write(json.dumps(response, ensure_ascii=False) + "\n")
                sys.stdout.flush()


def main() -> None:
    server = OutlookMCPServer()
    server.serve_stdio()


if __name__ == "__main__":
    main()
