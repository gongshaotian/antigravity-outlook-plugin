"""Unit and stdio integration tests for the Antigravity Outlook MCP plugin."""

from __future__ import annotations

import json
import os
import stat
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import parse_qs, urlparse

PLUGIN_ROOT = Path(__file__).resolve().parent.parent
if str(PLUGIN_ROOT) not in sys.path:
    sys.path.insert(0, str(PLUGIN_ROOT))

from server.auth import AuthRequiredError, DEFAULT_CLIENT_ID, OAuthError, OutlookAuthManager
from server.formatting import (
    escape_odata_string,
    escape_search_query,
    html_to_text,
    parse_recipients,
    validate_graph_id,
)
from server.graph import GraphAPIError, GraphClient
from server.outlook_mcp_server import OutlookMCPServer
from server.tools import TOOL_DEFINITIONS, OutlookToolbox


class FormattingTests(unittest.TestCase):
    def test_html_to_text_strips_scripts_styles_and_preserves_links(self) -> None:
        raw = (
            "<html><head><style>body{color:red}</style></head>"
            "<body><script>alert(1)</script>"
            "<p>Hello <b>World</b>!</p>"
            "<ul><li>Item 1</li><li>Check <a href='https://example.com'>docs</a></li></ul>"
            "</body></html>"
        )
        text = html_to_text(raw)
        self.assertNotIn("alert(1)", text)
        self.assertNotIn("color:red", text)
        self.assertIn("Hello World!", text)
        self.assertIn("- Item 1", text)
        self.assertIn("docs (https://example.com)", text)

    def test_parse_recipients_formats_and_validates(self) -> None:
        parsed = parse_recipients(["Alice <alice@example.com>", "bob@example.com"])
        self.assertEqual(
            parsed,
            [
                {"emailAddress": {"address": "alice@example.com", "name": "Alice"}},
                {"emailAddress": {"address": "bob@example.com"}},
            ],
        )
        with self.assertRaises(ValueError):
            parse_recipients(["not-an-email"])

    def test_validate_graph_id_blocks_path_traversal(self) -> None:
        self.assertEqual(validate_graph_id("AAMkAGI2==+1"), "AAMkAGI2%3D%3D%2B1")
        for bad in ("", "   ", "../me", "abc/def", "abc?foo=1", "abc#frag"):
            with self.assertRaises(ValueError):
                validate_graph_id(bad)

    def test_odata_and_search_escaping(self) -> None:
        self.assertEqual(escape_odata_string("o'connor@example.com"), "o''connor@example.com")
        self.assertEqual(escape_search_query('hello "world"'), '"hello \\"world\\""')


class AuthManagerTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmpdir = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmpdir.cleanup)
        self.now = 1_700_000_000.0
        self.calls: List[Tuple[str, Dict[str, str]]] = []
        self.responses: List[Tuple[int, Dict[str, Any]]] = []

    def _fake_post(self, url: str, form: Dict[str, str], timeout: int) -> Tuple[int, Dict[str, Any]]:
        _ = timeout
        self.calls.append((url, form))
        return self.responses.pop(0)

    def _make_auth(self) -> OutlookAuthManager:
        return OutlookAuthManager(
            data_dir=self.tmpdir.name,
            post_form=self._fake_post,
            now_fn=lambda: self.now,
        )

    def test_default_public_client_id_works_out_of_the_box(self) -> None:
        auth = self._make_auth()
        st = auth.status()
        self.assertTrue(st["configured"])
        self.assertEqual(st["client_id"], DEFAULT_CLIENT_ID)
        self.assertTrue(st["using_default_client_id"])

        auth.configure(client_id="custom-override-id")
        st2 = auth.status()
        self.assertEqual(st2["client_id"], "custom-override-id")
        self.assertFalse(st2["using_default_client_id"])

    def test_configure_and_device_code_flow_with_auto_refresh(self) -> None:
        auth = self._make_auth()
        cfg = auth.configure(client_id="11111111-2222-3333-4444-555555555555")
        self.assertTrue(cfg["configured"])
        self.assertEqual(cfg["tenant_id"], "common")

        # Verify 0600 permissions on config file
        mode = stat.S_IMODE(os.stat(auth.config_path).st_mode)
        self.assertEqual(mode, 0o600)

        # Start device code flow
        self.responses.append(
            (
                200,
                {
                    "device_code": "dev-code-123",
                    "user_code": "ABCD-EFGH",
                    "verification_uri": "https://microsoft.com/devicelogin",
                    "expires_in": 900,
                    "interval": 5,
                    "message": "Open https://microsoft.com/devicelogin and enter ABCD-EFGH",
                },
            )
        )
        started = auth.start_device_code_flow()
        self.assertEqual(started["user_code"], "ABCD-EFGH")
        self.assertEqual(started["verification_uri"], "https://microsoft.com/devicelogin")

        # First poll: still pending
        self.responses.append((400, {"error": "authorization_pending", "error_description": "Waiting"}))
        pending_res = auth.complete_auth()
        self.assertFalse(pending_res["authenticated"])
        self.assertEqual(pending_res["status"], "authorization_pending")

        # Second poll: success
        self.responses.append(
            (
                200,
                {
                    "access_token": "tok-initial",
                    "refresh_token": "ref-initial",
                    "expires_in": 3600,
                    "scope": "User.Read Mail.ReadWrite",
                },
            )
        )
        done = auth.complete_auth()
        self.assertTrue(done["authenticated"])
        self.assertFalse(auth.pending_path.exists())
        self.assertEqual(stat.S_IMODE(os.stat(auth.tokens_path).st_mode), 0o600)

        # Active token returned without network call
        self.assertEqual(auth.get_valid_access_token(), "tok-initial")

        # Advance time near expiry -> triggers automatic refresh
        self.now += 3550
        self.responses.append(
            (
                200,
                {
                    "access_token": "tok-refreshed",
                    "refresh_token": "ref-rotated",
                    "expires_in": 3600,
                    "scope": "User.Read Mail.ReadWrite",
                },
            )
        )
        self.assertEqual(auth.get_valid_access_token(), "tok-refreshed")
        self.assertEqual(self.calls[-1][1]["grant_type"], "refresh_token")

        # Logout cleans up
        logout = auth.logout()
        self.assertTrue(logout["logged_out"])
        with self.assertRaises(AuthRequiredError):
            auth.get_valid_access_token()

    def test_pkce_flow_and_state_validation(self) -> None:
        auth = self._make_auth()
        auth.configure(client_id="client-abc", tenant_id="consumers")
        started = auth.start_pkce_flow(start_local_listener=False)
        parsed = urlparse(started["authorization_url"])
        query = parse_qs(parsed.query)
        self.assertEqual(query["code_challenge_method"], ["S256"])
        state = query["state"][0]

        # Mismatched state is rejected
        with self.assertRaises(OAuthError) as ctx:
            auth.complete_auth(redirect_url="http://localhost:8765/callback?code=xyz&state=wrong")
        self.assertEqual(ctx.exception.error, "state_mismatch")

        # Matching state exchanges code + verifier
        self.responses.append(
            (
                200,
                {
                    "access_token": "pkce-tok",
                    "refresh_token": "pkce-ref",
                    "expires_in": 3600,
                    "scope": "User.Read",
                },
            )
        )
        done = auth.complete_auth(redirect_url=f"http://localhost:8765/callback?code=xyz&state={state}")
        self.assertTrue(done["authenticated"])
        self.assertEqual(self.calls[-1][1]["grant_type"], "authorization_code")
        self.assertTrue(len(self.calls[-1][1]["code_verifier"]) > 30)


class GraphAndToolsTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmpdir = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmpdir.cleanup)
        self.http_requests: List[Tuple[str, str, Dict[str, str], Optional[Dict[str, Any]]]] = []
        self.http_responses: List[Tuple[int, Dict[str, str], bytes]] = []
        self.token_responses: List[Tuple[int, Dict[str, Any]]] = []

        self.auth = OutlookAuthManager(
            data_dir=self.tmpdir.name,
            post_form=self._fake_post_form,
            now_fn=lambda: 1_700_000_000.0,
        )
        self.auth.configure(client_id="test-client-id")
        # Seed a valid token directly
        self.auth._save_token_response(
            {
                "access_token": "tok-1",
                "refresh_token": "ref-1",
                "expires_in": 3600,
                "scope": "User.Read Mail.ReadWrite Mail.Send Calendars.ReadWrite Contacts.Read",
            },
            tenant_id="common",
            client_id="test-client-id",
        )
        self.graph = GraphClient(
            self.auth,
            http_call=self._fake_http,
            sleep_fn=lambda _: None,
        )
        self.toolbox = OutlookToolbox(self.auth, self.graph)

    def _fake_post_form(self, url: str, form: Dict[str, str], timeout: int) -> Tuple[int, Dict[str, Any]]:
        _ = (url, form, timeout)
        return self.token_responses.pop(0)

    def _fake_http(
        self,
        method: str,
        url: str,
        headers: Dict[str, str],
        body_bytes: Optional[bytes],
        timeout: int,
    ) -> Tuple[int, Dict[str, str], bytes]:
        _ = timeout
        body = json.loads(body_bytes.decode("utf-8")) if body_bytes else None
        self.http_requests.append((method, url, headers, body))
        return self.http_responses.pop(0)

    def _enqueue_json(self, payload: Any, status: int = 200, headers: Optional[Dict[str, str]] = None) -> None:
        raw = b"" if payload is None else json.dumps(payload).encode("utf-8")
        self.http_responses.append((status, headers or {}, raw))

    def test_graph_retries_on_401_and_429(self) -> None:
        self._enqueue_json({"error": {"code": "InvalidAuthenticationToken", "message": "Expired"}}, status=401)
        self.token_responses.append(
            (200, {"access_token": "tok-2", "refresh_token": "ref-2", "expires_in": 3600})
        )
        self._enqueue_json({"error": {"code": "TooManyRequests", "message": "Slow down"}}, status=429, headers={"retry-after": "1"})
        self._enqueue_json({"id": "me-1", "displayName": "Ada Lovelace", "mail": "ada@outlook.com"})

        status = self.toolbox.call_tool("outlook_auth_status", {"fetch_profile": True})
        self.assertEqual(status["profile"]["email"], "ada@outlook.com")
        self.assertEqual(len(self.http_requests), 3)
        self.assertEqual(self.http_requests[1][2]["Authorization"], "Bearer tok-2")

    def test_list_messages_filter_vs_search_quirks(self) -> None:
        # Filter mode: includes $filter, $orderby, $skip
        self._enqueue_json(
            {
                "value": [
                    {
                        "id": "m1",
                        "subject": "Quarterly Update",
                        "from": {"emailAddress": {"name": "Alice", "address": "alice@example.com"}},
                        "isRead": False,
                        "bodyPreview": "Hi team",
                    }
                ]
            }
        )
        res = self.toolbox.call_tool(
            "outlook_list_messages",
            {"folder": "inbox", "unread_only": True, "from_email": "alice@example.com", "skip": 5},
        )
        self.assertEqual(res["count"], 1)
        _, url, _, _ = self.http_requests[-1]
        self.assertIn("/me/mailFolders/inbox/messages", url)
        self.assertIn("%24orderby=receivedDateTime+desc", url)
        self.assertIn("%24skip=5", url)
        self.assertIn("isRead+eq+false", url)

        # Search mode: omits $orderby and $skip, adds ConsistencyLevel: eventual, uses KQL syntax
        self._enqueue_json({"value": []})
        self.toolbox.call_tool(
            "outlook_list_messages",
            {"query": "invoice", "unread_only": True, "has_attachments": True, "skip": 10},
        )
        _, url2, headers2, _ = self.http_requests[-1]
        self.assertIn("invoice+isread%3Ano+hasattachment%3Ayes", url2)
        self.assertNotIn("orderby", url2)
        self.assertNotIn("skip", url2)
        self.assertEqual(headers2.get("ConsistencyLevel"), "eventual")

    def test_mail_draft_send_reply_update_move_delete(self) -> None:
        # Draft
        self._enqueue_json({"id": "d1", "subject": "Draft Hi", "isDraft": True})
        draft = self.toolbox.call_tool(
            "outlook_create_draft",
            {"to": ["bob@example.com"], "subject": "Draft Hi", "body": "Hello Bob"},
        )
        self.assertTrue(draft["created"])
        self.assertEqual(draft["draft"]["id"], "d1")

        # Send draft
        self._enqueue_json(None, status=202)
        sent = self.toolbox.call_tool("outlook_send_mail", {"draft_id": "d1"})
        self.assertEqual(sent["mode"], "draft")
        self.assertTrue(self.http_requests[-1][1].endswith("/me/messages/d1/send"))

        # Reply creates draft by default
        self._enqueue_json({"id": "r1", "subject": "Re: Hi", "isDraft": True})
        rep = self.toolbox.call_tool("outlook_reply_message", {"message_id": "m1", "comment": "Sounds good!"})
        self.assertTrue(rep["created_draft"])
        self.assertTrue(self.http_requests[-1][1].endswith("/me/messages/m1/createReply"))

        # Update flags/read
        self._enqueue_json({"id": "m1", "isRead": True, "flag": {"flagStatus": "flagged"}})
        upd = self.toolbox.call_tool("outlook_update_message", {"message_id": "m1", "is_read": True, "flag_status": "flagged"})
        self.assertTrue(upd["updated"])
        self.assertEqual(self.http_requests[-1][3]["flag"], {"flagStatus": "flagged"})

        # Move
        self._enqueue_json({"id": "m1-moved", "subject": "Moved"})
        mv = self.toolbox.call_tool("outlook_move_message", {"message_id": "m1", "destination_folder": "archive"})
        self.assertTrue(mv["moved"])

        # Delete
        self._enqueue_json(None, status=204)
        dl = self.toolbox.call_tool("outlook_delete_message", {"message_id": "m1"})
        self.assertTrue(dl["deleted"])

    def test_calendar_and_contacts_tools(self) -> None:
        # List events via calendarView
        self._enqueue_json(
            {
                "value": [
                    {
                        "id": "e1",
                        "subject": "Weekly Sync",
                        "start": {"dateTime": "2026-12-29T10:00:00", "timeZone": "Asia/Shanghai"},
                        "end": {"dateTime": "2026-12-29T10:30:00", "timeZone": "Asia/Shanghai"},
                    }
                ]
            }
        )
        ev_res = self.toolbox.call_tool(
            "outlook_list_events",
            {
                "start_datetime": "2026-12-29T00:00:00+08:00",
                "end_datetime": "2026-12-29T23:59:59+08:00",
                "timezone": "Asia/Shanghai",
            },
        )
        self.assertEqual(ev_res["count"], 1)
        self.assertIn("/me/calendarView", self.http_requests[-1][1])
        self.assertEqual(self.http_requests[-1][2]["Prefer"], 'outlook.timezone="Asia/Shanghai"')

        # Create event
        self._enqueue_json({"id": "e2", "subject": "Design Review"})
        created = self.toolbox.call_tool(
            "outlook_create_event",
            {
                "subject": "Design Review",
                "start_datetime": "2026-12-30T14:00:00",
                "end_datetime": "2026-12-30T15:00:00",
                "timezone": "Asia/Shanghai",
                "attendees": ["alice@example.com"],
                "is_online_meeting": True,
            },
        )
        self.assertTrue(created["created"])
        self.assertEqual(self.http_requests[-1][3]["attendees"][0]["emailAddress"]["address"], "alice@example.com")

        # Cancel event with comment
        self._enqueue_json(None, status=202)
        cancelled = self.toolbox.call_tool("outlook_cancel_event", {"event_id": "e2", "comment": "Rescheduling"})
        self.assertTrue(cancelled["cancelled"])
        self.assertTrue(self.http_requests[-1][1].endswith("/me/events/e2/cancel"))

        # Invalid timezone header injection is rejected
        with self.assertRaises(ValueError):
            self.toolbox.call_tool("outlook_list_events", {"timezone": 'UTC"\r\nX-Injected: 1'})

        # Contacts search
        self._enqueue_json(
            {
                "value": [
                    {
                        "id": "c1",
                        "displayName": "Grace Hopper",
                        "emailAddresses": [{"name": "Grace", "address": "grace@example.com"}],
                    }
                ]
            }
        )
        contacts = self.toolbox.call_tool("outlook_list_contacts", {"query": "Grace"})
        self.assertEqual(contacts["count"], 1)
        self.assertEqual(contacts["contacts"][0]["displayName"], "Grace Hopper")

    def test_graph_api_error_parsing(self) -> None:
        self._enqueue_json(
            {"error": {"code": "ErrorItemNotFound", "message": "Message does not exist"}},
            status=404,
            headers={"request-id": "req-999"},
        )
        with self.assertRaises(GraphAPIError) as ctx:
            self.toolbox.call_tool("outlook_get_message", {"message_id": "missing"})
        self.assertEqual(ctx.exception.status_code, 404)
        self.assertEqual(ctx.exception.code, "ErrorItemNotFound")
        self.assertEqual(ctx.exception.request_id, "req-999")


class StdioMCPIntegrationTests(unittest.TestCase):
    def test_subprocess_mcp_stdio_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            env = os.environ.copy()
            env["PLUGIN_DATA"] = tmpdir
            env.pop("OUTLOOK_CLIENT_ID", None)

            requests = [
                {
                    "jsonrpc": "2.0",
                    "id": 1,
                    "method": "initialize",
                    "params": {
                        "protocolVersion": "2025-03-26",
                        "capabilities": {},
                        "clientInfo": {"name": "test-client", "version": "1.0.0"},
                    },
                },
                {"jsonrpc": "2.0", "method": "notifications/initialized"},
                {"jsonrpc": "2.0", "id": 2, "method": "ping"},
                {"jsonrpc": "2.0", "id": 3, "method": "tools/list"},
                {
                    "jsonrpc": "2.0",
                    "id": 4,
                    "method": "tools/call",
                    "params": {
                        "name": "outlook_configure",
                        "arguments": {"client_id": "demo-client-id", "tenant_id": "common"},
                    },
                },
                {
                    "jsonrpc": "2.0",
                    "id": 5,
                    "method": "tools/call",
                    "params": {"name": "outlook_auth_status", "arguments": {"fetch_profile": False}},
                },
                {
                    "jsonrpc": "2.0",
                    "id": 6,
                    "method": "tools/call",
                    "params": {"name": "outlook_list_messages", "arguments": {}},
                },
            ]
            stdin_payload = "\n".join(json.dumps(r) for r in requests) + "\n"
            proc = subprocess.run(
                [sys.executable, str(PLUGIN_ROOT / "server" / "outlook_mcp_server.py")],
                input=stdin_payload,
                text=True,
                capture_output=True,
                env=env,
                timeout=15,
                check=True,
            )
            self.assertEqual(proc.stderr, "")
            lines = [line for line in proc.stdout.splitlines() if line.strip()]
            # 6 responses (notification produces no response)
            self.assertEqual(len(lines), 6)
            responses = [json.loads(line) for line in lines]

            # 1: initialize
            self.assertEqual(responses[0]["id"], 1)
            self.assertEqual(responses[0]["result"]["protocolVersion"], "2025-03-26")
            self.assertEqual(responses[0]["result"]["serverInfo"]["name"], "outlook-graph")

            # 2: ping
            self.assertEqual(responses[1]["result"], {})

            # 3: tools/list
            tools = responses[2]["result"]["tools"]
            self.assertEqual(len(tools), 20)
            names = [t["name"] for t in tools]
            self.assertEqual(len(names), len(set(names)))
            self.assertTrue(all(n.startswith("outlook_") for n in names))

            # 4: configure
            cfg_res = json.loads(responses[3]["result"]["content"][0]["text"])
            self.assertFalse(responses[3]["result"]["isError"])
            self.assertTrue(cfg_res["configured"])

            # 5: auth status
            st_res = json.loads(responses[4]["result"]["content"][0]["text"])
            self.assertTrue(st_res["configured"])
            self.assertFalse(st_res["authenticated"])

            # 6: unauthenticated call returns isError=True cleanly
            self.assertTrue(responses[5]["result"]["isError"])
            err_res = json.loads(responses[5]["result"]["content"][0]["text"])
            self.assertEqual(err_res["error"], "AuthRequiredError")


class PluginBundleValidationTests(unittest.TestCase):
    def test_plugin_manifest_and_structure(self) -> None:
        manifest_path = PLUGIN_ROOT / "plugin.json"
        self.assertTrue(manifest_path.exists())
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))

        allowed_fields = {
            "name",
            "displayName",
            "version",
            "description",
            "logo",
            "suggestedPrompts",
            "author",
            "homepage",
            "repository",
            "disabled",
        }
        self.assertTrue(set(manifest.keys()).issubset(allowed_fields))
        self.assertEqual(manifest["name"], "outlook")
        self.assertEqual(len(manifest["suggestedPrompts"]), 3)
        self.assertTrue((PLUGIN_ROOT / manifest["logo"]).exists())

        mcp_cfg = json.loads((PLUGIN_ROOT / "mcp_config.json").read_text(encoding="utf-8"))
        self.assertIn("outlook-graph", mcp_cfg["mcpServers"])
        server_cfg = mcp_cfg["mcpServers"]["outlook-graph"]
        self.assertIn("${PLUGIN_ROOT}/server/outlook_mcp_server.py", server_cfg["args"])
        env_cfg = server_cfg.get("env") or {}
        self.assertNotIn("PLUGIN_ROOT", env_cfg)
        self.assertNotIn("PLUGIN_DATA", env_cfg)

        skill_md = (PLUGIN_ROOT / "skills" / "outlook" / "SKILL.md").read_text(encoding="utf-8")
        self.assertTrue(skill_md.startswith("---\n"))
        self.assertIn("name: outlook", skill_md)
        self.assertTrue((PLUGIN_ROOT / "skills" / "outlook" / "references" / "azure-setup.md").exists())

        rules_md = (PLUGIN_ROOT / "rules" / "AGENTS.md").read_text(encoding="utf-8")
        self.assertFalse(rules_md.startswith("---"))

    def test_server_direct_tool_count(self) -> None:
        server = OutlookMCPServer()
        resp = server.handle_message({"jsonrpc": "2.0", "id": 99, "method": "tools/list"})
        assert resp is not None
        self.assertEqual(len(resp["result"]["tools"]), len(TOOL_DEFINITIONS))


if __name__ == "__main__":
    unittest.main()
