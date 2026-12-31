"""Microsoft Entra ID OAuth 2.0 authentication manager (Device Code + PKCE)."""

from __future__ import annotations

import base64
import hashlib
import json
import os
import secrets
import socket
import stat
import threading
import time
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from typing import Any, Callable, Dict, Optional, Tuple
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, urlencode, urlparse
from urllib.request import Request, urlopen

# Public OAuth 2.0 client ID for "Antigravity Outlook Plugin" (contains no client secret;
# supports personal Microsoft accounts and multitenant Microsoft 365 via tenant_id="common").
# Users and enterprises can override this via OUTLOOK_CLIENT_ID or `outlook_configure`.
DEFAULT_CLIENT_ID = "a0b570dd-6e87-4c3c-8855-124f44063ce7"
DEFAULT_TENANT_ID = "common"
DEFAULT_REDIRECT_URI = "http://localhost:8765/callback"
DEFAULT_SCOPES = (
    "offline_access User.Read Mail.ReadWrite Mail.Send Calendars.ReadWrite Contacts.Read"
)
AUTHORITY_BASE = "https://login.microsoftonline.com"
TOKEN_REFRESH_BUFFER_SECONDS = 120


class ConfigError(RuntimeError):
    """Raised when Outlook OAuth configuration is missing or invalid."""


class AuthRequiredError(RuntimeError):
    """Raised when the user needs to sign in or re-authenticate."""


class OAuthError(RuntimeError):
    """Raised when the OAuth token/device-code endpoint returns an error."""

    def __init__(self, error: str, description: str, status_code: int = 400) -> None:
        self.error = error
        self.description = description
        self.status_code = status_code
        super().__init__(f"{error}: {description}" if description else error)


def resolve_data_dir(explicit_dir: Optional[UnionPath] = None) -> Path:
    """Resolve persistent storage directory for config and tokens."""
    if explicit_dir:
        return Path(explicit_dir).expanduser().resolve()
    for env_key in ("OUTLOOK_DATA_DIR", "PLUGIN_DATA"):
        raw = (os.environ.get(env_key) or "").strip()
        if raw and not raw.startswith("${"):
            return Path(raw).expanduser().resolve()
    return (Path.home() / ".config" / "antigravity-outlook").resolve()


UnionPath = Any


def _secure_write_json(path: Path, payload: Dict[str, Any]) -> None:
    """Atomically write JSON with restrictive 0600 permissions."""
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        os.chmod(path.parent, 0o700)
    except OSError:
        pass

    tmp_path = path.with_suffix(path.suffix + f".tmp.{os.getpid()}")
    flags = os.O_WRONLY | os.O_CREAT | os.O_TRUNC
    fd = os.open(str(tmp_path), flags, 0o600)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(payload, handle, indent=2, sort_keys=True)
            handle.write("\n")
    except Exception:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        raise

    os.replace(tmp_path, path)
    try:
        os.chmod(path, stat.S_IRUSR | stat.S_IWUSR)
    except OSError:
        pass


def _read_json(path: Path) -> Optional[Dict[str, Any]]:
    if not path.exists():
        return None
    try:
        with path.open("r", encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else None
    except (OSError, json.JSONDecodeError):
        return None


def _default_post_form(url: str, form_data: Dict[str, str], timeout: int = 30) -> Tuple[int, Dict[str, Any]]:
    encoded = urlencode(form_data).encode("utf-8")
    req = Request(
        url,
        data=encoded,
        headers={
            "Content-Type": "application/x-www-form-urlencoded",
            "Accept": "application/json",
            "User-Agent": "antigravity-outlook-mcp/0.1.0",
        },
        method="POST",
    )
    try:
        with urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
            return resp.status, json.loads(raw) if raw else {}
    except HTTPError as exc:
        raw = exc.read().decode("utf-8", errors="replace")
        try:
            parsed = json.loads(raw) if raw else {}
        except json.JSONDecodeError:
            parsed = {"error": f"http_{exc.code}", "error_description": raw or exc.reason}
        return exc.code, parsed
    except URLError as exc:
        raise OAuthError("network_error", f"Failed to reach Microsoft identity endpoint: {exc.reason}", 0) from exc


class _LoopbackCallbackServer:
    """Temporary local HTTP server for capturing OAuth 2.0 PKCE redirects."""

    def __init__(self, host: str, port: int, expected_path: str) -> None:
        self.host = host
        self.port = port
        self.expected_path = expected_path or "/callback"
        self.code: Optional[str] = None
        self.state: Optional[str] = None
        self.error: Optional[str] = None
        self.error_description: Optional[str] = None
        self._event = threading.Event()
        self._server: Optional[HTTPServer] = None
        self._thread: Optional[threading.Thread] = None

    def start(self) -> bool:
        parent = self

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self) -> None:  # noqa: N802
                parsed = urlparse(self.path)
                if parsed.path != parent.expected_path:
                    self.send_response(404)
                    self.end_headers()
                    return
                query = parse_qs(parsed.query)
                parent.code = (query.get("code") or [None])[0]
                parent.state = (query.get("state") or [None])[0]
                parent.error = (query.get("error") or [None])[0]
                parent.error_description = (query.get("error_description") or [None])[0]
                parent._event.set()

                if parent.error:
                    html_body = (
                        "<html><body style='font-family:sans-serif;padding:24px'>"
                        "<h2>Outlook sign-in failed</h2>"
                        "<p>You can close this tab and check Antigravity for details.</p>"
                        "</body></html>"
                    )
                    self.send_response(400)
                else:
                    html_body = (
                        "<html><body style='font-family:sans-serif;padding:24px'>"
                        "<h2>Outlook sign-in complete</h2>"
                        "<p>Authorization received. You can close this tab and return to Antigravity.</p>"
                        "</body></html>"
                    )
                    self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.end_headers()
                self.wfile.write(html_body.encode("utf-8"))

            def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
                return

        try:
            self._server = HTTPServer((self.host, self.port), Handler)
            self._server.timeout = 1.0
        except OSError:
            return False

        def _serve() -> None:
            assert self._server is not None
            deadline = time.time() + 300
            while not self._event.is_set() and time.time() < deadline:
                self._server.handle_request()
            try:
                self._server.server_close()
            except OSError:
                pass

        self._thread = threading.Thread(target=_serve, daemon=True)
        self._thread.start()
        return True

    def wait_for_result(self, timeout: float = 0.0) -> bool:
        return self._event.wait(timeout=max(0.0, timeout))

    def stop(self) -> None:
        self._event.set()
        if self._server is not None:
            try:
                # Wake handle_request if blocked.
                with socket.create_connection((self.host, self.port), timeout=0.2):
                    pass
            except OSError:
                pass


class OutlookAuthManager:
    """Manages OAuth 2.0 configuration, sign-in flows, and token lifecycle."""

    def __init__(
        self,
        data_dir: Optional[UnionPath] = None,
        post_form: Optional[Callable[[str, Dict[str, str], int], Tuple[int, Dict[str, Any]]]] = None,
        now_fn: Callable[[], float] = time.time,
    ) -> None:
        self.data_dir = resolve_data_dir(data_dir)
        self.config_path = self.data_dir / "config.json"
        self.tokens_path = self.data_dir / "tokens.json"
        self.pending_path = self.data_dir / "pending_auth.json"
        self._post_form = post_form or _default_post_form
        self._now = now_fn
        self._pkce_server: Optional[_LoopbackCallbackServer] = None

    def get_config(self) -> Dict[str, str]:
        saved = _read_json(self.config_path) or {}
        client_id = (
            os.environ.get("OUTLOOK_CLIENT_ID") or saved.get("client_id") or DEFAULT_CLIENT_ID
        ).strip()
        tenant_id = (
            os.environ.get("OUTLOOK_TENANT_ID") or saved.get("tenant_id") or DEFAULT_TENANT_ID
        ).strip()
        redirect_uri = (
            os.environ.get("OUTLOOK_REDIRECT_URI") or saved.get("redirect_uri") or DEFAULT_REDIRECT_URI
        ).strip()
        scopes = (os.environ.get("OUTLOOK_SCOPES") or saved.get("scopes") or DEFAULT_SCOPES).strip()
        return {
            "client_id": client_id,
            "tenant_id": tenant_id or DEFAULT_TENANT_ID,
            "redirect_uri": redirect_uri or DEFAULT_REDIRECT_URI,
            "scopes": scopes or DEFAULT_SCOPES,
        }

    def configure(
        self,
        client_id: str,
        tenant_id: Optional[str] = None,
        redirect_uri: Optional[str] = None,
        scopes: Optional[str] = None,
    ) -> Dict[str, Any]:
        cleaned_client_id = (client_id or "").strip()
        if not cleaned_client_id:
            raise ConfigError("client_id must be a non-empty Microsoft Entra ID Application (client) ID.")

        current = _read_json(self.config_path) or {}
        updated = {
            "client_id": cleaned_client_id,
            "tenant_id": (tenant_id or current.get("tenant_id") or DEFAULT_TENANT_ID).strip(),
            "redirect_uri": (redirect_uri or current.get("redirect_uri") or DEFAULT_REDIRECT_URI).strip(),
            "scopes": (scopes or current.get("scopes") or DEFAULT_SCOPES).strip(),
        }
        _secure_write_json(self.config_path, updated)
        return {
            "configured": True,
            "client_id": updated["client_id"],
            "tenant_id": updated["tenant_id"],
            "redirect_uri": updated["redirect_uri"],
            "scopes": updated["scopes"].split(),
            "config_path": str(self.config_path),
        }

    def _require_client_id(self) -> Dict[str, str]:
        cfg = self.get_config()
        if not cfg["client_id"]:
            raise ConfigError(
                "Outlook Client ID is not configured. Call `outlook_configure` with your Microsoft "
                "Entra ID Application (client) ID, or set the OUTLOOK_CLIENT_ID environment variable. "
                "See references/azure-setup.md for a 2-minute setup guide."
            )
        return cfg

    def start_device_code_flow(self) -> Dict[str, Any]:
        cfg = self._require_client_id()
        url = f"{AUTHORITY_BASE}/{cfg['tenant_id']}/oauth2/v2.0/devicecode"
        status, data = self._post_form(
            url,
            {
                "client_id": cfg["client_id"],
                "scope": cfg["scopes"],
            },
            30,
        )
        if status >= 400 or "device_code" not in data:
            raise OAuthError(
                data.get("error", f"http_{status}"),
                data.get("error_description", "Failed to start device code flow."),
                status,
            )

        now = self._now()
        expires_in = int(data.get("expires_in", 900))
        pending = {
            "method": "device_code",
            "tenant_id": cfg["tenant_id"],
            "client_id": cfg["client_id"],
            "scopes": cfg["scopes"],
            "device_code": data["device_code"],
            "user_code": data.get("user_code"),
            "verification_uri": data.get("verification_uri") or data.get("verification_url"),
            "interval": int(data.get("interval", 5)),
            "created_at": now,
            "expires_at": now + expires_in,
        }
        _secure_write_json(self.pending_path, pending)
        return {
            "method": "device_code",
            "status": "pending_user_signin",
            "verification_uri": pending["verification_uri"],
            "user_code": pending["user_code"],
            "expires_in": expires_in,
            "interval": pending["interval"],
            "message": data.get("message")
            or f"Open {pending['verification_uri']} and enter code {pending['user_code']} to sign in.",
        }

    def start_pkce_flow(self, start_local_listener: bool = True) -> Dict[str, Any]:
        cfg = self._require_client_id()
        code_verifier = secrets.token_urlsafe(64)
        digest = hashlib.sha256(code_verifier.encode("ascii")).digest()
        code_challenge = base64.urlsafe_b64encode(digest).rstrip(b"=").decode("ascii")
        state = secrets.token_urlsafe(24)

        listener_started = False
        if start_local_listener:
            if self._pkce_server is not None:
                self._pkce_server.stop()
                self._pkce_server = None
            parsed = urlparse(cfg["redirect_uri"])
            if parsed.scheme == "http" and parsed.hostname in ("localhost", "127.0.0.1") and parsed.port:
                server = _LoopbackCallbackServer(
                    parsed.hostname,
                    parsed.port,
                    parsed.path or "/callback",
                )
                listener_started = server.start()
                if listener_started:
                    self._pkce_server = server

        query = urlencode(
            {
                "client_id": cfg["client_id"],
                "response_type": "code",
                "redirect_uri": cfg["redirect_uri"],
                "response_mode": "query",
                "scope": cfg["scopes"],
                "state": state,
                "code_challenge": code_challenge,
                "code_challenge_method": "S256",
            }
        )
        auth_url = f"{AUTHORITY_BASE}/{cfg['tenant_id']}/oauth2/v2.0/authorize?{query}"
        now = self._now()
        pending = {
            "method": "pkce",
            "tenant_id": cfg["tenant_id"],
            "client_id": cfg["client_id"],
            "redirect_uri": cfg["redirect_uri"],
            "scopes": cfg["scopes"],
            "code_verifier": code_verifier,
            "state": state,
            "created_at": now,
            "expires_at": now + 600,
        }
        _secure_write_json(self.pending_path, pending)
        return {
            "method": "pkce",
            "status": "pending_user_signin",
            "authorization_url": auth_url,
            "redirect_uri": cfg["redirect_uri"],
            "callback_listening": listener_started,
            "message": (
                "Open authorization_url in your browser to sign in. "
                + (
                    "Once redirected to localhost, call `outlook_auth_complete`."
                    if listener_started
                    else "After sign-in, copy the full redirect URL (or the `code` parameter) and pass it to `outlook_auth_complete`."
                )
            ),
        }

    def complete_auth(
        self,
        authorization_code: Optional[str] = None,
        redirect_url: Optional[str] = None,
        wait_seconds: int = 0,
    ) -> Dict[str, Any]:
        pending = _read_json(self.pending_path)
        if not pending:
            raise AuthRequiredError(
                "No pending authentication flow found. Call `outlook_auth_start` first."
            )
        if self._now() >= float(pending.get("expires_at", 0)):
            self._clear_pending()
            raise AuthRequiredError(
                "The pending sign-in flow has expired. Call `outlook_auth_start` to begin a new one."
            )

        method = pending.get("method")
        if method == "device_code":
            return self._complete_device_code(pending, wait_seconds=wait_seconds)
        if method == "pkce":
            return self._complete_pkce(
                pending,
                authorization_code=authorization_code,
                redirect_url=redirect_url,
                wait_seconds=wait_seconds,
            )
        raise AuthRequiredError(f"Unsupported pending auth method: {method!r}")

    def _complete_device_code(self, pending: Dict[str, Any], wait_seconds: int = 0) -> Dict[str, Any]:
        url = f"{AUTHORITY_BASE}/{pending['tenant_id']}/oauth2/v2.0/token"
        interval = max(1, int(pending.get("interval", 5)))
        deadline = self._now() + max(0, min(wait_seconds, 60))

        while True:
            status, data = self._post_form(
                url,
                {
                    "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                    "client_id": pending["client_id"],
                    "device_code": pending["device_code"],
                },
                30,
            )
            if status < 400 and "access_token" in data:
                saved = self._save_token_response(data, pending["tenant_id"], pending["client_id"])
                self._clear_pending()
                return {
                    "authenticated": True,
                    "method": "device_code",
                    "expires_at": saved["expires_at"],
                    "scopes": saved["scope"].split(),
                }

            err = data.get("error", f"http_{status}")
            desc = data.get("error_description", "")
            if err in ("authorization_pending", "slow_down"):
                if err == "slow_down":
                    interval += 5
                if self._now() + interval <= deadline:
                    time.sleep(interval)
                    continue
                return {
                    "authenticated": False,
                    "status": "authorization_pending",
                    "verification_uri": pending.get("verification_uri"),
                    "user_code": pending.get("user_code"),
                    "message": (
                        "Sign-in has not been completed in the browser yet. Ask the user to finish "
                        f"signing in at {pending.get('verification_uri')} with code {pending.get('user_code')}, "
                        "then call `outlook_auth_complete` again."
                    ),
                }

            if err in ("expired_token", "authorization_declined", "bad_verification_code"):
                self._clear_pending()
            raise OAuthError(err, desc, status)

    def _complete_pkce(
        self,
        pending: Dict[str, Any],
        authorization_code: Optional[str] = None,
        redirect_url: Optional[str] = None,
        wait_seconds: int = 0,
    ) -> Dict[str, Any]:
        code = (authorization_code or "").strip() or None
        received_state: Optional[str] = None

        if not code and redirect_url:
            parsed = urlparse(redirect_url.strip())
            params = parse_qs(parsed.query)
            if params.get("error"):
                raise OAuthError(
                    params["error"][0],
                    (params.get("error_description") or [""])[0],
                )
            code = (params.get("code") or [None])[0]
            received_state = (params.get("state") or [None])[0]

        if not code and self._pkce_server is not None:
            if wait_seconds > 0:
                self._pkce_server.wait_for_result(timeout=min(wait_seconds, 60))
            if self._pkce_server.error:
                err = self._pkce_server.error
                desc = self._pkce_server.error_description or ""
                self._pkce_server.stop()
                self._pkce_server = None
                self._clear_pending()
                raise OAuthError(err, desc)
            code = self._pkce_server.code
            received_state = self._pkce_server.state

        if not code:
            return {
                "authenticated": False,
                "status": "authorization_pending",
                "message": (
                    "Authorization code not received yet. Complete sign-in in the browser or pass "
                    "`redirect_url` / `authorization_code` to `outlook_auth_complete`."
                ),
            }

        expected_state = pending.get("state")
        if received_state is not None and expected_state and received_state != expected_state:
            raise OAuthError("state_mismatch", "OAuth state parameter did not match the pending flow.")

        url = f"{AUTHORITY_BASE}/{pending['tenant_id']}/oauth2/v2.0/token"
        status, data = self._post_form(
            url,
            {
                "grant_type": "authorization_code",
                "client_id": pending["client_id"],
                "code": code,
                "redirect_uri": pending["redirect_uri"],
                "code_verifier": pending["code_verifier"],
                "scope": pending["scopes"],
            },
            30,
        )
        if self._pkce_server is not None:
            self._pkce_server.stop()
            self._pkce_server = None

        if status >= 400 or "access_token" not in data:
            raise OAuthError(
                data.get("error", f"http_{status}"),
                data.get("error_description", "Failed to exchange authorization code for tokens."),
                status,
            )

        saved = self._save_token_response(data, pending["tenant_id"], pending["client_id"])
        self._clear_pending()
        return {
            "authenticated": True,
            "method": "pkce",
            "expires_at": saved["expires_at"],
            "scopes": saved["scope"].split(),
        }

    def _save_token_response(
        self,
        data: Dict[str, Any],
        tenant_id: str,
        client_id: str,
        fallback_refresh_token: Optional[str] = None,
    ) -> Dict[str, Any]:
        now = self._now()
        expires_in = int(data.get("expires_in", 3600))
        record = {
            "access_token": data["access_token"],
            "refresh_token": data.get("refresh_token") or fallback_refresh_token or "",
            "token_type": data.get("token_type", "Bearer"),
            "scope": data.get("scope", ""),
            "tenant_id": tenant_id,
            "client_id": client_id,
            "obtained_at": now,
            "expires_at": now + expires_in,
        }
        _secure_write_json(self.tokens_path, record)
        return record

    def _clear_pending(self) -> None:
        try:
            if self.pending_path.exists():
                self.pending_path.unlink()
        except OSError:
            pass

    def get_valid_access_token(self, force_refresh: bool = False) -> str:
        tokens = _read_json(self.tokens_path)
        if not tokens or not tokens.get("access_token"):
            raise AuthRequiredError(
                "Not signed in to Outlook. Call `outlook_auth_start` to sign in."
            )

        expires_at = float(tokens.get("expires_at", 0))
        if not force_refresh and self._now() + TOKEN_REFRESH_BUFFER_SECONDS < expires_at:
            return str(tokens["access_token"])

        refresh_token = tokens.get("refresh_token")
        if not refresh_token:
            raise AuthRequiredError(
                "Outlook access token has expired and no refresh token is available. "
                "Call `outlook_auth_start` to sign in again."
            )

        cfg = self.get_config()
        tenant_id = tokens.get("tenant_id") or cfg["tenant_id"]
        client_id = tokens.get("client_id") or cfg["client_id"]
        if not client_id:
            raise ConfigError("Outlook Client ID is missing; cannot refresh access token.")

        url = f"{AUTHORITY_BASE}/{tenant_id}/oauth2/v2.0/token"
        status, data = self._post_form(
            url,
            {
                "grant_type": "refresh_token",
                "client_id": client_id,
                "refresh_token": refresh_token,
                "scope": cfg["scopes"],
            },
            30,
        )
        if status >= 400 or "access_token" not in data:
            raise AuthRequiredError(
                "Failed to refresh Outlook access token "
                f"({data.get('error', status)}: {data.get('error_description', '')}). "
                "Call `outlook_auth_start` to sign in again."
            )

        saved = self._save_token_response(
            data,
            tenant_id=tenant_id,
            client_id=client_id,
            fallback_refresh_token=refresh_token,
        )
        return str(saved["access_token"])

    def status(self) -> Dict[str, Any]:
        cfg = self.get_config()
        tokens = _read_json(self.tokens_path)
        pending = _read_json(self.pending_path)
        now = self._now()

        token_valid = False
        has_refresh = False
        expires_in = 0
        granted_scopes = []
        if tokens and tokens.get("access_token"):
            expires_at = float(tokens.get("expires_at", 0))
            expires_in = max(0, int(expires_at - now))
            token_valid = expires_in > 0
            has_refresh = bool(tokens.get("refresh_token"))
            granted_scopes = (tokens.get("scope") or "").split()

        pending_info = None
        if pending and now < float(pending.get("expires_at", 0)):
            pending_info = {
                "method": pending.get("method"),
                "verification_uri": pending.get("verification_uri"),
                "user_code": pending.get("user_code"),
                "expires_in": max(0, int(float(pending["expires_at"]) - now)),
            }

        return {
            "configured": bool(cfg["client_id"]),
            "client_id": cfg["client_id"] or None,
            "using_default_client_id": bool(DEFAULT_CLIENT_ID and cfg["client_id"] == DEFAULT_CLIENT_ID),
            "tenant_id": cfg["tenant_id"],
            "redirect_uri": cfg["redirect_uri"],
            "authenticated": token_valid or has_refresh,
            "access_token_active": token_valid,
            "access_token_expires_in_seconds": expires_in,
            "has_refresh_token": has_refresh,
            "granted_scopes": granted_scopes,
            "pending_auth": pending_info,
            "data_dir": str(self.data_dir),
        }

    def logout(self) -> Dict[str, Any]:
        removed = []
        for path in (self.tokens_path, self.pending_path):
            if path.exists():
                path.unlink()
                removed.append(path.name)
        if self._pkce_server is not None:
            self._pkce_server.stop()
            self._pkce_server = None
        return {
            "logged_out": True,
            "removed_files": removed,
        }
