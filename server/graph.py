"""Microsoft Graph v1.0 HTTP client with token refresh and rate-limit handling."""

from __future__ import annotations

import json
import time
from typing import Any, Callable, Dict, Optional, Set, Tuple
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode, urlparse
from urllib.request import HTTPRedirectHandler, Request, build_opener

from . import __version__
from .auth import OutlookAuthManager

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
ALLOWED_GRAPH_HOSTS = {"graph.microsoft.com"}
MAX_RETRY_WAIT_SECONDS = 10
MAX_GRAPH_RESPONSE_BYTES = 10 * 1024 * 1024  # 10 MiB


class GraphAPIError(RuntimeError):
    """Raised when Microsoft Graph returns an error response."""

    def __init__(
        self,
        status_code: int,
        code: str,
        message: str,
        request_id: Optional[str] = None,
    ) -> None:
        self.status_code = status_code
        self.code = code
        self.message = message
        self.request_id = request_id
        detail = f"Microsoft Graph API error ({status_code} {code}): {message}"
        if request_id:
            detail += f" [request-id: {request_id}]"
        super().__init__(detail)


class _SafeGraphRedirectHandler(HTTPRedirectHandler):
    """Prevent Bearer tokens from being forwarded to untrusted hosts on HTTP redirects."""

    def redirect_request(self, req, fp, code, msg, headers, newurl):  # type: ignore[override]
        parsed = urlparse(newurl)
        if parsed.scheme != "https" or parsed.hostname not in ALLOWED_GRAPH_HOSTS:
            raise GraphAPIError(
                code,
                "UntrustedRedirect",
                "Refused redirect away from Microsoft Graph host.",
            )
        return super().redirect_request(req, fp, code, msg, headers, newurl)


_GRAPH_OPENER = build_opener(_SafeGraphRedirectHandler)


def _default_http_call(
    method: str,
    url: str,
    headers: Dict[str, str],
    body_bytes: Optional[bytes],
    timeout: int = 30,
) -> Tuple[int, Dict[str, str], bytes]:
    req = Request(url, data=body_bytes, headers=headers, method=method)
    try:
        with _GRAPH_OPENER.open(req, timeout=timeout) as resp:
            resp_headers = {k.lower(): v for k, v in resp.headers.items()}
            raw = resp.read(MAX_GRAPH_RESPONSE_BYTES + 1)
            if len(raw) > MAX_GRAPH_RESPONSE_BYTES:
                raise GraphAPIError(
                    resp.status,
                    "ResponseTooLarge",
                    "Microsoft Graph response exceeded safety size limit.",
                )
            return resp.status, resp_headers, raw
    except HTTPError as exc:
        resp_headers = {k.lower(): v for k, v in exc.headers.items()}
        return exc.code, resp_headers, exc.read(MAX_GRAPH_RESPONSE_BYTES)
    except URLError as exc:
        raise GraphAPIError(0, "NetworkError", f"Failed to connect to Microsoft Graph: {exc.reason}") from exc


class GraphClient:
    """Thin, zero-dependency Microsoft Graph v1.0 REST client."""

    def __init__(
        self,
        auth_manager: OutlookAuthManager,
        http_call: Optional[
            Callable[[str, str, Dict[str, str], Optional[bytes], int], Tuple[int, Dict[str, str], bytes]]
        ] = None,
        sleep_fn: Callable[[float], None] = time.sleep,
        base_url: str = GRAPH_BASE_URL,
    ) -> None:
        self.auth = auth_manager
        self._http_call = http_call or _default_http_call
        self._sleep = sleep_fn
        self.base_url = base_url.rstrip("/")
        parsed_base = urlparse(self.base_url)
        if parsed_base.scheme != "https" or not parsed_base.hostname:
            raise ValueError("GraphClient base_url must be a valid https:// URL.")
        self._allowed_hosts: Set[str] = set(ALLOWED_GRAPH_HOSTS) | {parsed_base.hostname}

    def _build_url(self, path: str) -> str:
        if path.startswith(("https://", "http://")):
            parsed = urlparse(path)
            if (
                parsed.scheme != "https"
                or parsed.hostname not in self._allowed_hosts
                or parsed.username is not None
                or parsed.password is not None
            ):
                raise ValueError("Refusing to send Microsoft Graph credentials to an untrusted URL.")
            return path
        if not path.startswith("/"):
            path = f"/{path}"
        return f"{self.base_url}{path}"

    def request(
        self,
        method: str,
        path: str,
        params: Optional[Dict[str, Any]] = None,
        body: Optional[Dict[str, Any]] = None,
        extra_headers: Optional[Dict[str, str]] = None,
        timeout: int = 30,
    ) -> Any:
        url = self._build_url(path)
        if params:
            filtered = [(k, str(v)) for k, v in params.items() if v is not None]
            if filtered:
                sep = "&" if "?" in url else "?"
                url = f"{url}{sep}{urlencode(filtered)}"

        body_bytes = json.dumps(body).encode("utf-8") if body is not None else None
        refreshed_once = False
        need_force_refresh = False
        rate_limit_retries = 0

        while True:
            access_token = self.auth.get_valid_access_token(force_refresh=need_force_refresh)
            need_force_refresh = False
            headers = {
                "Authorization": f"Bearer {access_token}",
                "Accept": "application/json",
                "User-Agent": f"antigravity-outlook-mcp/{__version__}",
            }
            if body_bytes is not None:
                headers["Content-Type"] = "application/json"
            if extra_headers:
                headers.update(extra_headers)

            status, resp_headers, raw = self._http_call(method.upper(), url, headers, body_bytes, timeout)

            if status == 401 and not refreshed_once:
                refreshed_once = True
                need_force_refresh = True
                continue

            if status in (429, 503, 504) and rate_limit_retries < 2:
                retry_after_raw = resp_headers.get("retry-after", "2")
                try:
                    wait_sec = min(MAX_RETRY_WAIT_SECONDS, max(1, int(float(retry_after_raw))))
                except ValueError:
                    wait_sec = 2
                rate_limit_retries += 1
                self._sleep(wait_sec)
                continue

            if 200 <= status < 300:
                if not raw:
                    return {}
                try:
                    return json.loads(raw.decode("utf-8"))
                except json.JSONDecodeError:
                    return {"raw": raw.decode("utf-8", errors="replace")}

            code = f"HTTP_{status}"
            message = raw.decode("utf-8", errors="replace") if raw else "Request failed"
            request_id = resp_headers.get("request-id") or resp_headers.get("client-request-id")
            if raw:
                try:
                    err_json = json.loads(raw.decode("utf-8"))
                    err_obj = err_json.get("error") if isinstance(err_json, dict) else None
                    if isinstance(err_obj, dict):
                        code = str(err_obj.get("code") or code)
                        message = str(err_obj.get("message") or message)
                        inner = err_obj.get("innerError") or {}
                        request_id = request_id or inner.get("request-id")
                except json.JSONDecodeError:
                    pass
            raise GraphAPIError(status, code, message, request_id=request_id)
