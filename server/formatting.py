"""Formatting, parsing, and sanitization helpers for Microsoft Graph responses."""

from __future__ import annotations

import html
import re
from html.parser import HTMLParser
from typing import Any, Dict, Iterable, List, Optional, Union
from urllib.parse import quote

_BLOCK_TAGS = {
    "address",
    "article",
    "aside",
    "blockquote",
    "br",
    "dd",
    "div",
    "dl",
    "dt",
    "footer",
    "h1",
    "h2",
    "h3",
    "h4",
    "h5",
    "h6",
    "header",
    "hr",
    "li",
    "main",
    "nav",
    "ol",
    "p",
    "pre",
    "section",
    "table",
    "tr",
    "ul",
}
_SKIP_TAGS = {"script", "style", "head", "title", "noscript", "template", "iframe", "object"}
_VOID_TAGS = {
    "area",
    "base",
    "br",
    "col",
    "embed",
    "hr",
    "img",
    "input",
    "link",
    "meta",
    "param",
    "source",
    "track",
    "wbr",
}
_HIDDEN_STYLE_RE = re.compile(
    r"(?:^|;)\s*(?:display\s*:\s*none|visibility\s*:\s*hidden|"
    r"opacity\s*:\s*0(?:\.0+)?|font-size\s*:\s*0(?:px|pt|em|rem|%)?)"
    r"\s*(?:!important\s*)?(?:;|$)",
    re.IGNORECASE,
)
_TIMEZONE_RE = re.compile(r"^[A-Za-z0-9_/+.:() -]{1,80}$")
_EMAIL_RE = re.compile(r"^\s*(?:(?P<name>[^<>]+?)\s*)?<\s*(?P<email>[^<>\s@]+@[^<>\s@]+)\s*>\s*$")
_PLAIN_EMAIL_RE = re.compile(r"^[^\s@<>]+@[^\s@<>]+$")


def _is_hidden_attrs(attrs: List[tuple[str, Optional[str]]]) -> bool:
    for key, val in attrs:
        k = key.lower()
        if k == "hidden":
            return True
        if k == "style" and val and _HIDDEN_STYLE_RE.search(val):
            return True
    return False


class _HTMLToTextParser(HTMLParser):
    """Lightweight stdlib HTML-to-plain-text converter that drops scripts, styles, and hidden elements."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self._chunks: List[str] = []
        self._skip_stack: List[str] = []
        self._link_href: Optional[str] = None
        self._link_text: List[str] = []

    def handle_starttag(self, tag: str, attrs: List[tuple[str, Optional[str]]]) -> None:
        lower = tag.lower()
        if self._skip_stack:
            if lower not in _VOID_TAGS and lower == self._skip_stack[-1]:
                self._skip_stack.append(lower)
            return
        if lower in _SKIP_TAGS or _is_hidden_attrs(attrs):
            if lower not in _VOID_TAGS:
                self._skip_stack.append(lower)
            return
        if lower == "br":
            self._chunks.append("\n")
        elif lower == "li":
            self._chunks.append("\n- ")
        elif lower in _BLOCK_TAGS:
            self._chunks.append("\n")
        elif lower == "a":
            attr_map = dict(attrs)
            href = (attr_map.get("href") or "").strip()
            if href.startswith(("http://", "https://", "mailto:")):
                self._link_href = href
                self._link_text = []

    def handle_startendtag(self, tag: str, attrs: List[tuple[str, Optional[str]]]) -> None:
        lower = tag.lower()
        if self._skip_stack or lower in _SKIP_TAGS or _is_hidden_attrs(attrs):
            return
        if lower == "br":
            self._chunks.append("\n")

    def handle_endtag(self, tag: str) -> None:
        lower = tag.lower()
        if self._skip_stack:
            if lower == self._skip_stack[-1]:
                self._skip_stack.pop()
            return
        if lower == "a" and self._link_href is not None:
            label = "".join(self._link_text).strip()
            href = self._link_href
            if label and label != href and href not in label:
                self._chunks.append(f"{label} ({href})")
            elif label:
                self._chunks.append(label)
            else:
                self._chunks.append(href)
            self._link_href = None
            self._link_text = []
        elif lower in _BLOCK_TAGS:
            self._chunks.append("\n")

    def handle_data(self, data: str) -> None:
        if self._skip_stack:
            return
        if self._link_href is not None:
            self._link_text.append(data)
        else:
            self._chunks.append(data)

    def get_text(self) -> str:
        text = html.unescape("".join(self._chunks))
        text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\xa0", " ")
        lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.split("\n")]
        collapsed: List[str] = []
        blank_run = 0
        for line in lines:
            if not line:
                blank_run += 1
                if blank_run <= 1 and collapsed:
                    collapsed.append("")
            else:
                blank_run = 0
                collapsed.append(line)
        return "\n".join(collapsed).strip()


def html_to_text(raw_html: str) -> str:
    """Convert HTML email/event body into readable plain text."""
    if not raw_html:
        return ""
    parser = _HTMLToTextParser()
    parser.feed(raw_html)
    parser.close()
    return parser.get_text()


def text_to_html_fragment(text: str) -> str:
    """Convert plain text into an HTML fragment with escaped entities and <br> line breaks."""
    if not text:
        return ""
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    return html.escape(normalized, quote=False).replace("\n", "<br>\n")


def validate_graph_id(value: str, label: str = "id") -> str:
    """Validate and URL-encode a Microsoft Graph resource identifier."""
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{label} must be a non-empty string.")
    cleaned = value.strip()
    if "/" in cleaned or "\\" in cleaned or ".." in cleaned or "?" in cleaned or "#" in cleaned:
        raise ValueError(f"{label} contains invalid path characters.")
    return quote(cleaned, safe="")


def validate_timezone(value: str) -> str:
    """Validate an IANA or Windows timezone identifier for safe HTTP header use."""
    if not isinstance(value, str) or not value.strip():
        raise ValueError("timezone must be a non-empty string.")
    cleaned = value.strip()
    if not _TIMEZONE_RE.match(cleaned):
        raise ValueError(f"Invalid timezone value: {cleaned!r}")
    return cleaned


def escape_odata_string(value: str) -> str:
    """Escape single quotes for OData $filter string literals."""
    return value.replace("'", "''")


def escape_search_query(value: str) -> str:
    """Wrap a search query in double quotes for Microsoft Graph $search."""
    cleaned = value.replace("\r", " ").replace("\n", " ").replace("\\", "\\\\").replace('"', '\\"').strip()
    return f'"{cleaned}"'


def format_email_address(entry: Optional[Dict[str, Any]]) -> str:
    """Format a Graph emailAddress or recipient object as 'Name <email>'."""
    if not entry:
        return ""
    addr_obj = entry.get("emailAddress", entry)
    name = (addr_obj.get("name") or "").strip()
    address = (addr_obj.get("address") or "").strip()
    if name and address and name.lower() != address.lower():
        return f"{name} <{address}>"
    return address or name


def parse_recipients(
    recipients: Optional[Union[str, Iterable[Union[str, Dict[str, Any]]]]],
) -> List[Dict[str, Dict[str, str]]]:
    """Parse strings or dicts into Microsoft Graph recipient objects."""
    if recipients is None:
        return []
    raw_items: List[Union[str, Dict[str, Any]]]
    if isinstance(recipients, str):
        raw_items = [item.strip() for item in re.split(r"[;,]", recipients) if item.strip()]
    else:
        raw_items = list(recipients)

    parsed: List[Dict[str, Dict[str, str]]] = []
    for item in raw_items:
        if isinstance(item, dict):
            email = (item.get("address") or item.get("email") or "").strip()
            name = (item.get("name") or "").strip()
            if not email or not _PLAIN_EMAIL_RE.match(email):
                raise ValueError(f"Invalid recipient email address: {item!r}")
            addr: Dict[str, str] = {"address": email}
            if name:
                addr["name"] = name
            parsed.append({"emailAddress": addr})
            continue

        if not isinstance(item, str):
            raise ValueError(f"Unsupported recipient value: {item!r}")
        text = item.strip()
        if not text:
            continue
        match = _EMAIL_RE.match(text)
        if match:
            addr = {"address": match.group("email").strip()}
            name = (match.group("name") or "").strip().strip('"')
            if name:
                addr["name"] = name
            parsed.append({"emailAddress": addr})
        elif _PLAIN_EMAIL_RE.match(text):
            parsed.append({"emailAddress": {"address": text}})
        else:
            raise ValueError(f"Invalid recipient email address: {text!r}")

    return parsed


def format_message_summary(msg: Dict[str, Any]) -> Dict[str, Any]:
    """Return a concise, agent-friendly summary of a Graph message."""
    flag = msg.get("flag") or {}
    return {
        "id": msg.get("id"),
        "subject": msg.get("subject") or "(No subject)",
        "from": format_email_address(msg.get("from")),
        "to": [format_email_address(r) for r in msg.get("toRecipients") or []],
        "receivedDateTime": msg.get("receivedDateTime"),
        "sentDateTime": msg.get("sentDateTime"),
        "isRead": msg.get("isRead"),
        "isDraft": msg.get("isDraft"),
        "hasAttachments": msg.get("hasAttachments"),
        "importance": msg.get("importance"),
        "flagStatus": flag.get("flagStatus"),
        "categories": msg.get("categories") or [],
        "conversationId": msg.get("conversationId"),
        "bodyPreview": msg.get("bodyPreview") or "",
    }


def format_message_detail(
    msg: Dict[str, Any],
    include_html: bool = False,
    max_body_chars: int = 20000,
) -> Dict[str, Any]:
    """Return full details of a Graph message with clean plain-text body."""
    body_obj = msg.get("body") or {}
    content_type = (body_obj.get("contentType") or "text").lower()
    raw_content = body_obj.get("content") or ""
    plain_text = html_to_text(raw_content) if content_type == "html" else raw_content.strip()

    truncated = False
    if max_body_chars > 0 and len(plain_text) > max_body_chars:
        plain_text = plain_text[:max_body_chars] + "\n...[truncated]"
        truncated = True

    attachments = [
        {
            "id": att.get("id"),
            "name": att.get("name"),
            "contentType": att.get("contentType"),
            "size": att.get("size"),
            "isInline": att.get("isInline"),
        }
        for att in msg.get("attachments") or []
    ]

    result = format_message_summary(msg)
    result.update(
        {
            "cc": [format_email_address(r) for r in msg.get("ccRecipients") or []],
            "bcc": [format_email_address(r) for r in msg.get("bccRecipients") or []],
            "replyTo": [format_email_address(r) for r in msg.get("replyTo") or []],
            "bodyContentType": content_type,
            "bodyText": plain_text,
            "bodyTruncated": truncated,
            "attachments": attachments,
            "webLink": msg.get("webLink"),
        }
    )
    if include_html and content_type == "html":
        result["bodyHtml"] = raw_content[:max_body_chars] if max_body_chars > 0 else raw_content
    return result


def format_event(
    event: Dict[str, Any],
    include_body: bool = False,
    max_body_chars: int = 20000,
) -> Dict[str, Any]:
    """Return a clean summary/detail representation of a Graph calendar event."""
    location = event.get("location") or {}
    online_meeting = event.get("onlineMeeting") or {}
    attendees = []
    for att in event.get("attendees") or []:
        status = att.get("status") or {}
        attendees.append(
            {
                "attendee": format_email_address(att),
                "type": att.get("type"),
                "response": status.get("response"),
            }
        )

    result: Dict[str, Any] = {
        "id": event.get("id"),
        "subject": event.get("subject") or "(No title)",
        "start": event.get("start"),
        "end": event.get("end"),
        "isAllDay": event.get("isAllDay"),
        "isCancelled": event.get("isCancelled"),
        "showAs": event.get("showAs"),
        "location": location.get("displayName") or "",
        "organizer": format_email_address(event.get("organizer")),
        "attendees": attendees,
        "isOnlineMeeting": event.get("isOnlineMeeting"),
        "onlineMeetingUrl": online_meeting.get("joinUrl") or event.get("onlineMeetingUrl"),
        "webLink": event.get("webLink"),
        "bodyPreview": event.get("bodyPreview") or "",
    }
    if include_body:
        body_obj = event.get("body") or {}
        content_type = (body_obj.get("contentType") or "text").lower()
        raw_content = body_obj.get("content") or ""
        plain_text = html_to_text(raw_content) if content_type == "html" else raw_content.strip()
        truncated = False
        if max_body_chars > 0 and len(plain_text) > max_body_chars:
            plain_text = plain_text[:max_body_chars] + "\n...[truncated]"
            truncated = True
        result["bodyText"] = plain_text
        result["bodyTruncated"] = truncated
    return result


def format_contact(contact: Dict[str, Any]) -> Dict[str, Any]:
    """Return a clean representation of a Graph contact."""
    return {
        "id": contact.get("id"),
        "displayName": contact.get("displayName") or "",
        "givenName": contact.get("givenName") or "",
        "surname": contact.get("surname") or "",
        "emailAddresses": [
            format_email_address(addr) for addr in contact.get("emailAddresses") or []
        ],
        "mobilePhone": contact.get("mobilePhone") or "",
        "businessPhones": contact.get("businessPhones") or [],
        "homePhones": contact.get("homePhones") or [],
        "companyName": contact.get("companyName") or "",
        "jobTitle": contact.get("jobTitle") or "",
        "department": contact.get("department") or "",
        "officeLocation": contact.get("officeLocation") or "",
        "personalNotes": contact.get("personalNotes") or "",
    }
