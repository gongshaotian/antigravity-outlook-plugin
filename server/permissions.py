"""Fine-grained permission presets, OAuth scope derivation, and MCP tool gating."""

from __future__ import annotations

import re
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

ALL_PERMISSIONS: Tuple[str, ...] = (
    "mail_read",
    "mail_draft",
    "mail_organize",
    "mail_delete",
    "mail_send",
    "calendar_read",
    "calendar_write",
    "contacts_read",
)
_ALL_PERMISSIONS_SET = set(ALL_PERMISSIONS)

PERMISSION_PRESETS: Dict[str, Tuple[str, ...]] = {
    "full": ALL_PERMISSIONS,
    "safe_draft": ("mail_read", "mail_draft", "calendar_read"),
    "read_only": ("mail_read", "calendar_read"),
}
DEFAULT_PRESET = "full"

_AUTH_AND_CONFIG_TOOLS = {
    "outlook_configure",
    "outlook_auth_status",
    "outlook_auth_start",
    "outlook_auth_complete",
    "outlook_auth_logout",
    "outlook_set_permissions",
}

_STATIC_TOOL_PERMISSIONS: Dict[str, str] = {
    "outlook_list_folders": "mail_read",
    "outlook_create_folder": "mail_organize",
    "outlook_list_messages": "mail_read",
    "outlook_get_message": "mail_read",
    "outlook_create_draft": "mail_draft",
    "outlook_send_mail": "mail_send",
    "outlook_update_message": "mail_organize",
    "outlook_delete_message": "mail_delete",
    "outlook_list_events": "calendar_read",
    "outlook_create_event": "calendar_write",
    "outlook_update_event": "calendar_write",
    "outlook_cancel_event": "calendar_write",
    "outlook_list_contacts": "contacts_read",
    "outlook_get_contact": "contacts_read",
}


class PermissionDeniedError(RuntimeError):
    """Raised when an MCP tool call or permission change is blocked by active permission policy."""


def normalize_permission_list(items: Iterable[str]) -> List[str]:
    """Validate, deduplicate, and return permissions in canonical order."""
    seen = set()
    for raw in items:
        if not isinstance(raw, str):
            raise ValueError(f"Permission name must be a string, got {type(raw).__name__}.")
        name = raw.strip().lower()
        if not name:
            continue
        if name not in _ALL_PERMISSIONS_SET:
            allowed = ", ".join(ALL_PERMISSIONS)
            raise ValueError(f"Unknown permission {raw!r}. Valid permissions: {allowed}.")
        seen.add(name)
    return [perm for perm in ALL_PERMISSIONS if perm in seen]


def parse_permissions_spec(raw: str) -> List[str]:
    """Parse an env-var or string permission specification (preset name or comma/space list)."""
    cleaned = (raw or "").strip().lower()
    if not cleaned:
        return list(PERMISSION_PRESETS[DEFAULT_PRESET])
    if cleaned in PERMISSION_PRESETS:
        return list(PERMISSION_PRESETS[cleaned])
    tokens = [tok for tok in re.split(r"[\s,;]+", cleaned) if tok]
    if not tokens:
        raise ValueError("Permission specification cannot be empty.")
    return normalize_permission_list(tokens)


def resolve_updated_permissions(
    current: Sequence[str],
    preset: Optional[str] = None,
    permissions: Optional[Iterable[str]] = None,
    enable: Optional[Iterable[str]] = None,
    disable: Optional[Iterable[str]] = None,
) -> List[str]:
    """Compute the new permission list from preset, explicit list, and/or enable/disable deltas."""
    if preset is not None and permissions is not None:
        raise ValueError("Specify either `preset` or `permissions`, not both together.")

    if preset is not None:
        if not isinstance(preset, str):
            raise ValueError("`preset` must be a string.")
        preset_key = preset.strip().lower()
        if preset_key not in PERMISSION_PRESETS:
            valid = ", ".join(PERMISSION_PRESETS.keys())
            raise ValueError(f"Unknown permission preset {preset!r}. Valid presets: {valid}.")
        active = set(PERMISSION_PRESETS[preset_key])
    elif permissions is not None:
        if isinstance(permissions, str):
            active = set(parse_permissions_spec(permissions))
        else:
            active = set(normalize_permission_list(permissions))
    else:
        active = set(normalize_permission_list(current))

    if enable is not None:
        if isinstance(enable, str):
            to_enable = parse_permissions_spec(enable)
        else:
            to_enable = normalize_permission_list(enable)
        active.update(to_enable)

    if disable is not None:
        if isinstance(disable, str):
            to_disable = parse_permissions_spec(disable)
        else:
            to_disable = normalize_permission_list(disable)
        active.difference_update(to_disable)

    return [perm for perm in ALL_PERMISSIONS if perm in active]


def detect_preset(enabled: Iterable[str]) -> str:
    """Return matching preset name ('full', 'safe_draft', 'read_only') or 'custom'."""
    canonical = tuple(normalize_permission_list(enabled))
    for name, preset_perms in PERMISSION_PRESETS.items():
        if canonical == preset_perms:
            return name
    return "custom"


def scopes_for_permissions(enabled: Iterable[str]) -> List[str]:
    """Derive minimal Microsoft Graph delegated OAuth scopes for the enabled permissions."""
    perms = set(normalize_permission_list(enabled))
    scopes: List[str] = ["offline_access", "User.Read"]

    if perms & {"mail_draft", "mail_organize", "mail_delete"}:
        scopes.append("Mail.ReadWrite")
    elif "mail_read" in perms:
        scopes.append("Mail.Read")

    if "mail_send" in perms:
        scopes.append("Mail.Send")

    if "calendar_write" in perms:
        scopes.append("Calendars.ReadWrite")
    elif "calendar_read" in perms:
        scopes.append("Calendars.Read")

    if "contacts_read" in perms:
        scopes.append("Contacts.Read")

    return scopes


def _normalize_scope_name(scope: str) -> str:
    cleaned = scope.strip()
    lower = cleaned.lower()
    prefix = "https://graph.microsoft.com/"
    if lower.startswith(prefix):
        return lower[len(prefix) :]
    return lower


def missing_scopes_for_permissions(
    enabled: Iterable[str],
    granted_scopes: Iterable[str],
) -> List[str]:
    """Return Microsoft Graph scopes required by `enabled` that are absent from `granted_scopes`."""
    granted = {_normalize_scope_name(s) for s in granted_scopes if isinstance(s, str) and s.strip()}
    required = [
        scope
        for scope in scopes_for_permissions(enabled)
        if scope.lower() not in ("offline_access", "user.read")
    ]
    missing: List[str] = []
    for scope in required:
        norm = _normalize_scope_name(scope)
        if norm in granted:
            continue
        if norm == "mail.read" and "mail.readwrite" in granted:
            continue
        if norm == "calendars.read" and "calendars.readwrite" in granted:
            continue
        missing.append(scope)
    return missing


def required_permission_for_tool(tool_name: str, arguments: Optional[Dict[str, Any]] = None) -> Optional[str]:
    """Return the permission key required to execute `tool_name` with `arguments`, or None."""
    if tool_name in _AUTH_AND_CONFIG_TOOLS:
        return None
    if tool_name in _STATIC_TOOL_PERMISSIONS:
        return _STATIC_TOOL_PERMISSIONS[tool_name]

    args = arguments or {}
    if tool_name == "outlook_reply_message":
        create_draft = bool(args.get("create_draft", True))
        return "mail_draft" if create_draft else "mail_send"

    if tool_name == "outlook_move_message":
        dest = args.get("destination_folder")
        if isinstance(dest, str) and dest.strip().lower() == "deleteditems":
            return "mail_delete"
        return "mail_organize"

    return None
