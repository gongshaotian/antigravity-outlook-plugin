"""MCP tool schemas and Microsoft Graph handlers for the Outlook plugin."""

from __future__ import annotations

from typing import Any, Dict, List, Optional

from .auth import OutlookAuthManager
from .formatting import (
    escape_odata_string,
    escape_search_query,
    format_contact,
    format_event,
    format_message_detail,
    format_message_summary,
    parse_recipients,
    text_to_html_fragment,
    validate_graph_id,
    validate_timezone,
)
from .graph import GraphAPIError, GraphClient
from .permissions import (
    ALL_PERMISSIONS,
    PERMISSION_PRESETS,
    PermissionDeniedError,
    required_permission_for_tool,
)

MESSAGE_LIST_SELECT = (
    "id,subject,from,toRecipients,receivedDateTime,sentDateTime,"
    "isRead,isDraft,hasAttachments,importance,flag,categories,conversationId,bodyPreview"
)
EVENT_SELECT = (
    "id,subject,start,end,isAllDay,isCancelled,showAs,location,organizer,"
    "attendees,isOnlineMeeting,onlineMeeting,onlineMeetingUrl,webLink,bodyPreview,body"
)
CONTACT_SELECT = (
    "id,displayName,givenName,surname,emailAddresses,mobilePhone,"
    "businessPhones,homePhones,companyName,jobTitle,department,officeLocation,personalNotes"
)


TOOL_DEFINITIONS: List[Dict[str, Any]] = [
    # --- Authentication & Configuration ---
    {
        "name": "outlook_configure",
        "description": (
            "Save Microsoft Entra ID OAuth 2.0 app settings (client_id and optional tenant_id / redirect_uri) "
            "for Outlook.com and Microsoft 365 access. Use tenant_id='common' (default) to support both "
            "personal Outlook.com/Hotmail accounts and work/school Microsoft 365 accounts. "
            "Always confirm with the user before overriding OAuth configuration."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "client_id": {
                    "type": "string",
                    "description": "Application (client) ID from Microsoft Entra ID app registration.",
                },
                "tenant_id": {
                    "type": "string",
                    "description": "Tenant ID: 'common' (default), 'consumers' (personal only), 'organizations' (work/school only), or a specific tenant UUID.",
                },
                "redirect_uri": {
                    "type": "string",
                    "description": "Optional loopback redirect URI for PKCE flow (default: http://localhost:8765/callback).",
                },
            },
            "required": ["client_id"],
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    {
        "name": "outlook_set_permissions",
        "description": (
            "Configure MCP-level Outlook capability switches and minimal OAuth scopes using a preset "
            "('full', 'safe_draft', 'read_only') or fine-grained toggles (mail_read, mail_draft, "
            "mail_organize, mail_delete, mail_send, calendar_read, calendar_write, contacts_read). "
            "Disabling permissions takes effect immediately at the MCP server layer without re-login; "
            "enabling capabilities whose Microsoft scopes are not yet granted will report reauth_required=true. "
            "Always confirm with the user before enabling additional permissions."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "preset": {
                    "type": "string",
                    "enum": list(PERMISSION_PRESETS.keys()),
                    "description": (
                        "Permission preset: 'full' (all mail/calendar/contacts), "
                        "'safe_draft' (mail_read, mail_draft, calendar_read; blocks send/delete/contacts/calendar writes), "
                        "or 'read_only' (mail_read, calendar_read only)."
                    ),
                },
                "permissions": {
                    "type": "array",
                    "items": {"type": "string", "enum": list(ALL_PERMISSIONS)},
                    "description": "Explicit full list of permissions to enable (replaces current set; cannot be combined with preset).",
                },
                "enable": {
                    "type": "array",
                    "items": {"type": "string", "enum": list(ALL_PERMISSIONS)},
                    "description": "Permissions to turn ON incrementally.",
                },
                "disable": {
                    "type": "array",
                    "items": {"type": "string", "enum": list(ALL_PERMISSIONS)},
                    "description": "Permissions to turn OFF incrementally (enforced immediately by the MCP server).",
                },
            },
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    {
        "name": "outlook_auth_status",
        "description": (
            "Check Outlook plugin configuration, active permission preset/switches, OAuth sign-in state, "
            "token expiry, granted scopes, and (when signed in) the signed-in Microsoft account profile."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "fetch_profile": {
                    "type": "boolean",
                    "description": "When true (default) and authenticated, fetch /me profile info from Microsoft Graph.",
                }
            },
        },
        "annotations": {
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_auth_start",
        "description": (
            "Start OAuth 2.0 sign-in for Outlook.com or Microsoft 365 requesting only the minimal scopes "
            "needed for active permissions. Optionally pass `preset` ('full', 'safe_draft', 'read_only') "
            "or `permissions` to configure the permission level before starting sign-in. Defaults to "
            "'device_code' flow; also supports 'pkce'."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "method": {
                    "type": "string",
                    "enum": ["device_code", "pkce"],
                    "description": "Authentication method: 'device_code' (recommended default) or 'pkce'.",
                },
                "preset": {
                    "type": "string",
                    "enum": list(PERMISSION_PRESETS.keys()),
                    "description": "Optional permission preset ('full', 'safe_draft', 'read_only') to apply before sign-in.",
                },
                "permissions": {
                    "type": "array",
                    "items": {"type": "string", "enum": list(ALL_PERMISSIONS)},
                    "description": "Optional explicit list of permissions to apply before sign-in.",
                },
            },
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_auth_complete",
        "description": (
            "Complete a pending Outlook OAuth sign-in started by outlook_auth_start and store OAuth tokens "
            "securely on disk (0600 permissions)."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "wait_seconds": {
                    "type": "integer",
                    "minimum": 0,
                    "maximum": 60,
                    "description": "Optional seconds to wait/poll for browser sign-in completion (0-60, default 0).",
                },
                "redirect_url": {
                    "type": "string",
                    "description": "For PKCE flow without local listener: full redirect URL containing ?code=...&state=...",
                },
                "authorization_code": {
                    "type": "string",
                    "description": "For PKCE flow: authorization code if supplied directly.",
                },
            },
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_auth_logout",
        "description": "Sign out of Outlook and remove locally stored OAuth tokens and pending auth state.",
        "inputSchema": {"type": "object", "properties": {}},
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    },
    # --- Mail ---
    {
        "name": "outlook_list_folders",
        "description": "List Outlook mail folders (Inbox, Sent Items, Drafts, Archive, custom folders) with unread and total counts.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "top": {
                    "type": "integer",
                    "minimum": 1,
                    "maximum": 200,
                    "description": "Maximum number of folders to return (default 50).",
                }
            },
        },
        "annotations": {
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_create_folder",
        "description": "Create a new mail folder or subfolder in Outlook (e.g. to organize emails into categories).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "display_name": {
                    "type": "string",
                    "description": "Display name of the new folder (e.g. 'Finance', 'Invoices', 'Receipts').",
                },
                "parent_folder": {
                    "type": "string",
                    "description": "Optional parent folder ID or well-known name (e.g. 'inbox', 'archive') to create a nested subfolder. Omit to create a top-level folder.",
                },
            },
            "required": ["display_name"],
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_list_messages",
        "description": (
            "List or search Outlook emails in a specific folder or across the whole mailbox. "
            "Supports keyword search (query), unread filtering, sender filtering, and attachment filtering."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "folder": {
                    "type": "string",
                    "description": "Optional folder ID or well-known name (inbox, sentitems, drafts, deleteditems, junkemail, archive). Omit to search all folders.",
                },
                "query": {
                    "type": "string",
                    "description": "Keyword search query using Microsoft Graph $search (e.g. 'quarterly report' or 'from:alice@example.com').",
                },
                "unread_only": {
                    "type": "boolean",
                    "description": "Return only unread messages.",
                },
                "from_email": {
                    "type": "string",
                    "description": "Filter by exact sender email address (when query is not set).",
                },
                "has_attachments": {
                    "type": "boolean",
                    "description": "Filter messages that have (or do not have) attachments.",
                },
                "top": {
                    "type": "integer",
                    "minimum": 1,
                    "maximum": 50,
                    "description": "Maximum messages to return (default 20, max 50).",
                },
                "skip": {
                    "type": "integer",
                    "minimum": 0,
                    "description": "Number of messages to skip for pagination (ignored when query is set).",
                },
            },
        },
        "annotations": {
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_get_message",
        "description": "Read the full content, headers, recipients, and attachment metadata of a specific Outlook email by message_id.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "message_id": {
                    "type": "string",
                    "description": "The Microsoft Graph message ID.",
                },
                "include_html": {
                    "type": "boolean",
                    "description": "Include raw HTML body in addition to cleaned plain text (default false).",
                },
                "max_body_chars": {
                    "type": "integer",
                    "minimum": 500,
                    "maximum": 100000,
                    "description": "Maximum characters of body text to return (default 20000).",
                },
            },
            "required": ["message_id"],
        },
        "annotations": {
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_create_draft",
        "description": "Create a new email draft in Outlook Drafts without sending it.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "to": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Recipient email addresses (e.g. ['alice@example.com'] or ['Alice <alice@example.com>']).",
                },
                "cc": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Optional CC recipient email addresses.",
                },
                "bcc": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Optional BCC recipient email addresses.",
                },
                "subject": {
                    "type": "string",
                    "description": "Email subject line.",
                },
                "body": {
                    "type": "string",
                    "description": "Email body content.",
                },
                "body_type": {
                    "type": "string",
                    "enum": ["text", "html"],
                    "description": "Body content format: 'text' (default) or 'html'.",
                },
            },
            "required": ["subject", "body"],
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_send_mail",
        "description": (
            "Send an email via Outlook. Either send an existing draft by providing draft_id, "
            "or compose and send a new email by providing to, subject, and body. "
            "Always confirm recipients and content with the user before sending."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "draft_id": {
                    "type": "string",
                    "description": "Optional existing draft message ID to send immediately.",
                },
                "to": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Recipient email addresses (required when draft_id is not set).",
                },
                "cc": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Optional CC recipient email addresses.",
                },
                "bcc": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Optional BCC recipient email addresses.",
                },
                "subject": {
                    "type": "string",
                    "description": "Email subject (required when draft_id is not set).",
                },
                "body": {
                    "type": "string",
                    "description": "Email body content (required when draft_id is not set).",
                },
                "body_type": {
                    "type": "string",
                    "enum": ["text", "html"],
                    "description": "Body format: 'text' (default) or 'html'.",
                },
                "save_to_sent_items": {
                    "type": "boolean",
                    "description": "Whether to save the sent email in Sent Items (default true).",
                },
            },
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_reply_message",
        "description": (
            "Reply or reply-all to an Outlook email. Set create_draft=true to save a reply draft "
            "for user review instead of sending immediately."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "message_id": {
                    "type": "string",
                    "description": "The message ID to reply to.",
                },
                "comment": {
                    "type": "string",
                    "description": "Reply text (or HTML when comment_type='html') to include above the quoted thread.",
                },
                "comment_type": {
                    "type": "string",
                    "enum": ["text", "html"],
                    "description": "Comment format: 'text' (default; HTML-escaped with line breaks preserved) or 'html'.",
                },
                "reply_all": {
                    "type": "boolean",
                    "description": "Reply to all recipients when true (default false).",
                },
                "create_draft": {
                    "type": "boolean",
                    "description": "Create a reply draft instead of sending immediately (default true for safety).",
                },
            },
            "required": ["message_id", "comment"],
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_update_message",
        "description": "Update an Outlook email's read state, follow-up flag, or categories.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "message_id": {
                    "type": "string",
                    "description": "The message ID to update.",
                },
                "is_read": {
                    "type": "boolean",
                    "description": "Mark message as read (true) or unread (false).",
                },
                "flag_status": {
                    "type": "string",
                    "enum": ["notFlagged", "flagged", "complete"],
                    "description": "Set message follow-up flag status.",
                },
                "categories": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Replace category labels on the message.",
                },
            },
            "required": ["message_id"],
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_move_message",
        "description": (
            "Move an Outlook email to another folder (by folder ID or well-known name such as "
            "'archive', 'inbox', 'deleteditems', 'junkemail'). Confirm with the user before moving "
            "messages to 'deleteditems' or 'junkemail'."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "message_id": {
                    "type": "string",
                    "description": "The message ID to move.",
                },
                "destination_folder": {
                    "type": "string",
                    "description": "Target folder ID or well-known name (e.g. 'archive', 'inbox', 'deleteditems').",
                },
            },
            "required": ["message_id", "destination_folder"],
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_delete_message",
        "description": "Delete an Outlook email by message_id. Confirm with the user before deleting.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "message_id": {
                    "type": "string",
                    "description": "The message ID to delete.",
                }
            },
            "required": ["message_id"],
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    },
    # --- Calendar ---
    {
        "name": "outlook_list_events",
        "description": (
            "List Outlook calendar events. Provide both start_datetime and end_datetime (ISO 8601) "
            "to expand recurring events via calendarView, or omit them to list events directly."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "start_datetime": {
                    "type": "string",
                    "description": "Window start in ISO 8601 format (e.g. '2026-12-29T00:00:00Z' or '2026-12-29T00:00:00+08:00').",
                },
                "end_datetime": {
                    "type": "string",
                    "description": "Window end in ISO 8601 format (e.g. '2026-12-30T23:59:59Z').",
                },
                "timezone": {
                    "type": "string",
                    "description": "Preferred IANA or Windows timezone for returned times (e.g. 'UTC', 'Asia/Shanghai', 'America/Los_Angeles'). Default 'UTC'.",
                },
                "calendar_id": {
                    "type": "string",
                    "description": "Optional specific calendar ID. Defaults to primary calendar.",
                },
                "top": {
                    "type": "integer",
                    "minimum": 1,
                    "maximum": 100,
                    "description": "Maximum number of events to return (default 25).",
                },
                "include_body": {
                    "type": "boolean",
                    "description": "Include cleaned plain-text event descriptions (default false).",
                },
            },
        },
        "annotations": {
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_create_event",
        "description": (
            "Create a new Outlook calendar event or meeting with optional attendees, location, and "
            "Teams/online meeting link. Always confirm attendees, time, timezone, and body with the "
            "user before creating an event that sends invitations to external participants."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "subject": {
                    "type": "string",
                    "description": "Event title/subject.",
                },
                "start_datetime": {
                    "type": "string",
                    "description": "Event start time in ISO 8601 format (e.g. '2026-12-29T10:00:00').",
                },
                "end_datetime": {
                    "type": "string",
                    "description": "Event end time in ISO 8601 format (e.g. '2026-12-29T10:30:00').",
                },
                "timezone": {
                    "type": "string",
                    "description": "Timezone for start/end times (e.g. 'UTC', 'Asia/Shanghai'). Default 'UTC'.",
                },
                "body": {
                    "type": "string",
                    "description": "Optional event description/agenda.",
                },
                "body_type": {
                    "type": "string",
                    "enum": ["text", "html"],
                    "description": "Body format: 'text' (default) or 'html'.",
                },
                "location": {
                    "type": "string",
                    "description": "Optional location display name.",
                },
                "attendees": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Optional required attendee email addresses.",
                },
                "optional_attendees": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Optional attendee email addresses.",
                },
                "is_online_meeting": {
                    "type": "boolean",
                    "description": "Create an online meeting link when supported by the account (default false).",
                },
                "is_all_day": {
                    "type": "boolean",
                    "description": "Whether this is an all-day event (default false).",
                },
                "calendar_id": {
                    "type": "string",
                    "description": "Optional target calendar ID.",
                },
            },
            "required": ["subject", "start_datetime", "end_datetime"],
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_update_event",
        "description": (
            "Update an existing Outlook calendar event (title, time, location, body, or attendees). "
            "Always confirm changes with the user before sending updated invitations to external attendees."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "event_id": {
                    "type": "string",
                    "description": "The calendar event ID to update.",
                },
                "subject": {"type": "string", "description": "Updated event title."},
                "start_datetime": {"type": "string", "description": "Updated start time (ISO 8601)."},
                "end_datetime": {"type": "string", "description": "Updated end time (ISO 8601)."},
                "timezone": {
                    "type": "string",
                    "description": "Timezone for updated start/end times (default 'UTC').",
                },
                "location": {"type": "string", "description": "Updated location display name."},
                "body": {"type": "string", "description": "Updated description/agenda."},
                "body_type": {
                    "type": "string",
                    "enum": ["text", "html"],
                    "description": "Body format: 'text' (default) or 'html'.",
                },
                "attendees": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "Replace required attendee list with these emails.",
                },
            },
            "required": ["event_id"],
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_cancel_event",
        "description": (
            "Cancel or delete an Outlook calendar event. If comment is provided, sends a cancellation "
            "notice to attendees via /cancel (when you are the organizer); otherwise deletes the event."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "event_id": {
                    "type": "string",
                    "description": "The calendar event ID to cancel or delete.",
                },
                "comment": {
                    "type": "string",
                    "description": "Optional cancellation message sent to attendees (uses /cancel endpoint).",
                },
            },
            "required": ["event_id"],
        },
        "annotations": {
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    },
    # --- Contacts ---
    {
        "name": "outlook_list_contacts",
        "description": "List or search Outlook contacts by name, email, or company.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "query": {
                    "type": "string",
                    "description": "Optional search text (matches display name, email, company).",
                },
                "top": {
                    "type": "integer",
                    "minimum": 1,
                    "maximum": 100,
                    "description": "Maximum contacts to return (default 25).",
                },
                "skip": {
                    "type": "integer",
                    "minimum": 0,
                    "description": "Number of contacts to skip for pagination (ignored when query is set).",
                },
            },
        },
        "annotations": {
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    },
    {
        "name": "outlook_get_contact",
        "description": "Get detailed contact information by contact_id.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "contact_id": {
                    "type": "string",
                    "description": "The Microsoft Graph contact ID.",
                }
            },
            "required": ["contact_id"],
        },
        "annotations": {
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    },
]


class OutlookToolbox:
    """Executes Outlook MCP tools against Microsoft Entra ID and Microsoft Graph."""

    def __init__(self, auth_manager: OutlookAuthManager, graph_client: GraphClient) -> None:
        self.auth = auth_manager
        self.graph = graph_client

    def list_tools(self) -> List[Dict[str, Any]]:
        return TOOL_DEFINITIONS

    def call_tool(self, name: str, arguments: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        args = arguments or {}
        handler = getattr(self, f"_tool_{name}", None)
        if handler is None:
            raise ValueError(f"Unknown tool: {name}")

        required_perm = required_permission_for_tool(name, args)
        if required_perm is not None:
            enabled = self.auth.get_permissions()
            if required_perm not in enabled:
                if self.auth.is_permissions_locked():
                    raise PermissionDeniedError(
                        f"Tool `{name}` requires permission `{required_perm}`, which is disabled "
                        "and locked by the OUTLOOK_PERMISSIONS environment variable."
                    )
                raise PermissionDeniedError(
                    f"Tool `{name}` requires permission `{required_perm}`, which is currently disabled. "
                    "Ask the user for confirmation and call `outlook_set_permissions` "
                    f"(e.g. enable=['{required_perm}']) to allow it."
                )

        return handler(args)

    # --- Auth tools ---

    def _tool_outlook_configure(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.auth.configure(
            client_id=args.get("client_id", ""),
            tenant_id=args.get("tenant_id"),
            redirect_uri=args.get("redirect_uri"),
        )

    def _tool_outlook_set_permissions(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.auth.set_permissions(
            preset=args.get("preset"),
            permissions=args.get("permissions"),
            enable=args.get("enable"),
            disable=args.get("disable"),
        )

    def _tool_outlook_auth_status(self, args: Dict[str, Any]) -> Dict[str, Any]:
        status = self.auth.status()
        fetch_profile = args.get("fetch_profile", True)
        if fetch_profile and status["authenticated"]:
            try:
                profile = self.graph.request(
                    "GET",
                    "/me",
                    params={"$select": "id,displayName,mail,userPrincipalName"},
                )
                status["profile"] = {
                    "id": profile.get("id"),
                    "displayName": profile.get("displayName"),
                    "email": profile.get("mail") or profile.get("userPrincipalName"),
                    "userPrincipalName": profile.get("userPrincipalName"),
                }
            except Exception as exc:  # noqa: BLE001
                status["profile_error"] = str(exc)
        return status

    def _tool_outlook_auth_start(self, args: Dict[str, Any]) -> Dict[str, Any]:
        preset = args.get("preset")
        permissions = args.get("permissions")
        if preset is not None or permissions is not None:
            self.auth.set_permissions(preset=preset, permissions=permissions)

        method = (args.get("method") or "device_code").strip().lower()
        if method == "device_code":
            result = self.auth.start_device_code_flow()
        elif method == "pkce":
            result = self.auth.start_pkce_flow()
        else:
            raise ValueError(f"Unsupported auth method: {method!r}. Use 'device_code' or 'pkce'.")
        result["permissions"] = self.auth.get_permissions()
        return result

    def _tool_outlook_auth_complete(self, args: Dict[str, Any]) -> Dict[str, Any]:
        return self.auth.complete_auth(
            authorization_code=args.get("authorization_code"),
            redirect_url=args.get("redirect_url"),
            wait_seconds=int(args.get("wait_seconds", 0) or 0),
        )

    def _tool_outlook_auth_logout(self, args: Dict[str, Any]) -> Dict[str, Any]:
        _ = args
        return self.auth.logout()

    # --- Mail tools ---

    def _tool_outlook_list_folders(self, args: Dict[str, Any]) -> Dict[str, Any]:
        top = min(200, max(1, int(args.get("top", 50) or 50)))
        data = self.graph.request(
            "GET",
            "/me/mailFolders",
            params={
                "$top": top,
                "$select": "id,displayName,parentFolderId,unreadItemCount,totalItemCount,childFolderCount",
            },
        )
        folders = data.get("value") or []
        return {
            "count": len(folders),
            "folders": folders,
        }

    def _tool_outlook_create_folder(self, args: Dict[str, Any]) -> Dict[str, Any]:
        display_name = self._opt_str(args, "display_name")
        if not display_name:
            raise ValueError("`display_name` is required.")
        if any(ord(c) < 32 or (127 <= ord(c) <= 159) for c in display_name):
            raise ValueError("`display_name` cannot contain control characters.")

        parent_folder = self._opt_str(args, "parent_folder")
        if parent_folder:
            safe_parent = validate_graph_id(parent_folder, "parent_folder")
            path = f"/me/mailFolders/{safe_parent}/childFolders"
            payload: Dict[str, Any] = {"displayName": display_name}
        else:
            path = "/me/mailFolders"
            payload = {"displayName": display_name, "isHidden": False}

        try:
            created = self.graph.request("POST", path, body=payload)
        except GraphAPIError as err:
            if err.status_code == 409 or err.code == "ErrorFolderExists":
                raise ValueError(
                    f"A folder named '{display_name}' already exists in the destination. "
                    "Use `outlook_list_folders` to find its ID."
                ) from err
            raise

        return {
            "created": True,
            "folder": {
                "id": created.get("id", ""),
                "displayName": created.get("displayName", display_name),
                "parentFolderId": created.get("parentFolderId"),
                "totalItemCount": created.get("totalItemCount", 0),
                "unreadItemCount": created.get("unreadItemCount", 0),
                "childFolderCount": created.get("childFolderCount", 0),
            },
        }

    @staticmethod
    def _opt_str(args: Dict[str, Any], key: str, default: str = "") -> str:
        val = args.get(key)
        if val is None:
            return default
        if not isinstance(val, str):
            raise ValueError(f"`{key}` must be a string.")
        return val.strip()

    def _tool_outlook_list_messages(self, args: Dict[str, Any]) -> Dict[str, Any]:
        folder = self._opt_str(args, "folder")
        query = self._opt_str(args, "query")
        unread_only = bool(args.get("unread_only", False))
        from_email = self._opt_str(args, "from_email")
        if from_email:
            # Validate sender email address to prevent search/filter injection.
            from_email = parse_recipients([from_email])[0]["emailAddress"]["address"]
        has_attachments = args.get("has_attachments")
        top = min(50, max(1, int(args.get("top", 20) or 20)))
        skip = max(0, int(args.get("skip", 0) or 0))

        if folder:
            safe_folder = validate_graph_id(folder, "folder")
            path = f"/me/mailFolders/{safe_folder}/messages"
        else:
            path = "/me/messages"

        params: Dict[str, Any] = {
            "$top": top,
            "$select": MESSAGE_LIST_SELECT,
        }
        headers: Dict[str, str] = {}

        if query:
            # Microsoft Graph forbids $orderby and $skip when $search is used.
            # Use standard Outlook KQL property names (isread:no, hasattachment:yes/no).
            search_terms = [query]
            if from_email:
                search_terms.append(f"from:{from_email}")
            if unread_only:
                search_terms.append("isread:no")
            if has_attachments is True:
                search_terms.append("hasattachment:yes")
            elif has_attachments is False:
                search_terms.append("hasattachment:no")
            params["$search"] = escape_search_query(" ".join(search_terms))
            headers["ConsistencyLevel"] = "eventual"
        else:
            filters: List[str] = []
            if unread_only:
                filters.append("isRead eq false")
            if from_email:
                escaped = escape_odata_string(from_email)
                filters.append(f"from/emailAddress/address eq '{escaped}'")
            if has_attachments is True:
                filters.append("hasAttachments eq true")
            elif has_attachments is False:
                filters.append("hasAttachments eq false")
            if filters:
                params["$filter"] = " and ".join(filters)
            params["$orderby"] = "receivedDateTime desc"
            if skip > 0:
                params["$skip"] = skip

        data = self.graph.request("GET", path, params=params, extra_headers=headers)
        messages = [format_message_summary(item) for item in data.get("value") or []]
        return {
            "count": len(messages),
            "hasMore": bool(data.get("@odata.nextLink")),
            "messages": messages,
        }

    def _tool_outlook_get_message(self, args: Dict[str, Any]) -> Dict[str, Any]:
        msg_id = validate_graph_id(args.get("message_id", ""), "message_id")
        include_html = bool(args.get("include_html", False))
        max_body_chars = min(100000, max(500, int(args.get("max_body_chars", 20000) or 20000)))
        data = self.graph.request(
            "GET",
            f"/me/messages/{msg_id}",
            params={"$expand": "attachments($select=id,name,contentType,size,isInline)"},
        )
        return format_message_detail(data, include_html=include_html, max_body_chars=max_body_chars)

    def _build_message_payload(self, args: Dict[str, Any], require_to: bool) -> Dict[str, Any]:
        to_list = parse_recipients(args.get("to"))
        if require_to and not to_list:
            raise ValueError("At least one valid recipient in `to` is required.")
        cc_list = parse_recipients(args.get("cc"))
        bcc_list = parse_recipients(args.get("bcc"))

        subject = args.get("subject")
        body = args.get("body")
        if subject is None or body is None:
            raise ValueError("Both `subject` and `body` are required.")

        body_type = self._opt_str(args, "body_type", "text").lower() or "text"
        if body_type not in ("text", "html"):
            raise ValueError("`body_type` must be 'text' or 'html'.")

        payload: Dict[str, Any] = {
            "subject": str(subject),
            "body": {
                "contentType": "HTML" if body_type == "html" else "Text",
                "content": str(body),
            },
        }
        if to_list:
            payload["toRecipients"] = to_list
        if cc_list:
            payload["ccRecipients"] = cc_list
        if bcc_list:
            payload["bccRecipients"] = bcc_list
        return payload

    def _tool_outlook_create_draft(self, args: Dict[str, Any]) -> Dict[str, Any]:
        payload = self._build_message_payload(args, require_to=False)
        created = self.graph.request("POST", "/me/messages", body=payload)
        return {
            "created": True,
            "draft": format_message_summary(created),
        }

    def _tool_outlook_send_mail(self, args: Dict[str, Any]) -> Dict[str, Any]:
        draft_id = self._opt_str(args, "draft_id")
        if draft_id:
            safe_id = validate_graph_id(draft_id, "draft_id")
            self.graph.request("POST", f"/me/messages/{safe_id}/send")
            return {
                "sent": True,
                "mode": "draft",
                "draft_id": draft_id,
            }

        message = self._build_message_payload(args, require_to=True)
        save_to_sent = bool(args.get("save_to_sent_items", True))
        self.graph.request(
            "POST",
            "/me/sendMail",
            body={
                "message": message,
                "saveToSentItems": save_to_sent,
            },
        )
        return {
            "sent": True,
            "mode": "direct",
            "subject": message["subject"],
            "to": [r["emailAddress"]["address"] for r in message["toRecipients"]],
        }

    def _tool_outlook_reply_message(self, args: Dict[str, Any]) -> Dict[str, Any]:
        msg_id = validate_graph_id(args.get("message_id", ""), "message_id")
        comment = self._opt_str(args, "comment")
        if not comment:
            raise ValueError("`comment` must be non-empty.")
        comment_type = self._opt_str(args, "comment_type", "text").lower() or "text"
        if comment_type not in ("text", "html"):
            raise ValueError("`comment_type` must be 'text' or 'html'.")
        formatted_comment = text_to_html_fragment(comment) if comment_type == "text" else comment
        reply_all = bool(args.get("reply_all", False))
        create_draft = bool(args.get("create_draft", True))

        if create_draft:
            action = "createReplyAll" if reply_all else "createReply"
            draft = self.graph.request(
                "POST",
                f"/me/messages/{msg_id}/{action}",
                body={"comment": formatted_comment},
            )
            return {
                "created_draft": True,
                "reply_all": reply_all,
                "draft": format_message_summary(draft),
            }

        action = "replyAll" if reply_all else "reply"
        self.graph.request(
            "POST",
            f"/me/messages/{msg_id}/{action}",
            body={"comment": formatted_comment},
        )
        return {
            "sent": True,
            "reply_all": reply_all,
            "message_id": args.get("message_id"),
        }

    def _tool_outlook_update_message(self, args: Dict[str, Any]) -> Dict[str, Any]:
        msg_id = validate_graph_id(args.get("message_id", ""), "message_id")
        patch: Dict[str, Any] = {}
        if "is_read" in args and args["is_read"] is not None:
            patch["isRead"] = bool(args["is_read"])
        if "flag_status" in args and args["flag_status"] is not None:
            flag_status = str(args["flag_status"])
            if flag_status not in ("notFlagged", "flagged", "complete"):
                raise ValueError("flag_status must be 'notFlagged', 'flagged', or 'complete'.")
            patch["flag"] = {"flagStatus": flag_status}
        if "categories" in args and args["categories"] is not None:
            patch["categories"] = [str(c) for c in args["categories"]]
        if not patch:
            raise ValueError("Provide at least one field to update: is_read, flag_status, or categories.")

        updated = self.graph.request("PATCH", f"/me/messages/{msg_id}", body=patch)
        return {
            "updated": True,
            "message": format_message_summary(updated),
        }

    def _tool_outlook_move_message(self, args: Dict[str, Any]) -> Dict[str, Any]:
        msg_id = validate_graph_id(args.get("message_id", ""), "message_id")
        dest = self._opt_str(args, "destination_folder")
        if not dest:
            raise ValueError("`destination_folder` is required.")
        moved = self.graph.request(
            "POST",
            f"/me/messages/{msg_id}/move",
            body={"destinationId": dest},
        )
        return {
            "moved": True,
            "destination_folder": dest,
            "message": format_message_summary(moved),
        }

    def _tool_outlook_delete_message(self, args: Dict[str, Any]) -> Dict[str, Any]:
        msg_id = validate_graph_id(args.get("message_id", ""), "message_id")
        self.graph.request("DELETE", f"/me/messages/{msg_id}")
        return {
            "deleted": True,
            "message_id": args.get("message_id"),
        }

    # --- Calendar tools ---

    def _tool_outlook_list_events(self, args: Dict[str, Any]) -> Dict[str, Any]:
        start_dt = self._opt_str(args, "start_datetime")
        end_dt = self._opt_str(args, "end_datetime")
        timezone = validate_timezone(self._opt_str(args, "timezone", "UTC") or "UTC")
        calendar_id = self._opt_str(args, "calendar_id")
        top = min(100, max(1, int(args.get("top", 25) or 25)))
        include_body = bool(args.get("include_body", False))

        if bool(start_dt) != bool(end_dt):
            raise ValueError("Provide both `start_datetime` and `end_datetime` together, or omit both.")

        prefix = f"/me/calendars/{validate_graph_id(calendar_id, 'calendar_id')}" if calendar_id else "/me"
        params: Dict[str, Any] = {
            "$top": top,
            "$orderby": "start/dateTime",
            "$select": EVENT_SELECT,
        }
        if start_dt and end_dt:
            path = f"{prefix}/calendarView"
            params["startDateTime"] = start_dt
            params["endDateTime"] = end_dt
        else:
            path = f"{prefix}/events"

        headers = {"Prefer": f'outlook.timezone="{timezone}"'}
        data = self.graph.request("GET", path, params=params, extra_headers=headers)
        events = [format_event(ev, include_body=include_body) for ev in data.get("value") or []]
        return {
            "count": len(events),
            "timezone": timezone,
            "hasMore": bool(data.get("@odata.nextLink")),
            "events": events,
        }

    def _build_attendees(
        self,
        required_list: Optional[List[str]],
        optional_list: Optional[List[str]] = None,
    ) -> List[Dict[str, Any]]:
        attendees: List[Dict[str, Any]] = []
        for rec in parse_recipients(required_list):
            attendees.append({"emailAddress": rec["emailAddress"], "type": "required"})
        for rec in parse_recipients(optional_list):
            attendees.append({"emailAddress": rec["emailAddress"], "type": "optional"})
        return attendees

    def _tool_outlook_create_event(self, args: Dict[str, Any]) -> Dict[str, Any]:
        subject = self._opt_str(args, "subject")
        start_dt = self._opt_str(args, "start_datetime")
        end_dt = self._opt_str(args, "end_datetime")
        if not subject or not start_dt or not end_dt:
            raise ValueError("`subject`, `start_datetime`, and `end_datetime` are required.")

        timezone = validate_timezone(self._opt_str(args, "timezone", "UTC") or "UTC")
        body_type = self._opt_str(args, "body_type", "text").lower() or "text"
        if body_type not in ("text", "html"):
            raise ValueError("`body_type` must be 'text' or 'html'.")

        payload: Dict[str, Any] = {
            "subject": subject,
            "start": {"dateTime": start_dt, "timeZone": timezone},
            "end": {"dateTime": end_dt, "timeZone": timezone},
            "isAllDay": bool(args.get("is_all_day", False)),
            "isOnlineMeeting": bool(args.get("is_online_meeting", False)),
        }
        if args.get("body"):
            payload["body"] = {
                "contentType": "HTML" if body_type == "html" else "Text",
                "content": str(args["body"]),
            }
        if args.get("location"):
            payload["location"] = {"displayName": str(args["location"])}

        attendees = self._build_attendees(args.get("attendees"), args.get("optional_attendees"))
        if attendees:
            payload["attendees"] = attendees

        calendar_id = self._opt_str(args, "calendar_id")
        path = (
            f"/me/calendars/{validate_graph_id(calendar_id, 'calendar_id')}/events"
            if calendar_id
            else "/me/events"
        )
        created = self.graph.request("POST", path, body=payload)
        return {
            "created": True,
            "event": format_event(created, include_body=True),
        }

    def _tool_outlook_update_event(self, args: Dict[str, Any]) -> Dict[str, Any]:
        event_id = validate_graph_id(args.get("event_id", ""), "event_id")
        timezone = validate_timezone(self._opt_str(args, "timezone", "UTC") or "UTC")
        patch: Dict[str, Any] = {}

        if args.get("subject") is not None:
            patch["subject"] = str(args["subject"])
        if args.get("start_datetime") is not None:
            patch["start"] = {"dateTime": str(args["start_datetime"]), "timeZone": timezone}
        if args.get("end_datetime") is not None:
            patch["end"] = {"dateTime": str(args["end_datetime"]), "timeZone": timezone}
        if args.get("location") is not None:
            patch["location"] = {"displayName": str(args["location"])}
        if args.get("body") is not None:
            body_type = self._opt_str(args, "body_type", "text").lower() or "text"
            if body_type not in ("text", "html"):
                raise ValueError("`body_type` must be 'text' or 'html'.")
            patch["body"] = {
                "contentType": "HTML" if body_type == "html" else "Text",
                "content": str(args["body"]),
            }
        if args.get("attendees") is not None:
            patch["attendees"] = self._build_attendees(args.get("attendees"))

        if not patch:
            raise ValueError("Provide at least one field to update on the event.")

        updated = self.graph.request("PATCH", f"/me/events/{event_id}", body=patch)
        return {
            "updated": True,
            "event": format_event(updated, include_body=True),
        }

    def _tool_outlook_cancel_event(self, args: Dict[str, Any]) -> Dict[str, Any]:
        event_id = validate_graph_id(args.get("event_id", ""), "event_id")
        comment = self._opt_str(args, "comment")
        if comment:
            self.graph.request("POST", f"/me/events/{event_id}/cancel", body={"comment": comment})
            return {
                "cancelled": True,
                "mode": "cancel_with_notice",
                "event_id": args.get("event_id"),
            }
        self.graph.request("DELETE", f"/me/events/{event_id}")
        return {
            "deleted": True,
            "mode": "delete",
            "event_id": args.get("event_id"),
        }

    # --- Contacts tools ---

    def _tool_outlook_list_contacts(self, args: Dict[str, Any]) -> Dict[str, Any]:
        query = self._opt_str(args, "query")
        top = min(100, max(1, int(args.get("top", 25) or 25)))
        skip = max(0, int(args.get("skip", 0) or 0))

        params: Dict[str, Any] = {
            "$top": top,
            "$select": CONTACT_SELECT,
        }
        headers: Dict[str, str] = {}
        if query:
            params["$search"] = escape_search_query(query)
            headers["ConsistencyLevel"] = "eventual"
        else:
            params["$orderby"] = "displayName"
            if skip > 0:
                params["$skip"] = skip

        data = self.graph.request("GET", "/me/contacts", params=params, extra_headers=headers)
        contacts = [format_contact(item) for item in data.get("value") or []]
        return {
            "count": len(contacts),
            "hasMore": bool(data.get("@odata.nextLink")),
            "contacts": contacts,
        }

    def _tool_outlook_get_contact(self, args: Dict[str, Any]) -> Dict[str, Any]:
        contact_id = validate_graph_id(args.get("contact_id", ""), "contact_id")
        data = self.graph.request(
            "GET",
            f"/me/contacts/{contact_id}",
            params={"$select": CONTACT_SELECT},
        )
        return format_contact(data)
