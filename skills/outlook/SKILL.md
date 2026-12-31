---
name: outlook
description: >-
  Use this skill whenever the user wants to connect, sign in to, or work with
  Microsoft Outlook (Outlook.com, Hotmail, Live, or Microsoft 365) emails,
  calendar events, or contacts through the outlook-graph MCP server.
---

# Outlook Workflow Guide

Use the `outlook-graph` MCP tools to manage Outlook mail, calendar, and contacts
via Microsoft Graph API v1.0.

## 1. Check Status & Authenticate

1. Call `outlook_auth_status` first when starting an Outlook task or if a tool
   reports an authentication error.
2. **Zero-setup sign-in**: The plugin ships with a built-in public OAuth 2.0
   Client ID (`tenant_id: "common"`), so users can sign in directly without
   registering their own Azure app.
   - Only if the user specifically wants to use their own Microsoft Entra ID
     app registration (e.g., enterprise policy or custom branding), guide them
     with [references/azure-setup.md](./references/azure-setup.md) and call
     `outlook_configure`.
3. If `authenticated` is `false`:
   - Call `outlook_auth_start` with `method: "device_code"` (recommended default;
     works without opening a local port).
   - Present the returned `verification_uri` and `user_code` clearly to the user
     and wait for them to confirm they completed sign-in in their browser.
   - Call `outlook_auth_complete` to finish exchanging the code for tokens.
   - If browser loopback redirect is preferred over device code flow, use
     `method: "pkce"`.

## 2. Mail Workflows

- **Browse folders:** Call `outlook_list_folders` to inspect unread counts and
  custom folder IDs.
- **Triage & search:** Call `outlook_list_messages` with `folder: "inbox"`,
  `unread_only: true`, or `query` for keyword search (Graph `$search`).
  - Note: When `query` is provided, pagination via `skip` is not supported by
    Microsoft Graph; narrow the search query or increase `top` (up to 50).
- **Read full content:** Call `outlook_get_message` with `message_id` to read
  the cleaned plain-text body and attachment metadata.
- **Draft vs. Send:**
  - Use `outlook_create_draft` or `outlook_reply_message` (`create_draft: true`)
    to prepare messages safely.
  - Only call `outlook_send_mail` or `outlook_reply_message` (`create_draft: false`)
    after explicit user confirmation of recipients, subject, and body.
- **Organize:** Use `outlook_update_message` (read/unread, flag, categories),
  `outlook_move_message` (`archive`, `inbox`, `deleteditems`, or folder ID), and
  `outlook_delete_message` (confirm before deleting).

## 3. Calendar Workflows

- **Inspect schedule:** Call `outlook_list_events` with both `start_datetime`
  and `end_datetime` (ISO 8601) plus the user's local `timezone` (e.g.
  `Asia/Shanghai`, `America/Los_Angeles`, `UTC`) so recurring meetings expand
  accurately via `calendarView`.
- **Create or update events:** Use `outlook_create_event` or
  `outlook_update_event`. Confirm attendees, date/time, and timezone before
  sending invites to external participants.
- **Cancel or delete:** Use `outlook_cancel_event` (supply `comment` to send a
  cancellation notice as organizer; omit `comment` to delete a personal event).
  Always confirm with the user before cancelling or deleting.

## 4. Contacts Lookup

- Call `outlook_list_contacts` (with optional `query`) to look up email
  addresses, phone numbers, or organization details before drafting emails or
  scheduling meetings.
- Call `outlook_get_contact` for full details on a specific contact ID.
