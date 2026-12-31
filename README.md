# Outlook Plugin for Google Antigravity

> Community-maintained, unofficial integration for **Microsoft Outlook** (`outlook.com`, `hotmail.com`, `live.com`, and **Microsoft 365** work/school accounts) via Microsoft Graph API v1.0. Not affiliated with or endorsed by Microsoft.

<p align="center">
  <img src="./assets/demo.gif" alt="Antigravity Outlook Plugin interactive walkthrough — install, OAuth device-code sign-in, mail triage & draft reply, calendar & contacts lookup, and live MCP permission gate" width="860" />
</p>

- **Zero third-party dependencies**: Pure Python 3.9+ standard library MCP server—no `pip install` or `npm install` required.
- **Full Outlook coverage (22 MCP tools)**: Mail, Calendar, Contacts, fine-grained permission controls, and OAuth 2.0 lifecycle management.
- **Safe by design**: Public-client OAuth 2.0 (Device Code Flow + PKCE), MCP-level permission presets & capability switches paired with minimal OAuth scopes, local `0600` (POSIX) token storage under `${PLUGIN_DATA}`, host/redirect allowlists, and built-in confirmation guardrails.

---

## Features & Tools

| Category | Tools |
| :--- | :--- |
| **Auth & Permissions** | `outlook_configure`, `outlook_set_permissions`, `outlook_auth_status`, `outlook_auth_start`, `outlook_auth_complete`, `outlook_auth_logout` |
| **Mail** | `outlook_list_folders`, `outlook_create_folder`, `outlook_list_messages`, `outlook_get_message`, `outlook_create_draft`, `outlook_send_mail`, `outlook_reply_message`, `outlook_update_message`, `outlook_move_message`, `outlook_delete_message` |
| **Calendar** | `outlook_list_events`, `outlook_create_event`, `outlook_update_event`, `outlook_cancel_event` |
| **Contacts** | `outlook_list_contacts`, `outlook_get_contact` |

### Mail organization

With `mail_organize` enabled, call `outlook_create_folder` with `{"display_name": "Finance"}` to create a top-level folder.
For a subfolder, use `{"display_name": "Receipts", "parent_folder": "inbox"}` or supply a folder ID as the parent.
Use the returned `id` as `destination_folder` in `outlook_move_message`. Creation is disabled in `read_only` and `safe_draft`.

---

## Permission Controls (权限控制)

Control exactly what the plugin is allowed to do via **3 presets** or **8 granular MCP switches**, enforced immediately at the MCP server layer and paired with minimal Microsoft Graph OAuth scopes:

| Preset | Enabled Capabilities | Requested Graph Scopes |
| :--- | :--- | :--- |
| **`full`** *(default)* | All 8 switches (`mail_read`, `mail_draft`, `mail_organize`, `mail_delete`, `mail_send`, `calendar_read`, `calendar_write`, `contacts_read`) | `Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`, `Contacts.Read` |
| **`safe_draft`** | `mail_read`, `mail_draft`, `calendar_read` *(blocks sending, deleting, organizing, calendar writes, and contacts)* | `Mail.ReadWrite`, `Calendars.Read` |
| **`read_only`** | `mail_read`, `calendar_read` | `Mail.Read`, `Calendars.Read` |

- **Change anytime in chat**: Ask Antigravity to switch presets or toggle individual switches (e.g., *"Disable Outlook contacts and email sending"* -> `outlook_set_permissions`). Disabling permissions takes effect immediately with zero re-login; enabling permissions whose Microsoft scopes were not previously granted will prompt a quick re-consent.
- **Hard-lock via environment variable**: Set `OUTLOOK_PERMISSIONS` (to a preset name like `read_only` / `safe_draft` or a comma-separated list like `mail_read,mail_draft,calendar_read`) to lock permissions so MCP tool calls cannot modify them at runtime.

---

## Prerequisites

- **Python 3.9+** available as `python3` in your `PATH` (zero external Python packages required).
- **No Azure registration needed for end users**: Ships with a built-in public OAuth 2.0 Client ID (contains no secret) supporting both personal `outlook.com`/`hotmail.com` and work/school Microsoft 365 accounts.

---

## Installation

### From GitHub (once published)

```bash
agy plugin install https://github.com/gongshaotian/antigravity-outlook-plugin
```

### Local Development / Testing

Install directly from a local clone:

```bash
agy plugin install ./antigravity-outlook-plugin
```

Or copy/symlink the directory into `~/.gemini/config/plugins/outlook`.

---

## Quick Start (快速开始)

1. Install and enable the plugin in Antigravity.
2. In Antigravity, ask:
   - *"Sign in to my Outlook account and summarize today's unread emails."*
   - *"帮我以只读模式（read_only）登录 Outlook 并总结今天收件箱里的未读邮件。"*
3. Open the Microsoft Device Login URL (`https://login.microsoft.com/device`) shown by the agent, enter the one-time code, and approve access.
4. Tell the agent you finished signing in—tokens are saved locally and refresh automatically.

### Optional: Bring Your Own Microsoft Entra ID App or Hard-Lock Permissions

Enterprise teams or advanced users who prefer their own app registration can follow [skills/outlook/references/azure-setup.md](./skills/outlook/references/azure-setup.md) and override settings via `outlook_configure` or environment variables:

```bash
export OUTLOOK_CLIENT_ID="<your-client-id>"
export OUTLOOK_TENANT_ID="common"                       # common | consumers | organizations | <tenant-uuid>
export OUTLOOK_REDIRECT_URI="http://localhost:8765/callback"
# Optional: hard-lock MCP permissions (preset name or comma-separated switches)
export OUTLOOK_PERMISSIONS="safe_draft"                 # full | safe_draft | read_only | mail_read,mail_draft,...
```

---

## Security & Privacy

- **No hardcoded secrets**: Uses OAuth 2.0 Public Client flows (Device Code Flow & Authorization Code + PKCE `S256`). Only loopback `redirect_uri` values (or Microsoft's native client URI) and validated Entra `tenant_id` values are accepted.
- **MCP permission gate + minimal scopes**: Disallowed capabilities are blocked in the MCP server before reaching Microsoft Graph, and sign-in only requests the minimal OAuth scopes required by active permissions (with optional `OUTLOOK_PERMISSIONS` environment hard-lock).
- **Strict host & redirect allowlists**: OAuth calls are pinned to `https://login.microsoftonline.com` and Graph API requests are pinned to `https://graph.microsoft.com`, blocking untrusted cross-host redirects and capping response sizes.
- **Isolated local storage**: Configuration and OAuth tokens are written atomically (symlink-safe temp files) with `0600` permissions on macOS/Linux (and user-profile NTFS permissions on Windows) to `${PLUGIN_DATA}` (or `~/.config/antigravity-outlook/`). Local filesystem paths are omitted from MCP tool responses.
- **Human-in-the-loop guardrails**: Bundled `rules/AGENTS.md` instructs the agent to prefer drafts, treat email/calendar HTML (with CSS-hidden text stripped) as untrusted data, and ask for explicit confirmation before sending/deleting emails, sending external calendar invites, or modifying OAuth/permission settings.

---

## Testing & Validation

Run the unit and MCP stdio integration test suite:

```bash
python3 -m unittest discover -s tests -v
```

Validate the plugin bundle before publishing to the Antigravity Marketplace:

```bash
agy plugin validate --strict .
```

---

## Publishing to the Antigravity Marketplace

1. Update `author`, `homepage`, and `repository` in `plugin.json` with your GitHub details.
2. Push this repository to a public GitHub repo.
3. Run `agy plugin validate --strict .` and confirm zero errors/warnings.
4. Submit your GitHub repository through the official **Antigravity Marketplace Partner Intake Form** linked in the [Google Antigravity Plugins Documentation](https://antigravity.google/docs/plugins).

## License

MIT — see [LICENSE](./LICENSE).
