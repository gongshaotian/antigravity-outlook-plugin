# Outlook Plugin for Google Antigravity

Connect Google Antigravity to **Microsoft Outlook** (`outlook.com`, `hotmail.com`, `live.com`, and **Microsoft 365** work/school accounts) via Microsoft Graph API v1.0.

- **Zero third-party dependencies**: Pure Python 3.9+ standard library MCP server—no `pip install` or `npm install` required.
- **Full Outlook coverage (20 MCP tools)**: Mail, Calendar, Contacts, and OAuth 2.0 lifecycle management.
- **Safe by design**: Public-client OAuth 2.0 (Device Code Flow + PKCE), local `0600` token storage under `${PLUGIN_DATA}`, automatic token refresh, and built-in confirmation guardrails before sending/deleting emails or cancelling meetings.

---

## Features & Tools

| Category | Tools |
| :--- | :--- |
| **Auth & Setup** | `outlook_configure`, `outlook_auth_status`, `outlook_auth_start`, `outlook_auth_complete`, `outlook_auth_logout` |
| **Mail** | `outlook_list_folders`, `outlook_list_messages`, `outlook_get_message`, `outlook_create_draft`, `outlook_send_mail`, `outlook_reply_message`, `outlook_update_message`, `outlook_move_message`, `outlook_delete_message` |
| **Calendar** | `outlook_list_events`, `outlook_create_event`, `outlook_update_event`, `outlook_cancel_event` |
| **Contacts** | `outlook_list_contacts`, `outlook_get_contact` |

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
   - *"帮我登录 Outlook 并总结今天收件箱里的未读邮件。"*
3. Open the Microsoft Device Login URL (`https://login.microsoft.com/device`) shown by the agent, enter the one-time code, and approve access.
4. Tell the agent you finished signing in—tokens are saved locally with `0600` permissions and refresh automatically.

### Optional: Bring Your Own Microsoft Entra ID App

Enterprise teams or advanced users who prefer their own app registration can follow [skills/outlook/references/azure-setup.md](./skills/outlook/references/azure-setup.md) and override the built-in public Client ID via `outlook_configure` or environment variables:

```bash
export OUTLOOK_CLIENT_ID="<your-client-id>"
export OUTLOOK_TENANT_ID="common"                       # common | consumers | organizations | <tenant-uuid>
export OUTLOOK_REDIRECT_URI="http://localhost:8765/callback"
```

---

## Security & Privacy

- **No hardcoded secrets**: Uses OAuth 2.0 Public Client flows (Device Code Flow & Authorization Code + PKCE `S256`).
- **Isolated local storage**: Configuration and OAuth tokens are written atomically with `0600` file permissions to `${PLUGIN_DATA}` (or `~/.config/antigravity-outlook/`).
- **Human-in-the-loop guardrails**: Bundled `rules/AGENTS.md` instructs the agent to prefer drafts and ask for confirmation before sending emails, deleting messages, or cancelling calendar events.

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
