# Microsoft Entra ID (Azure) App Registration Guide (Optional / Advanced)

> **Note:** This plugin already ships with a built-in public OAuth 2.0 Client ID
> (`tenant_id: "common"`), so most users can sign in directly via
> `outlook_auth_start` without registering an Azure app. Follow this guide only
> if you prefer to use your own Microsoft Entra ID application (for example, to
> satisfy an organization's tenant policy or use custom app branding).

To register your own free public client app for **Outlook.com / Hotmail / Live**
or **Microsoft 365**, no client secret or paid Azure subscription is required.

## Step 1: Register an Application

1. Open the [Microsoft Entra Admin Center](https://entra.microsoft.com/) (or
   [Azure Portal App Registrations](https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade))
   and sign in with your Microsoft account.
2. Go to **Identity > Applications > App registrations > New registration**.
3. Fill in:
   - **Name**: e.g. `Antigravity Outlook Plugin`
   - **Supported account types**: Select
     **"Accounts in any organizational directory (Any Microsoft Entra ID tenant - Multitenant) and personal Microsoft accounts (e.g. Skype, Xbox)"**
     (this matches `tenant_id: "common"` and works with both personal
     `outlook.com` and work/school Microsoft 365 accounts).
   - **Redirect URI (optional, for PKCE browser flow)**: Platform =
     **Mobile and desktop applications** -> `http://localhost:8765/callback`.
4. Click **Register**.
5. On the app **Overview** page, copy the **Application (client) ID**.

## Step 2: Enable Public Client Flows (Required for Device Code Flow)

1. In your registered app, open **Authentication** in the left sidebar.
2. Scroll to **Advanced settings > Allow public client flows**.
3. Toggle **Enable the following mobile and desktop flows** to **Yes** and click
   **Save**.

## Step 3: Add Microsoft Graph Delegated Permissions

1. Open **API permissions > Add a permission > Microsoft Graph > Delegated
   permissions**.
2. Add the following permissions:
   - `User.Read`
   - `Mail.ReadWrite`
   - `Mail.Send`
   - `Calendars.ReadWrite`
   - `Contacts.Read`
   - `offline_access`
3. Click **Add permissions**. (None of these require tenant admin consent for
   personal accounts or standard Microsoft 365 user sign-in.)

## Step 4: Configure the Plugin in Antigravity

Tell Antigravity:

> Configure Outlook with client ID `<YOUR_CLIENT_ID>` and sign me in.

Alternatively, export environment variables before starting Antigravity:

```bash
export OUTLOOK_CLIENT_ID="<YOUR_CLIENT_ID>"
export OUTLOOK_TENANT_ID="common" # optional: common | consumers | organizations | <tenant-uuid>
```

## Troubleshooting

- **`AADSTS7000218` / public client not enabled**: Enable **Allow public client
  flows** under **Authentication** in Entra ID (Step 2).
- **`AADSTS50011` redirect URI mismatch** (PKCE flow): Ensure
  `http://localhost:8765/callback` is registered under **Mobile and desktop
  applications** (not Web).
- **Personal Outlook.com account rejected**: Ensure **Supported account types**
  includes personal Microsoft accounts and `tenant_id` is `"common"` or
  `"consumers"`.
