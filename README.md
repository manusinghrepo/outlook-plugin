# Day Summary: Outlook add-in

A task pane for Outlook on the web (and the new Outlook). Click **Day Summary** in the ribbon and it shows today's meetings, the next meeting, unread Inbox count, mail received today, unread emails and flagged follow-ups.

It reads your mailbox through Microsoft Graph (delegated, read-only: `User.Read`, `Calendars.Read`, `Mail.Read`). Nothing is stored anywhere except a short-lived sign-in token in your browser session.

## Setup (about 20 minutes, needs an Entra app registration and an HTTPS host)

### 1. Register an app in Microsoft Entra
Entra admin center > App registrations > New registration.
- Name: Day Summary. Supported account types: this organization only (or multi-tenant if you prefer).
- Skip the redirect URI for now. Click Register and copy the **Application (client) ID**.
- Authentication > Add a platform > **Single-page application**. Redirect URI: `https://<your-host>/<path>/auth.html` (must match exactly).
- API permissions > Add > Microsoft Graph > **Delegated**: `User.Read`, `Calendars.Read`, `Mail.Read`. If your tenant requires it, an admin clicks Grant admin consent.

### 2. Host the files
Upload this whole folder to any HTTPS static host: Azure Static Web Apps, GitHub Pages, IIS or another internal web server. It contains no data, only code.

### 3. Fill in your values
```
node configure.js https://<your-host>/<path> <client-id>
```
This writes your host into `manifest.xml` and your client ID into `config.js`. Re-upload those two files if you ran it after hosting.

### 4. Install in Outlook on the web
Outlook > Get Add-ins (or Apps) > My add-ins > Custom add-ins > Add a custom add-in > Add from file > choose `manifest.xml`.
If your organisation blocks custom add-ins, ask your Microsoft 365 admin to deploy it: Admin center > Settings > Integrated apps > Upload custom apps.

### 5. Use it
Select any email, then click **Day Summary** in the ribbon (or the apps button). The first time, click **Connect** and sign in. Click the pin icon at the top of the pane to keep it open as you move between emails.

## Notes
- The ribbon button appears when an email is selected or open (Outlook add-ins can only add buttons to the ribbon in that context).
- The sign-in window flashes briefly when the token expires (about an hour). It signs in silently if your session is still active.
- `received today` counts up to 100 messages, then shows 100+.
- Times use the time zone of the computer or browser you are using.
