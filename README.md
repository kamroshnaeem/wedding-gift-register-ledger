# Wedding Gift Register & Ledger — Pro Multi-User Edition

A multi-user Google Apps Script web app for tracking **Salami / Neota** (wedding gifts given and received) with double-entry reciprocal balance previews, party statements, CSV import/export, multi-currency display, and 9 UI languages.

## Key Features
- **Private Per-User Storage:** Automatically provisions a private Google Sheet (`Data` tab) in each user's Google Drive using `PropertiesService.getUserProperties()`.
- **Full CRUD Sync:** Add, edit, delete, and bulk-replace rows in Google Sheets with live formulas (`Net Balance`, `Cumulative Family Balance`, `Status`).
- **Collision-Safe IDs:** Generates sequential `WR-###` entry identifiers.
- **Party Ledger & Print View:** Per-family statements, running balances, copyable summary text, and print-ready layouts.
- **Offline Preview Mode:** Runs with sample data in `localStorage` when opened outside `google.script.run`.

## Deploy to Google Apps Script
1. Open [script.google.com](https://script.google.com) and create a new project.
2. Copy `Code.gs` into the default script file (and optionally `appsscript.json` via **Project Settings → Show "appsscript.json" manifest file**).
3. Add an HTML file named **`Index`** (not `Index.html` in the editor) and paste `Index.html`.
4. Click **Deploy → New deployment → Web app**:
   - **Execute as:** **User accessing the web app** *(recommended)*
   - **Who has access:** **Anyone** *(matches `appsscript.json`)*
5. Authorize scopes and open the `/exec` deployment URL (not `/dev`).

### Web App Deployment Options Reference

#### 1. `Execute as` (whose permissions run the script)
| Option | What it does | Best for this app? |
| :--- | :--- | :--- |
| **User accessing the web app** | Runs using the signed-in visitor's own Google account and Drive permissions. | **Yes (recommended).** Each user creates and owns their own private Google Sheet. |
| **Me (`your-email@...`)** | Runs every visitor's request under *your* Google account and permissions. | **No** for multi-user private ledgers—visitors would read/write through your account instead of isolating their own sheets. |

#### 2. `Who has access` (who can open the URL)
| Option | What it does | Best for this app? |
| :--- | :--- | :--- |
| **Only myself** | Only your Google account can open the deployed URL. | Testing before sharing. |
| **Anyone in `<your organization>`** *(Workspace only)* | Only signed-in users on your Google Workspace domain can open it. | Internal/company deployments. |
| **Anyone with Google account** | Any signed-in Google user can open it (no allowlist required). | **Good alternative** if you want to require a Google sign-in. |
| **Anyone** | Anyone with the link can reach the deployment endpoint (because **Execute as** is **User accessing the web app**, users still authenticate/authorize their own Google account to use `PropertiesService` and `SpreadsheetApp` on their Drive). | **Yes** (matches your `appsscript.json` `"access": "ANYONE"` setting). |

### First-Time Notes
- **Unverified app warning:** On first authorize, Google may show a *"Google hasn't verified this app"* screen—click **Advanced → Go to ... (unsafe)** to grant permissions.
- **Updating later:** Use **Deploy → Manage deployments → Edit (pencil) → New version → Deploy** so the URL stays the same.

## License
MIT
