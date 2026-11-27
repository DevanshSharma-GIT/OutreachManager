# Gmail Outreach Manager

A local-first Flask dashboard for importing and reviewing job-outreach recipients, composing campaigns, and sending individual emails through the Gmail API. SQLite stores recipients, suppressions, campaigns, recipient statuses, templates, and activity history on the local computer.

The application is for authorized outreach only. It does not verify recipient consent. Contact only people you are permitted to contact, honor opt-out requests, and follow applicable email and Gmail policies.

## Tech Stack

- Python 3.11 or newer
- Flask 3 for the web server and dashboard
- SQLite for local persistent data
- Jinja2 templates for server-rendered pages
- HTML, CSS, and JavaScript for the browser interface
- Google OAuth 2.0 with PKCE for Gmail authorization
- Google API Python Client for Gmail API requests
- openpyxl, pandas, and xlrd for recipient spreadsheet imports
- pytest for automated tests

## Architecture

```mermaid
flowchart LR
    A[Browser] -->|HTTP on 127.0.0.1:5001| B[Flask Application]
    B --> C[Recipient and Campaign Routes]
    C --> D[(SQLite Database)]
    C --> E[CSV, TXT, XLSX, and XLS Parser]
    C --> F[PDF Resume Upload Handler]
    C --> G[Campaign Worker]
    G --> H[Gmail API]
    H -->|OAuth 2.0| I[Google Account]
    B --> J[OAuth Flow]
    J --> I
    D --> K[Campaign Reports and CSV Exports]
```

### Components

- `app.py` contains Flask routes, SQLite schema management, recipient parsing, OAuth, MIME message construction, and the sequential campaign worker.
- `templates/` contains the server-rendered dashboard, campaign form, and campaign detail pages.
- `static/` contains the browser JavaScript and stylesheet.
- `instance/outreach.sqlite3` stores application data.
- `instance/uploads/` stores uploaded PDF resumes.
- `instance/token.json` stores the authorized Gmail OAuth credentials.
- `instance/secret_key` stores the Flask session signing key.

The worker processes one recipient at a time. It creates a separate MIME message with one `To` address and no `Cc` or `Bcc`. It does not use browser automation.

## Required APIs and OAuth Scopes

Enable the following API in Google Cloud Console:

- Gmail API

The application requests these OAuth scopes:

- `https://www.googleapis.com/auth/gmail.send`
- `https://www.googleapis.com/auth/gmail.metadata`

The `gmail.send` scope is used to send messages. The `gmail.metadata` scope is used only to verify the connected account's profile address. The application does not request the user's Gmail password and does not request full mailbox access.

No third-party email or database API is required. SQLite and all application files remain local.

## Sending and Duplicate Protection

- Live sending is disabled unless `ENABLE_GMAIL_SENDING=1`.
- Campaign creation requires a resume PDF, subject, body, recipient list, and confirmation.
- Live campaign start performs a Gmail connection test before creating and starting the campaign.
- Sent addresses are suppressed in later campaigns.
- Manual suppression entries are always honored.
- Addresses marked as sent, uncertain, or sending in any previous campaign are excluded from new campaigns.
- Sends are sequential and at least 180 seconds apart.
- A local limit of 100 successful sends in any rolling 24-hour window is enforced across campaigns.
- HTTP 429 responses receive short retries. Other ambiguous failures are marked uncertain and never retried automatically.
- A process restart changes in-flight sends to uncertain and pauses the campaign, allowing the Gmail Sent folder to be checked before manual follow-up.
- Paused campaigns can be resumed. Existing uncertain addresses are not retried during resume.
- A stopped campaign cannot be resumed; create a new campaign instead.

These controls reduce burst volume but cannot guarantee delivery or inbox placement.

## Run the App on Your Own Computer

You need Python 3.11 or newer installed. Run every command below from the project folder (the folder containing `app.py`).

### macOS

1. Create the Python environment and install dependencies:

   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   python -m pip install --upgrade pip
   python -m pip install -r requirements.txt
   ```

2. Create your local configuration:

   ```bash
   cp .env.example .env
   ```

3. Open `.env` and keep `ENABLE_GMAIL_SENDING=0` while testing:

   ```dotenv
   ENABLE_GMAIL_SENDING=0
   PORT=5001
   ```

4. Start the app:

   ```bash
   python app.py
   ```

5. Open <http://127.0.0.1:5001> in your browser.

To stop the app, press `Ctrl+C` in the Terminal.

On later runs, activate the environment and start the app:

```bash
source .venv/bin/activate
python app.py
```

### Windows

1. Create the Python environment and install dependencies in PowerShell:

   ```powershell
   py -3.11 -m venv .venv
   .\.venv\Scripts\Activate.ps1
   python -m pip install --upgrade pip
   python -m pip install -r requirements.txt
   ```

2. Create your local configuration:

   ```powershell
   Copy-Item .env.example .env
   ```

3. Open `.env` and keep `ENABLE_GMAIL_SENDING=0` while testing:

   ```dotenv
   ENABLE_GMAIL_SENDING=0
   PORT=5001
   ```

4. Start the app:

   ```powershell
   python app.py
   ```

5. Open <http://127.0.0.1:5001> in your browser.

To stop the app, press `Ctrl+C` in PowerShell.

If PowerShell blocks virtual environment activation:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

You can also run without activating the environment:

```powershell
.\.venv\Scripts\python.exe app.py
```

## Google Cloud and Gmail OAuth Setup

1. Create or select a project in Google Cloud Console.
2. Open APIs & Services, then Library.
3. Search for Gmail API and enable it.
4. Configure the OAuth consent screen.
5. For a personal Gmail account, choose External and add the sending account as a test user while the app is in Testing.
6. Create an OAuth 2.0 Client ID of type Web application.
7. Add this exact authorized redirect URI:

   ```text
   http://127.0.0.1:5001/oauth/callback
   ```

8. Download the OAuth client JSON as `credentials.json`, or set `GOOGLE_CLIENT_ID` and `GOOGLE_CLIENT_SECRET` in `.env`.
9. Start the app with `ENABLE_GMAIL_SENDING=0`.
10. Open the dashboard and click Connect Gmail.
11. Complete authorization in the browser.
12. Click Test Gmail to verify access without sending a message.

The OAuth token is stored in `instance/token.json`. Do not share `credentials.json`, `.env`, `instance/token.json`, or `instance/secret_key`.

## Recipient Imports

Supported formats:

- `.csv`
- `.txt`
- `.xlsx`
- `.xls`

The maximum upload size is 12 MB. Excel imports scan all worksheets and cells. Valid addresses are lowercased and deduplicated. Invalid addresses and duplicates are reported during import.

The dashboard supports:

- Importing recipients
- Previewing and searching recipients
- Removing individual recipients
- Clearing the recipient list
- Exporting recipients as CSV

## Dry Run and Live Sending

Before starting, import recipients, upload a PDF resume, enter the subject and exact body, and review the campaign summary.

Development mode:

```dotenv
ENABLE_GMAIL_SENDING=0
```

This processes the campaign through the worker as a dry run and never calls Gmail.

Live mode:

```dotenv
ENABLE_GMAIL_SENDING=1
```

Restart the app after changing the value. Verify that the dashboard shows Live sending enabled, that Gmail is connected, and that the Gmail account shown is intended.

The live campaign has a single initial confirmation. It does not ask for approval on each individual message.

## HTTP Routes

- `GET /` displays the dashboard.
- `POST /recipients/import` imports recipients.
- `POST /recipients/remove` removes a recipient.
- `POST /recipients/clear` clears the recipient list.
- `POST /resume` uploads a PDF resume.
- `POST /templates/save` saves a named template.
- `POST /templates/<id>/delete` deletes a template.
- `POST /suppressions/add` adds a do-not-contact address.
- `POST /oauth/start` starts Gmail OAuth.
- `GET /oauth/callback` completes Gmail OAuth.
- `POST /oauth/test` tests Gmail access without sending.
- `POST /campaign/start` starts a dry run or live campaign.
- `POST /campaign/<id>/control` pauses, resumes, or stops a campaign.
- `GET /campaign/<id>/export.csv` exports campaign recipient statuses.
- `GET /recipients/export.csv` exports the recipient list.
- `GET /campaign/<id>` displays campaign detail and activity.

## Testing

Install the development dependencies and run:

```bash
python -m pytest -q
```

On Windows:

```powershell
python -m pytest -q
```

The automated tests use temporary SQLite databases and mocked or dry-run behavior. They do not authenticate with Gmail or send real email.

For a real integration check, use a separate recipient list containing only an address you control. Keep live sending disabled unless you intentionally want to send the test message.

## Local Data and Troubleshooting

- Recipient, campaign, template, suppression, and activity data: `instance/outreach.sqlite3`
- PDF resume uploads: `instance/uploads/`
- OAuth token: `instance/token.json`
- Flask session signing key: `instance/secret_key`
- Gmail and campaign history: campaign detail and CSV exports

OAuth redirect mismatch:

- Access the app at `http://127.0.0.1:5001`, not `localhost`.
- Ensure the exact redirect URI is registered in Google Cloud Console.
- Reconnect Gmail after changing OAuth scopes or client configuration.

Campaign problems:

- Quota and rate-limit pauses require manual review and a deliberate resume.
- Uncertain delivery is marked paused and must not be assumed unsent or sent.
- A paused campaign can be resumed with the uncertain row preserved.
- If a campaign has no recipients, import recipients before starting it.
- Already sent addresses remain excluded from future campaigns.

Back up the entire `instance/` directory if local persistence is required across machines or reinstalls. The directory contains personal recipient data, resumes, authentication material, and the signing key.
