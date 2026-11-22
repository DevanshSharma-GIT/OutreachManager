from __future__ import annotations

import base64
import csv
import io
import os
import re
import secrets
import sqlite3
import threading
import time
from contextlib import contextmanager
from datetime import datetime, timezone
from email.message import EmailMessage
from pathlib import Path
from urllib.parse import urlsplit

from flask import Flask, Response, flash, redirect, render_template, request, session, url_for
from dotenv import load_dotenv
from werkzeug.utils import secure_filename

ROOT = Path(__file__).resolve().parent
load_dotenv(ROOT / ".env")
INSTANCE = ROOT / "instance"
UPLOADS = INSTANCE / "uploads"
DB_PATH = INSTANCE / "outreach.sqlite3"
OAUTH_SCOPES = [
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/gmail.metadata",
]
MAX_UPLOAD = 12 * 1024 * 1024
SEND_INTERVAL = 180
DAILY_SAFETY_LIMIT = 100
EMAIL_RE = re.compile(r"(?<![\w.+-])[\w.!#$%&'*+/=?^_`{|}~-]+@(?:[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?\.)+[A-Za-z]{2,63}(?![\w.-])")
_worker_guard = threading.Lock()
_worker: threading.Thread | None = None


def db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, timeout=15)
    if DB_PATH.exists():
        DB_PATH.chmod(0o600)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys=ON")
    conn.execute("PRAGMA busy_timeout=15000")
    return conn


def init_db() -> None:
    INSTANCE.mkdir(mode=0o700, exist_ok=True)
    UPLOADS.mkdir(mode=0o700, exist_ok=True)
    INSTANCE.chmod(0o700)
    UPLOADS.chmod(0o700)
    with db() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS recipients(
          email TEXT PRIMARY KEY, source TEXT NOT NULL DEFAULT '', added_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS suppressions(
          email TEXT PRIMARY KEY, added_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS templates(
          id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE,
          subject TEXT NOT NULL, body TEXT NOT NULL, updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS campaigns(
          id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL, subject TEXT NOT NULL, body TEXT NOT NULL,
          resume_path TEXT NOT NULL, status TEXT NOT NULL, dry_run INTEGER NOT NULL,
          created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP, updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
          note TEXT NOT NULL DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS campaign_recipients(
          id INTEGER PRIMARY KEY AUTOINCREMENT, campaign_id INTEGER NOT NULL REFERENCES campaigns(id),
          email TEXT NOT NULL, status TEXT NOT NULL, detail TEXT NOT NULL DEFAULT '',
          attempts INTEGER NOT NULL DEFAULT 0, sent_at TEXT, UNIQUE(campaign_id,email)
        );
        CREATE TABLE IF NOT EXISTS send_log(
          id INTEGER PRIMARY KEY AUTOINCREMENT, campaign_id INTEGER NOT NULL, email TEXT NOT NULL DEFAULT '',
          event TEXT NOT NULL, detail TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS oauth_flows(
          state TEXT PRIMARY KEY, code_verifier TEXT NOT NULL, created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        """)
        # A request interrupted by a process restart may already have reached Gmail.
        c.execute("""UPDATE campaign_recipients SET status='uncertain',
          detail='App restarted during send; check Gmail Sent before taking action.'
          WHERE status='sending'""")
        c.execute("""UPDATE campaigns SET status='paused', note='App restarted; review the log before resuming.',
          updated_at=CURRENT_TIMESTAMP WHERE status='running'""")


def parse_recipients(data: bytes, suffix: str) -> tuple[list[str], int, int]:
    text = data.decode("utf-8-sig", errors="replace")
    addresses: list[str] = []
    seen: set[str] = set()
    invalid = duplicates = 0

    def consume(value: object, strict: bool = False) -> None:
        nonlocal invalid, duplicates
        if value is None or not str(value).strip() or str(value).strip().lower() == "nan":
            return
        candidates = EMAIL_RE.findall(str(value))
        if not candidates:
            if strict or "@" in str(value):
                invalid += 1
            return
        for item in candidates:
            email = item.strip(".,;:<>[](){}").lower()
            local, _, domain = email.rpartition("@")
            if len(email) > 254 or len(local) > 64 or not domain:
                invalid += 1
            elif email in seen:
                duplicates += 1
            else:
                seen.add(email)
                addresses.append(email)

    if suffix == ".txt":
        for line in text.splitlines():
            consume(line, strict=True)
    elif suffix == ".csv":
        try:
            dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        rows = list(csv.reader(io.StringIO(text), dialect))
        headers = [str(x).strip().lower() for x in rows[0]] if rows else []
        email_columns = {
            i for i, value in enumerate(headers)
            if value in {"email", "e-mail", "email address", "e-mail address", "address"}
        }
        has_email_header = bool(email_columns)
        for row_index, row in enumerate(rows):
            for col_index, item in enumerate(row):
                consume(item, strict=(not has_email_header or
                                      (row_index > 0 and col_index in email_columns)))
    elif suffix == ".xlsx":
        from openpyxl import load_workbook
        book = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        for sheet in book.worksheets:
            rows = sheet.iter_rows(values_only=True)
            rows = list(rows)
            headers = [str(x).strip().lower() if x is not None else "" for x in rows[0]] if rows else []
            email_columns = {i for i, value in enumerate(headers)
                             if value in {"email", "e-mail", "email address", "e-mail address", "address"}}
            has_email_header = bool(email_columns)
            for row_index, row in enumerate(rows):
                for col_index, item in enumerate(row):
                    consume(item, strict=(not has_email_header or
                                          (row_index > 0 and col_index in email_columns)))
        book.close()
    elif suffix == ".xls":
        import pandas as pd
        book = pd.ExcelFile(io.BytesIO(data))
        for sheet in book.sheet_names:
            rows = list(pd.read_excel(book, sheet_name=sheet, header=None).itertuples(index=False, name=None))
            headers = [str(x).strip().lower() if x is not None else "" for x in rows[0]] if rows else []
            email_columns = {i for i, value in enumerate(headers)
                             if value in {"email", "e-mail", "email address", "e-mail address", "address"}}
            has_email_header = bool(email_columns)
            for row_index, row in enumerate(rows):
                for col_index, item in enumerate(row):
                    consume(item, strict=(not has_email_header or
                                          (row_index > 0 and col_index in email_columns)))
    else:
        raise ValueError("File type must be .xlsx, .xls, .csv, or .txt.")
    return addresses, duplicates, invalid


def credentials():
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    token_file = INSTANCE / "token.json"
    if not token_file.exists():
        return None
    creds = Credentials.from_authorized_user_file(str(token_file), OAUTH_SCOPES)
    if creds.expired and creds.refresh_token:
        creds.refresh(Request())
        token_file.write_text(creds.to_json(), encoding="utf-8")
        token_file.chmod(0o600)
    return creds if creds.valid else None


def gmail_service():
    from googleapiclient.discovery import build
    creds = credentials()
    if creds is None:
        raise RuntimeError("Connect Gmail before starting a live campaign.")
    return build("gmail", "v1", credentials=creds, cache_discovery=False)


def oauth_flow(redirect_uri: str, state: str | None = None,
               code_verifier: str | None = None):
    from google_auth_oauthlib.flow import Flow

    client_id = os.environ.get("GOOGLE_CLIENT_ID", "").strip()
    client_secret = os.environ.get("GOOGLE_CLIENT_SECRET", "").strip()
    if bool(client_id) != bool(client_secret):
        raise ValueError("Set both GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET in your local .env file.")
    if client_id and client_secret:
        config = {
            "web": {
                "client_id": client_id,
                "client_secret": client_secret,
                "auth_uri": "https://accounts.google.com/o/oauth2/auth",
                "token_uri": "https://oauth2.googleapis.com/token",
                "redirect_uris": [redirect_uri],
            }
        }
        flow = Flow.from_client_config(
            config,
            scopes=OAUTH_SCOPES,
            state=state,
            code_verifier=code_verifier,
            autogenerate_code_verifier=code_verifier is None,
        )
    else:
        client_file = os.environ.get("GOOGLE_OAUTH_CLIENT_FILE", "credentials.json")
        if not Path(client_file).is_file():
            raise ValueError(
                "Configure GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET in .env, "
                "or provide a Google OAuth client JSON via GOOGLE_OAUTH_CLIENT_FILE."
            )
        flow = Flow.from_client_secrets_file(
            client_file,
            scopes=OAUTH_SCOPES,
            state=state,
            code_verifier=code_verifier,
            autogenerate_code_verifier=code_verifier is None,
        )
    flow.redirect_uri = redirect_uri
    return flow


@contextmanager
def allow_loopback_oauth_http(redirect_uri: str):
    parsed = urlsplit(redirect_uri)
    if parsed.scheme != "http" or parsed.hostname not in {"127.0.0.1", "localhost", "::1"}:
        raise ValueError("OAuth over HTTP is allowed only for a local loopback callback.")
    previous = os.environ.get("OAUTHLIB_INSECURE_TRANSPORT")
    os.environ["OAUTHLIB_INSECURE_TRANSPORT"] = "1"
    try:
        yield
    finally:
        if previous is None:
            os.environ.pop("OAUTHLIB_INSECURE_TRANSPORT", None)
        else:
            os.environ["OAUTHLIB_INSECURE_TRANSPORT"] = previous


def make_message(address: str, subject: str, body: str, pdf_path: str) -> dict[str, str]:
    msg = EmailMessage()
    msg["To"] = address
    msg["Subject"] = subject
    msg.set_content(body)
    path = Path(pdf_path)
    if path.suffix.lower() != ".pdf":
        raise ValueError("Attachment must be a PDF.")
    msg.add_attachment(path.read_bytes(), maintype="application", subtype="pdf", filename=path.name)
    return {"raw": base64.urlsafe_b64encode(msg.as_bytes()).decode("ascii")}


def log_event(c: sqlite3.Connection, campaign_id: int, email: str, event: str, detail: str = "") -> None:
    c.execute("INSERT INTO send_log(campaign_id,email,event,detail) VALUES(?,?,?,?)",
              (campaign_id, email, event, detail[:1000]))


def run_campaign(campaign_id: int) -> None:
    service = None
    try:
        with db() as c:
            campaign = c.execute("SELECT * FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
            if not campaign or campaign["status"] != "running":
                return

        while True:
            with db() as c:
                campaign = c.execute("SELECT * FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
                if not campaign or campaign["status"] != "running":
                    return
                sent_today = c.execute(
                    "SELECT COUNT(*) FROM campaign_recipients WHERE status='sent' "
                    "AND julianday(sent_at)>=julianday('now','-24 hours')"
                ).fetchone()[0]
                if not campaign["dry_run"] and sent_today >= DAILY_SAFETY_LIMIT:
                    note = (
                        f"Local rolling 24-hour safety limit ({DAILY_SAFETY_LIMIT}) reached. "
                        "Resume after the window passes and review the recipient list."
                    )
                    c.execute("UPDATE campaigns SET status='paused',note=?,updated_at=CURRENT_TIMESTAMP WHERE id=?",
                              (note, campaign_id))
                    log_event(c, campaign_id, "", "paused", note)
                    return
                row = c.execute("""SELECT * FROM campaign_recipients
                  WHERE campaign_id=? AND status='pending' ORDER BY id LIMIT 1""", (campaign_id,)).fetchone()
                if not row:
                    c.execute("UPDATE campaigns SET status='completed',note='',updated_at=CURRENT_TIMESTAMP WHERE id=?",
                              (campaign_id,))
                    log_event(c, campaign_id, "", "completed", "All recipients processed.")
                    return
                email = row["email"]
                if c.execute("SELECT 1 FROM suppressions WHERE email=?", (email,)).fetchone():
                    c.execute("""UPDATE campaign_recipients SET status='skipped',
                      detail='Added to suppression list before send.' WHERE id=?""", (row["id"],))
                    log_event(c, campaign_id, email, "suppressed", "Added to suppression list before send.")
                    continue
                if campaign["dry_run"]:
                    c.execute("UPDATE campaign_recipients SET status='skipped',detail='Dry run; nothing sent.' WHERE id=?",
                              (row["id"],))
                    log_event(c, campaign_id, email, "dry_run", "No message sent.")
                    continue
                c.execute("UPDATE campaign_recipients SET status='sending',attempts=attempts+1 WHERE id=?", (row["id"],))
                subject, body, resume_path = campaign["subject"], campaign["body"], campaign["resume_path"]

            delivered = False
            if service is None:
                service = gmail_service()
            for attempt in range(3):
                try:
                    service.users().messages().send(
                        userId="me", body=make_message(email, subject, body, resume_path)
                    ).execute()
                    delivered = True
                    break
                except Exception as exc:
                    status = getattr(getattr(exc, "resp", None), "status", None)
                    reason = str(exc)[:700]
                    lower = reason.lower()
                    with db() as c:
                        if status in (403, 429) and any(k in lower for k in ("quota", "rate", "daily", "limit", "userlimit")):
                            c.execute("""UPDATE campaign_recipients SET status='pending',detail=?
                              WHERE campaign_id=? AND email=?""", ("Gmail quota/rate limit; resume after review.", campaign_id, email))
                            note = "Gmail quota or rate limit reached. Campaign paused; review before resuming."
                            c.execute("UPDATE campaigns SET status='paused',note=?,updated_at=CURRENT_TIMESTAMP WHERE id=?",
                                      (note, campaign_id))
                            log_event(c, campaign_id, email, "quota_paused", reason)
                            return
                        if status == 429:
                            if attempt < 2:
                                log_event(c, campaign_id, email, "retry", f"HTTP {status}, attempt {attempt + 1}")
                                time.sleep(2**attempt)
                                continue
                            c.execute("""UPDATE campaign_recipients SET status='pending',detail=?
                              WHERE campaign_id=? AND email=?""",
                              ("Rate limited by Gmail; safe to resume after review.", campaign_id, email))
                            note = "Gmail rate limit persisted after retries. Campaign paused; resume later."
                            c.execute("UPDATE campaigns SET status='paused',note=?,updated_at=CURRENT_TIMESTAMP WHERE id=?",
                                      (note, campaign_id))
                            log_event(c, campaign_id, email, "rate_limit_paused", reason)
                            return
                        if status in (500, 502, 503, 504):
                            c.execute("""UPDATE campaign_recipients SET status='uncertain',detail=?
                              WHERE campaign_id=? AND email=?""",
                              ("Gmail returned a server error; check Sent before any retry.", campaign_id, email))
                            note = "Gmail server response was ambiguous. Check Gmail Sent before continuing."
                            c.execute("UPDATE campaigns SET status='paused',note=?,updated_at=CURRENT_TIMESTAMP WHERE id=?",
                                      (note, campaign_id))
                            log_event(c, campaign_id, email, "uncertain", reason)
                            return
                        if status is None:
                            c.execute("""UPDATE campaign_recipients SET status='uncertain',detail=?
                              WHERE campaign_id=? AND email=?""",
                              ("Delivery outcome unknown; check Gmail Sent. Never retry automatically.", campaign_id, email))
                            note = "Delivery outcome uncertain. Check Gmail Sent before continuing."
                            c.execute("UPDATE campaigns SET status='paused',note=?,updated_at=CURRENT_TIMESTAMP WHERE id=?",
                                      (note, campaign_id))
                            log_event(c, campaign_id, email, "uncertain", reason)
                            return
                        c.execute("""UPDATE campaign_recipients SET status='failed',detail=?
                          WHERE campaign_id=? AND email=?""", (reason, campaign_id, email))
                        log_event(c, campaign_id, email, "failed", reason)
                        break
            if delivered:
                with db() as c:
                    c.execute("""UPDATE campaign_recipients SET status='sent',detail='',sent_at=?
                      WHERE campaign_id=? AND email=?""",
                      (datetime.now(timezone.utc).isoformat(timespec="seconds"), campaign_id, email))
                    log_event(c, campaign_id, email, "sent")
                time.sleep(SEND_INTERVAL)
    except Exception as exc:
        with db() as c:
            c.execute("""UPDATE campaigns SET status='paused',note=?,updated_at=CURRENT_TIMESTAMP
              WHERE id=? AND status='running'""", (f"Worker stopped: {str(exc)[:700]}", campaign_id))
            log_event(c, campaign_id, "", "worker_error", str(exc))


def launch_worker(campaign_id: int) -> bool:
    global _worker
    with _worker_guard:
        if _worker and _worker.is_alive():
            return False
        _worker = threading.Thread(target=run_campaign, args=(campaign_id,), daemon=True)
        _worker.start()
        return True


def create_app() -> Flask:
    app = Flask(__name__, instance_path=str(INSTANCE))
    INSTANCE.mkdir(exist_ok=True)
    UPLOADS.mkdir(exist_ok=True)
    key_path = INSTANCE / "secret_key"
    if not key_path.exists():
        key_path.write_text(secrets.token_hex(32), encoding="utf-8")
        key_path.chmod(0o600)
    app.secret_key = os.environ.get("FLASK_SECRET_KEY") or key_path.read_text(encoding="utf-8")
    app.config.update(MAX_CONTENT_LENGTH=MAX_UPLOAD, SESSION_COOKIE_HTTPONLY=True,
                      SESSION_COOKIE_SAMESITE="Lax")
    init_db()

    @app.before_request
    def csrf_token():
        session.setdefault("csrf", secrets.token_urlsafe(24))

    def check_csrf():
        if request.form.get("csrf") != session.get("csrf"):
            raise ValueError("Form expired; reload the page and retry.")

    @app.get("/")
    def index():
        with db() as c:
            counts = {k: 0 for k in ("sent", "pending", "failed", "skipped", "uncertain", "sending")}
            latest = c.execute("SELECT * FROM campaigns ORDER BY id DESC LIMIT 1").fetchone()
            if latest:
                for row in c.execute("SELECT status,COUNT(*) n FROM campaign_recipients WHERE campaign_id=? GROUP BY status",
                                     (latest["id"],)):
                    counts[row["status"]] = row["n"]
                logs = c.execute("SELECT * FROM send_log WHERE campaign_id=? ORDER BY id DESC LIMIT 20",
                                 (latest["id"],)).fetchall()
                recipients = c.execute("SELECT * FROM campaign_recipients WHERE campaign_id=? ORDER BY id LIMIT 150",
                                       (latest["id"],)).fetchall()
            else:
                logs, recipients = [], []
            total_recipients = c.execute("SELECT COUNT(*) FROM recipients").fetchone()[0]
            eligible_recipients = c.execute("""SELECT COUNT(*) FROM recipients r
              WHERE NOT EXISTS (SELECT 1 FROM suppressions s WHERE s.email=r.email)
              AND NOT EXISTS (SELECT 1 FROM campaign_recipients cr JOIN campaigns old ON old.id=cr.campaign_id
                WHERE cr.email=r.email AND cr.status IN ('sent','uncertain','sending'))""").fetchone()[0]
            suppressions = c.execute("SELECT COUNT(*) FROM suppressions").fetchone()[0]
            preview = c.execute("SELECT email,source FROM recipients ORDER BY email").fetchall()
            campaigns = c.execute("SELECT id,name,status,created_at FROM campaigns ORDER BY id DESC LIMIT 20").fetchall()
            templates = c.execute("SELECT id,name,subject,body FROM templates ORDER BY name").fetchall()
        n = sum(counts.values())
        progress = round((counts["sent"] + counts["failed"] + counts["skipped"] + counts["uncertain"]) * 100 / n) if n else 0
        connected = False
        try:
            connected = credentials() is not None
        except Exception:
            connected = False
        return render_template("index.html", counts=counts, campaign=latest, logs=logs, recipients=recipients,
                               total=n, progress=progress, total_recipients=total_recipients,
                               eligible_recipients=eligible_recipients,
                               suppressions=suppressions, preview=preview, campaigns=campaigns,
                               templates=templates, csrf=session["csrf"], resume_name=session.get("resume_name"),
                               live_enabled=os.environ.get("ENABLE_GMAIL_SENDING") == "1",
                               send_interval=SEND_INTERVAL, daily_limit=DAILY_SAFETY_LIMIT,
                               gmail_connected=connected)

    @app.post("/recipients/import")
    def import_recipients():
        try:
            check_csrf()
            upload = request.files.get("recipient_file")
            if not upload or not upload.filename:
                raise ValueError("Choose a recipient list file.")
            name = secure_filename(upload.filename)
            addresses, duplicates, invalid = parse_recipients(upload.read(), Path(name).suffix.lower())
            source = Path(name).name
            with db() as c:
                before = c.total_changes
                c.executemany("INSERT OR IGNORE INTO recipients(email,source) VALUES(?,?)",
                              [(email, source) for email in addresses])
                added = c.total_changes - before
            removed = len(addresses) - added
            session["import_summary"] = {"valid": added, "duplicates": duplicates + removed, "invalid": invalid}
            flash(f"Added {added} valid recipients; {duplicates + removed} duplicates; {invalid} invalid entries.", "success")
        except Exception as exc:
            flash(str(exc), "error")
        return redirect(url_for("index"))

    @app.post("/recipients/remove")
    def remove_recipient():
        try:
            check_csrf()
            email = request.form.get("email", "").lower().strip()
            with db() as c:
                c.execute("DELETE FROM recipients WHERE email=?", (email,))
            flash(f"Removed {email}.", "success")
        except Exception as exc:
            flash(str(exc), "error")
        return redirect(url_for("index"))

    @app.post("/recipients/clear")
    def clear_recipients():
        try:
            check_csrf()
            with db() as c:
                if c.execute("SELECT COUNT(*) FROM campaigns WHERE status='running'").fetchone()[0]:
                    raise ValueError("Pause or stop the active campaign before clearing recipients.")
                c.execute("DELETE FROM recipients")
            flash("Recipient list cleared.", "success")
        except Exception as exc:
            flash(str(exc), "error")
        return redirect(url_for("index"))

    @app.post("/resume")
    def upload_resume():
        try:
            check_csrf()
            upload = request.files.get("resume")
            if not upload or Path(upload.filename or "").suffix.lower() != ".pdf":
                raise ValueError("Select a PDF resume.")
            if not upload.stream.read(5).startswith(b"%PDF-"):
                raise ValueError("The selected file does not look like a PDF.")
            upload.stream.seek(0)
            path = UPLOADS / f"{secrets.token_hex(8)}-{secure_filename(upload.filename) or 'resume.pdf'}"
            upload.save(path)
            path.chmod(0o600)
            if not path.stat().st_size:
                path.unlink(missing_ok=True)
                raise ValueError("The PDF is empty.")
            session["resume_path"], session["resume_name"] = str(path), path.name.split("-", 1)[-1]
            flash("Resume uploaded.", "success")
        except Exception as exc:
            flash(str(exc), "error")
        return redirect(url_for("index"))

    @app.post("/templates/save")
    def save_template():
        try:
            check_csrf()
            name = request.form.get("template_name", "").strip()
            subject = request.form.get("subject", "").strip()
            body = request.form.get("body", "")
            if not name or not subject or not body.strip():
                raise ValueError("Enter a template name, subject, and email body.")
            with db() as c:
                c.execute("""INSERT INTO templates(name,subject,body) VALUES(?,?,?)
                  ON CONFLICT(name) DO UPDATE SET subject=excluded.subject,body=excluded.body,
                  updated_at=CURRENT_TIMESTAMP""", (name, subject, body))
            flash("Template saved.", "success")
        except Exception as exc:
            flash(str(exc), "error")
        return redirect(url_for("index"))

    @app.post("/templates/<int:template_id>/delete")
    def delete_template(template_id: int):
        try:
            check_csrf()
            with db() as c:
                c.execute("DELETE FROM templates WHERE id=?", (template_id,))
            flash("Template deleted.", "success")
        except Exception as exc:
            flash(str(exc), "error")
        return redirect(url_for("index"))

    @app.post("/suppressions/add")
    def add_suppression():
        try:
            check_csrf()
            email = request.form.get("email", "").strip().lower()
            if not EMAIL_RE.fullmatch(email):
                raise ValueError("Enter a valid email address.")
            with db() as c:
                c.execute("INSERT OR IGNORE INTO suppressions(email) VALUES(?)", (email,))
            flash(f"{email} added to do-not-contact list.", "success")
        except Exception as exc:
            flash(str(exc), "error")
        return redirect(url_for("index"))

    @app.post("/oauth/start")
    def oauth_start():
        try:
            check_csrf()
            redirect_uri = url_for("oauth_callback", _external=True)
            flow = oauth_flow(redirect_uri)
            with allow_loopback_oauth_http(redirect_uri):
                auth_url, state = flow.authorization_url(access_type="offline", include_granted_scopes="true",
                                                         prompt="consent")
            if not flow.code_verifier:
                raise RuntimeError("OAuth did not generate a PKCE verifier.")
            with db() as c:
                c.execute("DELETE FROM oauth_flows WHERE created_at < datetime('now','-15 minutes')")
                c.execute(
                    "INSERT OR REPLACE INTO oauth_flows(state,code_verifier) VALUES(?,?)",
                    (state, flow.code_verifier),
                )
            session["oauth_state"] = state
            return redirect(auth_url)
        except Exception as exc:
            flash(str(exc), "error")
            return redirect(url_for("index"))

    @app.get("/oauth/callback")
    def oauth_callback():
        try:
            state = session.get("oauth_state")
            if not state or request.args.get("state") != state:
                raise ValueError("OAuth state validation failed.")
            with db() as c:
                saved_flow = c.execute(
                    "SELECT code_verifier FROM oauth_flows WHERE state=? "
                    "AND created_at >= datetime('now','-15 minutes')",
                    (state,),
                ).fetchone()
                c.execute("DELETE FROM oauth_flows WHERE state=?", (state,))
            if saved_flow is None:
                raise ValueError("OAuth session expired; click Connect Gmail and authorize again.")
            flow = oauth_flow(
                url_for("oauth_callback", _external=True),
                state=state,
                code_verifier=saved_flow["code_verifier"],
            )
            with allow_loopback_oauth_http(flow.redirect_uri):
                flow.fetch_token(authorization_response=request.url)
            token = INSTANCE / "token.json"
            token.write_text(flow.credentials.to_json(), encoding="utf-8")
            token.chmod(0o600)
            session.pop("oauth_state", None)
            flash("Gmail connected. Live sending is still controlled by ENABLE_GMAIL_SENDING.", "success")
        except Exception as exc:
            flash(f"Gmail connection failed: {exc}", "error")
        return redirect(url_for("index"))

    @app.post("/oauth/test")
    def oauth_test():
        try:
            check_csrf()
            profile = gmail_service().users().getProfile(userId="me").execute()
            address = profile.get("emailAddress")
            if not address:
                raise RuntimeError("Gmail returned no account address.")
            session["gmail_tested"] = True
            flash(f"Gmail connection test succeeded for {address}. No email was sent.", "success")
        except Exception as exc:
            session["gmail_tested"] = False
            flash(f"Gmail connection test failed: {exc}", "error")
        return redirect(url_for("index"))

    @app.post("/campaign/start")
    def start_campaign():
        try:
            check_csrf()
            if request.form.get("confirm") != "yes":
                raise ValueError("Confirm the campaign summary first.")
            name = request.form.get("campaign_name", "").strip() or "Outreach campaign"
            subject = request.form.get("subject", "").strip()
            body = request.form.get("body", "").replace("\r\n", "\n").replace("\r", "\n")
            resume_path = session.get("resume_path", "")
            if not subject or len(subject) > 200:
                raise ValueError("Enter a subject of at most 200 characters.")
            if not body.strip():
                raise ValueError("Enter an email body.")
            if not resume_path or not Path(resume_path).is_file():
                raise ValueError("Upload your PDF resume first.")
            live = os.environ.get("ENABLE_GMAIL_SENDING") == "1"
            if live and not credentials():
                raise ValueError("Connect Gmail before starting a live campaign.")
            if live:
                profile = gmail_service().users().getProfile(userId="me").execute()
                if not profile.get("emailAddress"):
                    raise ValueError("Gmail connection test failed; no email was sent.")
            with db() as c:
                if c.execute("SELECT 1 FROM campaigns WHERE status='running'").fetchone():
                    raise ValueError("A campaign is already running.")
                addrs = c.execute("SELECT email FROM recipients ORDER BY email").fetchall()
                if not addrs:
                    raise ValueError("Import recipients before starting a campaign.")
                c.execute("""INSERT INTO campaigns(name,subject,body,resume_path,status,dry_run)
                  VALUES(?,?,?,?, 'running', ?)""", (name, subject, body, resume_path, int(not live)))
                campaign_id = c.execute("SELECT last_insert_rowid()").fetchone()[0]
                for recipient in addrs:
                    email = recipient["email"]
                    suppressed = c.execute("SELECT 1 FROM suppressions WHERE email=?", (email,)).fetchone()
                    sent_before = c.execute("""SELECT 1 FROM campaign_recipients
                      WHERE email=? AND status IN ('sent','uncertain','sending') LIMIT 1""", (email,)).fetchone()
                    status = "skipped" if suppressed or sent_before else "pending"
                    detail = ("Suppressed; do not contact." if suppressed else
                              "Previously sent or delivery uncertain; duplicate prevented." if sent_before else "")
                    c.execute("INSERT INTO campaign_recipients(campaign_id,email,status,detail) VALUES(?,?,?,?)",
                              (campaign_id, email, status, detail))
                log_event(c, campaign_id, "", "started", "Dry run; no email sent." if not live else "Campaign started.")
            if not launch_worker(campaign_id):
                with db() as c:
                    c.execute("UPDATE campaigns SET status='paused',note='Another worker active.' WHERE id=?",
                              (campaign_id,))
                raise ValueError("A campaign worker is active; this campaign was paused.")
            flash("Dry run started; no email was sent." if not live else "Live campaign started.", "success")
        except Exception as exc:
            flash(str(exc), "error")
        return redirect(url_for("index"))

    @app.post("/campaign/<int:campaign_id>/control")
    def campaign_control(campaign_id: int):
        try:
            check_csrf()
            action = request.form.get("action")
            with db() as c:
                campaign = c.execute("SELECT * FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
                if not campaign:
                    raise ValueError("Campaign not found.")
                if action == "pause" and campaign["status"] == "running":
                    c.execute("UPDATE campaigns SET status='paused',note='Paused by user.' WHERE id=?", (campaign_id,))
                elif action == "stop" and campaign["status"] in ("running", "paused"):
                    c.execute("UPDATE campaigns SET status='stopped',note='Stopped by user.' WHERE id=?", (campaign_id,))
                elif action == "resume" and campaign["status"] == "paused":
                    c.execute("UPDATE campaigns SET status='running',note='' WHERE id=?", (campaign_id,))
                else:
                    raise ValueError("That action is not available.")
            if action == "resume" and not launch_worker(campaign_id):
                with db() as c:
                    c.execute("UPDATE campaigns SET status='paused',note='Another worker active.' WHERE id=?",
                              (campaign_id,))
                raise ValueError("A campaign worker is already active.")
            flash(f"Campaign {action} requested.", "success")
        except Exception as exc:
            flash(str(exc), "error")
        return redirect(url_for("index"))

    @app.get("/campaign/<int:campaign_id>/export.csv")
    def export_campaign(campaign_id: int):
        with db() as c:
            rows = c.execute("""SELECT email,status,sent_at,detail,attempts FROM campaign_recipients
              WHERE campaign_id=? ORDER BY id""", (campaign_id,)).fetchall()
        if not rows:
            return "Campaign not found or has no recipients.", 404
        output = io.StringIO()
        writer = csv.writer(output)
        writer.writerow(["email", "status", "sent_at", "detail", "attempts"])
        writer.writerows([tuple(row) for row in rows])
        return Response(output.getvalue(), mimetype="text/csv",
                        headers={"Content-Disposition": f"attachment; filename=campaign-{campaign_id}.csv"})

    @app.get("/recipients/export.csv")
    def export_recipients():
        with db() as c:
            rows = c.execute("SELECT email,source,added_at FROM recipients ORDER BY email").fetchall()
        output = io.StringIO()
        writer = csv.writer(output)
        writer.writerow(["email", "source", "added_at"])
        writer.writerows([tuple(row) for row in rows])
        return Response(output.getvalue(), mimetype="text/csv",
                        headers={"Content-Disposition": "attachment; filename=recipients.csv"})

    @app.get("/campaign/<int:campaign_id>")
    def campaign_detail(campaign_id: int):
        with db() as c:
            campaign = c.execute("SELECT * FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
            rows = c.execute("SELECT * FROM campaign_recipients WHERE campaign_id=? ORDER BY id",
                             (campaign_id,)).fetchall()
            logs = c.execute("SELECT * FROM send_log WHERE campaign_id=? ORDER BY id DESC",
                             (campaign_id,)).fetchall()
        if campaign is None:
            return "Campaign not found", 404
        return render_template("campaign.html", campaign=campaign, recipients=rows, logs=logs, csrf=session["csrf"])

    return app


app = create_app()

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", "5000")), debug=False)
