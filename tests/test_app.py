import base64
import io
import os
from email import message_from_bytes
from email.policy import default

import pytest
from openpyxl import Workbook

import app as outreach


@pytest.fixture
def local_app(tmp_path, monkeypatch):
    monkeypatch.setattr(outreach, "INSTANCE", tmp_path / "instance")
    monkeypatch.setattr(outreach, "UPLOADS", tmp_path / "instance" / "uploads")
    monkeypatch.setattr(outreach, "DB_PATH", tmp_path / "instance" / "outreach.sqlite3")
    monkeypatch.setenv("ENABLE_GMAIL_SENDING", "0")
    outreach.init_db()
    application = outreach.create_app()
    application.config.update(TESTING=True)
    return application


def test_csv_import_extraction_dedupes_and_counts_invalid():
    contents = b"Name,Email\r\nA,Person@Example.com\r\nB,person@example.com\r\nC,not-an-email\r\n"
    addresses, duplicates, invalid = outreach.parse_recipients(contents, ".csv")
    assert addresses == ["person@example.com"]
    assert duplicates == 1
    assert invalid == 1


def test_txt_and_xlsx_recipient_imports():
    txt, dup, invalid = outreach.parse_recipients(
        b"one@example.org\nbad\nTWO@example.org\n", ".txt"
    )
    assert txt == ["one@example.org", "two@example.org"]
    assert (dup, invalid) == (0, 1)

    book = Workbook()
    sheet = book.active
    sheet.append(["Email"])
    sheet.append(["first@example.org"])
    sheet.append(["first@example.org"])
    sheet.append(["invalid"])
    buffer = io.BytesIO()
    book.save(buffer)
    excel, dup, invalid = outreach.parse_recipients(buffer.getvalue(), ".xlsx")
    assert excel == ["first@example.org"]
    assert dup == invalid == 1


def test_message_has_one_to_no_cc_bcc_and_pdf_attachment(tmp_path):
    resume = tmp_path / "resume.pdf"
    resume.write_bytes(b"%PDF-1.4\nsample")
    payload = outreach.make_message("one@example.org", "Application", "Hi team,\n\nMy exact body.", str(resume))
    parsed = message_from_bytes(
        base64.urlsafe_b64decode(payload["raw"]), policy=default
    )
    assert parsed["To"] == "one@example.org"
    assert parsed["Cc"] is None
    assert parsed["Bcc"] is None
    assert parsed.get_body(preferencelist=("plain",)).get_content() == "Hi team,\n\nMy exact body.\n"
    attachments = list(parsed.iter_attachments())
    assert len(attachments) == 1
    assert attachments[0].get_filename() == "resume.pdf"
    assert attachments[0].get_content() == b"%PDF-1.4\nsample"


def test_dashboard_renders_and_import_route_persists(local_app):
    client = local_app.test_client()
    response = client.get("/")
    assert response.status_code == 200
    with client.session_transaction() as state:
        token = state["csrf"]
    response = client.post(
        "/recipients/import",
        data={
            "csrf": token,
            "recipient_file": (io.BytesIO(b"one@example.org,one@example.org\nbad"), "list.csv"),
        },
        content_type="multipart/form-data",
        follow_redirects=True,
    )
    assert response.status_code == 200
    assert b"1 valid recipients" in response.data
    with outreach.db() as conn:
        assert conn.execute("SELECT COUNT(*) FROM recipients").fetchone()[0] == 1


def test_env_oauth_client_config_builds_flow_without_exposing_values(monkeypatch):
    monkeypatch.setenv("GOOGLE_CLIENT_ID", "local-test-client-id")
    monkeypatch.setenv("GOOGLE_CLIENT_SECRET", "local-test-secret")
    redirect_uri = "http://127.0.0.1:5000/oauth/callback"
    flow = outreach.oauth_flow(redirect_uri)
    with outreach.allow_loopback_oauth_http(redirect_uri):
        authorization_url, state = flow.authorization_url()
    assert authorization_url.startswith("https://accounts.google.com/")
    assert state
    assert "local-test-secret" not in authorization_url


def test_oauth_http_exception_is_limited_to_loopback(monkeypatch):
    before = os.environ.get("OAUTHLIB_INSECURE_TRANSPORT")
    with pytest.raises(ValueError, match="loopback"):
        with outreach.allow_loopback_oauth_http("http://example.org/callback"):
            pass
    assert os.environ.get("OAUTHLIB_INSECURE_TRANSPORT") == before


def test_oauth_start_creates_google_authorization_redirect(local_app, monkeypatch):
    monkeypatch.setenv("GOOGLE_CLIENT_ID", "local-test-client-id")
    monkeypatch.setenv("GOOGLE_CLIENT_SECRET", "local-test-secret")
    client = local_app.test_client()
    with client.session_transaction() as state:
        state["csrf"] = "test-token"
    response = client.post("/oauth/start", data={"csrf": "test-token"})
    assert response.status_code == 302
    assert response.headers["Location"].startswith("https://accounts.google.com/")
    assert "local-test-secret" not in response.headers["Location"]
    with client.session_transaction() as state:
        oauth_state = state["oauth_state"]
        assert "oauth_code_verifier" not in state
    with outreach.db() as conn:
        saved = conn.execute(
            "SELECT code_verifier FROM oauth_flows WHERE state=?", (oauth_state,)
        ).fetchone()
    assert saved is not None
    assert len(saved["code_verifier"]) >= 43


def test_oauth_callback_restores_saved_pkce_verifier(local_app, monkeypatch):
    seen = {}

    class MockCredentials:
        def to_json(self):
            return '{"mock": true}'

    class MockFlow:
        redirect_uri = "http://localhost/oauth/callback"
        credentials = MockCredentials()

        def fetch_token(self, **kwargs):
            seen["authorization_response"] = kwargs["authorization_response"]

    def fake_oauth_flow(redirect_uri, state=None, code_verifier=None):
        seen["redirect_uri"] = redirect_uri
        seen["state"] = state
        seen["code_verifier"] = code_verifier
        return MockFlow()

    monkeypatch.setattr(outreach, "oauth_flow", fake_oauth_flow)
    with outreach.db() as conn:
        conn.execute(
            "INSERT INTO oauth_flows(state,code_verifier) VALUES('flow-state','saved-verifier')"
        )
    client = local_app.test_client()
    with client.session_transaction() as state:
        state["oauth_state"] = "flow-state"
    response = client.get("/oauth/callback?state=flow-state&code=mock-code", follow_redirects=True)
    assert response.status_code == 200
    assert seen["state"] == "flow-state"
    assert seen["code_verifier"] == "saved-verifier"
    assert "code=mock-code" in seen["authorization_response"]
    assert b"Gmail connected" in response.data
    with outreach.db() as conn:
        assert conn.execute("SELECT COUNT(*) FROM oauth_flows").fetchone()[0] == 0


def test_gmail_connection_test_calls_profile_only(local_app, monkeypatch):
    class Request:
        def execute(self):
            return {"emailAddress": "owner@example.org"}

    class Users:
        def getProfile(self, **kwargs):
            assert kwargs == {"userId": "me"}
            return Request()

    class Gmail:
        def users(self):
            return Users()

    monkeypatch.setattr(outreach, "gmail_service", lambda: Gmail())
    client = local_app.test_client()
    with client.session_transaction() as state:
        state["csrf"] = "test-token"
    response = client.post("/oauth/test", data={"csrf": "test-token"}, follow_redirects=True)
    assert b"connection test succeeded" in response.data
    assert b"No email was sent" in response.data


def test_live_campaign_fails_preflight_before_creating_campaign(local_app, tmp_path, monkeypatch):
    monkeypatch.setenv("ENABLE_GMAIL_SENDING", "1")
    monkeypatch.setattr(outreach, "credentials", lambda: object())

    class Request:
        def execute(self):
            raise RuntimeError("mock Gmail connection failure")

    class Users:
        def getProfile(self, **kwargs):
            return Request()

    class Gmail:
        def users(self):
            return Users()

    monkeypatch.setattr(outreach, "gmail_service", lambda: Gmail())
    resume = tmp_path / "resume.pdf"
    resume.write_bytes(b"%PDF-1.4\n")
    with outreach.db() as conn:
        conn.execute("INSERT INTO recipients(email) VALUES('one@example.org')")
    client = local_app.test_client()
    with client.session_transaction() as state:
        state["csrf"] = "test-token"
        state["resume_path"] = str(resume)
        state["resume_name"] = "resume.pdf"
    response = client.post("/campaign/start", data={
        "csrf": "test-token",
        "confirm": "yes",
        "campaign_name": "Preflight test",
        "subject": "Application",
        "body": "Hello recruiters,\n\nMy exact body.",
    }, follow_redirects=True)
    assert b"mock Gmail connection failure" in response.data
    with outreach.db() as conn:
        assert conn.execute("SELECT COUNT(*) FROM campaigns").fetchone()[0] == 0


def test_campaign_requires_one_initial_confirmation_and_dry_runs(local_app, tmp_path, monkeypatch):
    monkeypatch.setattr(outreach, "SEND_INTERVAL", 0)
    monkeypatch.setattr(outreach, "gmail_service", lambda: pytest.fail("No real Gmail call in development mode"))
    resume = tmp_path / "resume.pdf"
    resume.write_bytes(b"%PDF-1.4\n")
    with outreach.db() as conn:
        conn.execute("INSERT INTO recipients(email) VALUES('one@example.org')")

    client = local_app.test_client()
    with client.session_transaction() as state:
        state["csrf"] = "test-token"
        state["resume_path"] = str(resume)
        state["resume_name"] = "resume.pdf"
    payload = {
        "csrf": "test-token",
        "campaign_name": "Dry application",
        "subject": "Application",
        "body": "Dear hiring team,\n\nMy own wording.",
    }
    response = client.post("/campaign/start", data=payload, follow_redirects=True)
    assert b"Confirm the campaign summary first." in response.data
    with outreach.db() as conn:
        assert conn.execute("SELECT COUNT(*) FROM campaigns").fetchone()[0] == 0

    response = client.post("/campaign/start", data={**payload, "confirm": "yes"}, follow_redirects=True)
    assert b"Dry run started" in response.data
    if outreach._worker:
        outreach._worker.join(timeout=3)
    with outreach.db() as conn:
        assert conn.execute("SELECT status FROM campaigns").fetchone()[0] == "completed"
        assert conn.execute("SELECT status FROM campaign_recipients").fetchone()[0] == "skipped"


def test_new_campaign_skips_addresses_sent_in_previous_campaigns(local_app, tmp_path, monkeypatch):
    monkeypatch.setattr(outreach, "SEND_INTERVAL", 0)
    monkeypatch.setattr(outreach, "gmail_service", lambda: pytest.fail("A previous send must be skipped"))
    resume = tmp_path / "resume.pdf"
    resume.write_bytes(b"%PDF-1.4\n")
    with outreach.db() as conn:
        conn.execute(
            "INSERT INTO campaigns(name,subject,body,resume_path,status,dry_run) "
            "VALUES('prior','Old subject','Old body',?,'completed',0)", (str(resume),)
        )
        prior_campaign = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
        conn.execute("INSERT INTO recipients(email) VALUES('sent@example.org')")
        conn.execute(
            "INSERT INTO campaign_recipients(campaign_id,email,status,sent_at) "
            "VALUES(?,?,'sent',CURRENT_TIMESTAMP)",
            (prior_campaign, "sent@example.org"),
        )
    client = local_app.test_client()
    with client.session_transaction() as state:
        state["csrf"] = "test-token"
        state["resume_path"] = str(resume)
        state["resume_name"] = "resume.pdf"
    response = client.post("/campaign/start", data={
        "csrf": "test-token",
        "confirm": "yes",
        "campaign_name": "Repeat attempt",
        "subject": "New subject",
        "body": "Hello again.",
    }, follow_redirects=True)
    assert response.status_code == 200
    if outreach._worker:
        outreach._worker.join(timeout=3)
    with outreach.db() as conn:
        new_row = conn.execute(
            "SELECT status,detail FROM campaign_recipients WHERE campaign_id!=?",
            (prior_campaign,),
        ).fetchone()
    assert new_row["status"] == "skipped"
    assert "Previously sent" in new_row["detail"]


def test_template_saves_body_exactly_without_a_required_greeting(local_app):
    client = local_app.test_client()
    with client.session_transaction() as state:
        state["csrf"] = "test-token"
    original_body = "Hello,\n\nThis is my wording.\n"
    response = client.post("/templates/save", data={
        "csrf": "test-token",
        "template_name": "Plain",
        "subject": "My subject",
        "body": original_body,
    }, follow_redirects=True)
    assert response.status_code == 200
    with outreach.db() as conn:
        saved = conn.execute("SELECT body FROM templates WHERE name='Plain'").fetchone()[0]
    assert saved == original_body


def test_dry_run_never_calls_gmail_and_processes_pending(local_app, tmp_path, monkeypatch):
    monkeypatch.setattr(outreach, "SEND_INTERVAL", 0)
    resume = tmp_path / "resume.pdf"
    resume.write_bytes(b"%PDF-1.4\n")
    with outreach.db() as conn:
        conn.execute(
            "INSERT INTO campaigns(name,subject,body,resume_path,status,dry_run) "
            "VALUES('dry','Subject','Hi team,',?,'running',1)", (str(resume),)
        )
        campaign_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
        conn.execute(
            "INSERT INTO campaign_recipients(campaign_id,email,status) VALUES(?,?, 'pending')",
            (campaign_id, "one@example.org"),
        )
    monkeypatch.setattr(outreach, "gmail_service", lambda: pytest.fail("Gmail must not be called in dry run"))
    outreach.run_campaign(campaign_id)
    with outreach.db() as conn:
        recipient = conn.execute("SELECT status FROM campaign_recipients").fetchone()[0]
        status = conn.execute("SELECT status FROM campaigns").fetchone()[0]
    assert recipient == "skipped"
    assert status == "completed"


def test_successful_send_persists_and_prevents_duplicates(local_app, tmp_path, monkeypatch):
    monkeypatch.setattr(outreach, "SEND_INTERVAL", 0)
    resume = tmp_path / "resume.pdf"
    resume.write_bytes(b"%PDF-1.4\n")
    with outreach.db() as conn:
        conn.execute(
            "INSERT INTO campaigns(name,subject,body,resume_path,status,dry_run) "
            "VALUES('live-mocked','Subject','Hi team,',?,'running',0)", (str(resume),)
        )
        campaign_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
        conn.execute(
            "INSERT INTO campaign_recipients(campaign_id,email,status) VALUES(?,?, 'pending')",
            (campaign_id, "one@example.org"),
        )

    class Send:
        def execute(self):
            return {"id": "mock-message-id"}

    class Messages:
        def send(self, **kwargs):
            assert kwargs["userId"] == "me"
            message = base64.urlsafe_b64decode(kwargs["body"]["raw"])
            assert message_from_bytes(message)["To"] == "one@example.org"
            return Send()

    class Users:
        def messages(self):
            return Messages()

    class Gmail:
        def users(self):
            return Users()

    monkeypatch.setattr(outreach, "gmail_service", lambda: Gmail())
    outreach.run_campaign(campaign_id)
    with outreach.db() as conn:
        recipient = conn.execute("SELECT status FROM campaign_recipients").fetchone()[0]
        conn.execute("INSERT INTO recipients(email) VALUES('one@example.org')")
        previously_sent = conn.execute(
            "SELECT 1 FROM campaign_recipients WHERE email=? AND status='sent'", ("one@example.org",)
        ).fetchone()
    assert recipient == "sent"
    assert previously_sent


def test_quota_error_pauses_without_resending(local_app, tmp_path, monkeypatch):
    resume = tmp_path / "resume.pdf"
    resume.write_bytes(b"%PDF-1.4\n")
    with outreach.db() as conn:
        conn.execute(
            "INSERT INTO campaigns(name,subject,body,resume_path,status,dry_run) "
            "VALUES('quota','Subject','Hi team,',?,'running',0)", (str(resume),)
        )
        campaign_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
        conn.execute(
            "INSERT INTO campaign_recipients(campaign_id,email,status) VALUES(?,?, 'pending')",
            (campaign_id, "one@example.org"),
        )

    class QuotaError(Exception):
        resp = type("Response", (), {"status": 403})()

    class Request:
        def execute(self):
            raise QuotaError("Daily quota limit exceeded")

    class Messages:
        def send(self, **kwargs):
            return Request()

    class Users:
        def messages(self):
            return Messages()

    class Gmail:
        def users(self):
            return Users()

    monkeypatch.setattr(outreach, "gmail_service", lambda: Gmail())
    outreach.run_campaign(campaign_id)
    with outreach.db() as conn:
        status = conn.execute("SELECT status FROM campaigns").fetchone()[0]
        recipient = conn.execute("SELECT status FROM campaign_recipients").fetchone()[0]
    assert status == "paused"
    assert recipient == "pending"


def test_rolling_24_hour_cap_pauses_before_gmail_call(local_app, tmp_path, monkeypatch):
    monkeypatch.setattr(outreach, "DAILY_SAFETY_LIMIT", 1)
    resume = tmp_path / "resume.pdf"
    resume.write_bytes(b"%PDF-1.4\n")
    with outreach.db() as conn:
        conn.execute(
            "INSERT INTO campaigns(name,subject,body,resume_path,status,dry_run) "
            "VALUES('rate-cap','Subject','My exact body',?,'running',0)", (str(resume),)
        )
        campaign_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
        conn.execute(
            "INSERT INTO campaign_recipients(campaign_id,email,status,sent_at) "
            "VALUES(?,?,'sent',CURRENT_TIMESTAMP)",
            (campaign_id, "already-sent@example.org"),
        )
        conn.execute(
            "INSERT INTO campaign_recipients(campaign_id,email,status) VALUES(?,?,'pending')",
            (campaign_id, "next@example.org"),
        )

    monkeypatch.setattr(outreach, "gmail_service", lambda: pytest.fail("Cap must be checked before Gmail"))
    outreach.run_campaign(campaign_id)
    with outreach.db() as conn:
        campaign = conn.execute("SELECT status,note FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
        pending = conn.execute(
            "SELECT status FROM campaign_recipients WHERE email='next@example.org'"
        ).fetchone()[0]
    assert campaign["status"] == "paused"
    assert "rolling 24-hour" in campaign["note"]
    assert pending == "pending"


def test_restart_marks_inflight_as_uncertain_and_pauses(local_app, tmp_path):
    resume = tmp_path / "resume.pdf"
    resume.write_bytes(b"%PDF-1.4\n")
    with outreach.db() as conn:
        conn.execute(
            "INSERT INTO campaigns(name,subject,body,resume_path,status,dry_run) "
            "VALUES('interrupted','Subject','Hi team,',?,'running',0)", (str(resume),)
        )
        campaign_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
        conn.execute(
            "INSERT INTO campaign_recipients(campaign_id,email,status) VALUES(?,?, 'sending')",
            (campaign_id, "one@example.org"),
        )
    outreach.init_db()
    with outreach.db() as conn:
        assert conn.execute("SELECT status FROM campaigns WHERE id=?", (campaign_id,)).fetchone()[0] == "paused"
        assert conn.execute("SELECT status FROM campaign_recipients").fetchone()[0] == "uncertain"


def test_resume_allows_uncertain_delivery_to_remain_and_does_not_retry(local_app, tmp_path, monkeypatch):
    monkeypatch.setattr(outreach, "SEND_INTERVAL", 0)
    resume = tmp_path / "resume.pdf"
    resume.write_bytes(b"%PDF-1.4\n")
    with outreach.db() as conn:
        conn.execute(
            "INSERT INTO campaigns(name,subject,body,resume_path,status,dry_run) "
            "VALUES('uncertain','Subject','Hi team,',?,'paused',1)",
            (str(resume),),
        )
        campaign_id = conn.execute("SELECT last_insert_rowid()").fetchone()[0]
        conn.execute(
            "INSERT INTO campaign_recipients(campaign_id,email,status) VALUES(?,?, 'uncertain')",
            (campaign_id, "one@example.org"),
        )

    monkeypatch.setattr(outreach, "gmail_service", lambda: pytest.fail("Uncertain delivery must never be retried"))
    client = local_app.test_client()
    with client.session_transaction() as state:
        state["csrf"] = "test-token"

    response = client.post(
        f"/campaign/{campaign_id}/control",
        data={"csrf": "test-token", "action": "resume"},
        follow_redirects=True,
    )

    assert response.status_code == 200
    assert b"A delivery is uncertain" not in response.data
    if outreach._worker:
        outreach._worker.join(timeout=3)
    with outreach.db() as conn:
        campaign_status = conn.execute(
            "SELECT status FROM campaigns WHERE id=?", (campaign_id,)
        ).fetchone()[0]
        recipient_status = conn.execute(
            "SELECT status FROM campaign_recipients WHERE campaign_id=?", (campaign_id,)
        ).fetchone()[0]
    assert campaign_status == "completed"
    assert recipient_status == "uncertain"
