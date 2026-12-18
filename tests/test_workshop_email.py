import os
import tempfile
import pandas as pd
from PIL import Image

from workshop_templates import (
    WORKSHOP_KEYS,
    WORKSHOP_PRESETS,
    detect_workshop_key,
    get_workshop_preset,
    render_workshop_email,
)
from utils import (
    validate_excel_columns,
    normalize_records,
    build_report_dataframe,
    save_env_settings,
    save_batch_history,
    load_batch_history,
)
from email_sender import is_valid_email, SMTPConfig, GraphConfig
from certificate_generator import (
    generate_certificate,
    generate_dv_workshop_certificate,
    render_dv_workshop_certificate,
)


def test_all_seven_workshops_defined_and_complete():
    expected = [
        "POWER BI",
        "EXCEL BASIC & ADVANCED",
        "SQL",
        "PYTHON",
        "SAS",
        "FDE",
        "GEN AI AND AGENTICS",
    ]
    assert WORKSHOP_KEYS == expected
    for key in expected:
        preset = WORKSHOP_PRESETS[key]
        assert preset["key"] == key
        assert preset["title"]
        assert preset["certificate_title"]
        assert len(preset["certificate_bullets"]) == 4
        assert preset["file_tag"]
        assert "{{Workshop}}" in preset["subject"]
        assert "{{Name}}" in preset["body"]
        assert "{{Workshop}}" in preset["body"]
        assert "DV Data & Analytics Team" in preset["body"]
        assert "support@dvdataanalytics.com" in preset["body"]
        assert "md.sajid@dvdataanalytics.com" in preset["body"]
        assert "www.dvanalyticsmds.com" in preset["body"]


def test_render_workshop_email_matches_official_dv_template():
    for key in WORKSHOP_KEYS:
        subj, body = render_workshop_email(
            key,
            name="Aarav Sharma",
            email="aarav@example.com",
            mobile="9876543210",
            date_str="18-12-2026",
        )
        assert WORKSHOP_PRESETS[key]["title"] in subj
        assert "Dear Aarav Sharma," in body
        assert f"Congratulations on successfully completing the {WORKSHOP_PRESETS[key]['title']} conducted by DV Analytics!" in body
        assert "We are delighted to share your Certificate of Completion, attached to this email" in body
        assert "DV Data & Analytics Team" in body
        assert "+91 8431424165 | 9611276828" in body
        assert "{{" not in subj
        assert "{{" not in body


def test_detect_workshop_key_fuzzy_matching():
    cases = {
        "Power BI": "POWER BI",
        "PowerBI Workshop": "POWER BI",
        "PBI": "POWER BI",
        "FDE": "FDE",
        "fde workshop": "FDE",
        "Forward Deployment Engineering": "FDE",
        "SQL": "SQL",
        "Structured Query Language": "SQL",
        "MySQL & Database": "SQL",
        "EXCEL BASIC & ADVANCED": "EXCEL BASIC & ADVANCED",
        "Basic and Advanced Excel": "EXCEL BASIC & ADVANCED",
        "EXCEL AI": "EXCEL BASIC & ADVANCED",
        "Excel": "EXCEL BASIC & ADVANCED",
        "PYTHON": "PYTHON",
        "Python Programming & AI": "PYTHON",
        "SAS": "SAS",
        "SAS Base And Advance": "SAS",
        "GEN AI AND AGENTICS": "GEN AI AND AGENTICS",
        "Gen AI & Agentic AI": "GEN AI AND AGENTICS",
        "Generative AI Workshop": "GEN AI AND AGENTICS",
    }
    for raw, expected in cases.items():
        assert detect_workshop_key(raw) == expected, f"Failed for input: {raw}"

    assert detect_workshop_key("", fallback="SQL") == "SQL"
    assert detect_workshop_key("Unknown Topic", fallback="POWER BI") == "POWER BI"
    assert detect_workshop_key("Unknown Topic") is None


def test_excel_validation_allows_optional_mobile_and_workshop():
    # Minimal Excel with ONLY Name and Email (no Mobile column)
    df_minimal = pd.DataFrame([
        {"Student Name": "Riya Sen", "Email": "riya@example.com"}
    ])
    ok, col_map, missing = validate_excel_columns(df_minimal)
    assert ok and not missing
    assert col_map["Name"] == "Student Name"
    assert col_map["Email ID"] == "Email"
    recs = normalize_records(df_minimal, col_map)
    assert len(recs) == 1
    assert recs[0]["Name"] == "Riya Sen"
    assert recs[0]["Mobile Number"] == ""

    # Full Excel with Mobile, Workshop, and Date
    df_ws = pd.DataFrame([
        {
            "Participant Name": "Kabir Roy",
            "Phone": 9811112222.0,
            "Email ID": "kabir@example.com",
            "Course": "Power BI",
            "Workshop Date": "18-12-2026",
        },
        {
            "Participant Name": "Meera Das",
            "Phone": "9822223333",
            "Email ID": "meera@example.com",
            "Course": "Basic and Advanced Excel",
            "Workshop Date": "18-12-2026",
        },
    ])
    ok, col_map, missing = validate_excel_columns(df_ws)
    assert ok and not missing
    recs = normalize_records(df_ws, col_map)
    assert recs[0]["Mobile Number"] == "9811112222"
    assert recs[0]["Workshop"] == "POWER BI"
    assert recs[1]["Workshop"] == "EXCEL BASIC & ADVANCED"
    assert recs[0]["Date"] == "18-12-2026"


def test_official_dv_certificate_rendering_and_pdf_generation_all_workshops():
    with tempfile.TemporaryDirectory() as tmp:
        used = {}
        for key in WORKSHOP_KEYS:
            img = render_dv_workshop_certificate("Aarav Sharma", key, "18-12-2026")
            assert img.size == (2000, 1413)

            pdf_path = generate_dv_workshop_certificate(
                "Aarav Sharma", key, "18-12-2026", tmp, used_names=used
            )
            assert os.path.exists(pdf_path)
            assert os.path.getsize(pdf_path) > 20_000
            assert pdf_path.endswith("_Certificate.pdf")


def test_certificate_filename_deduplication():
    img = Image.new("RGB", (800, 600), color=(255, 255, 255))
    with tempfile.TemporaryDirectory() as tmp:
        used = {}
        p1 = generate_certificate(img, "Aarav Sharma", tmp, used_names=used, filename_tag="Power_BI")
        p2 = generate_certificate(img, "Aarav Sharma", tmp, used_names=used, filename_tag="Power_BI")
        assert os.path.basename(p1) == "Aarav_Sharma_Power_BI_Certificate.pdf"
        assert os.path.basename(p2) == "Aarav_Sharma_Power_BI_2_Certificate.pdf"
        assert os.path.exists(p1) and os.path.exists(p2)


def test_report_dataframe_and_batch_history_persistence():
    rows = [
        {
            "Name": "Aarav",
            "Mobile Number": "9999999999",
            "Email ID": "aarav@example.com",
            "Workshop": "Power BI",
            "Workshop Date": "18-12-2026",
            "Certificate Generated": "Yes",
            "Email Sent": "Yes",
            "Sent Date & Time": "2026-12-18 12:00:00",
            "Error Message": "",
        }
    ]
    df = build_report_dataframe(rows)
    assert list(df.columns) == [
        "Name",
        "Mobile Number",
        "Email ID",
        "Workshop",
        "Workshop Date",
        "Certificate Generated",
        "Email Sent",
        "Sent Date & Time",
        "Error Message",
    ]

    with tempfile.TemporaryDirectory() as tmp:
        hist_file = os.path.join(tmp, "send_history.json")
        entry = save_batch_history(
            workshop="Power BI",
            workshop_date="18-12-2026",
            results=rows,
            source_file="students.xlsx",
            history_path=hist_file,
        )
        loaded = load_batch_history(hist_file)
        assert len(loaded) == 1
        assert loaded[0]["batch_id"] == entry["batch_id"]
        assert loaded[0]["sent"] == 1
        assert loaded[0]["workshop"] == "Power BI"

        # Updating same batch_id replaces in-place (for Retry Failed)
        save_batch_history(
            workshop="Power BI",
            workshop_date="18-12-2026",
            results=rows,
            source_file="students.xlsx",
            history_path=hist_file,
            batch_id=entry["batch_id"],
        )
        assert len(load_batch_history(hist_file)) == 1


def test_save_env_settings_preserves_existing():
    with tempfile.TemporaryDirectory() as tmp:
        env_file = os.path.join(tmp, ".env")
        with open(env_file, "w", encoding="utf-8") as f:
            f.write("# Header comment\nAPP_USERNAME=admin@dv.com\nSMTP_PORT=587\n")

        save_env_settings({"SMTP_PORT": "465", "SMTP_EMAIL": "team@dv.com"}, env_path=env_file)
        content = open(env_file, "r", encoding="utf-8").read()
        assert "# Header comment" in content
        assert "APP_USERNAME=admin@dv.com" in content
        assert "SMTP_PORT=465" in content
        assert "SMTP_EMAIL=team@dv.com" in content


def test_email_validation_and_configs():
    assert is_valid_email("user@dvdataanalytics.com")
    assert not is_valid_email("not-an-email")
    cfg = SMTPConfig(host="smtp.gmail.com", port=465, username="a@b.com", password="secret", sender_name="DV")
    assert cfg.is_configured()
    assert cfg.port == 465
    gcfg = GraphConfig(tenant_id="t", client_id="c", client_secret="s", sender_email="a@b.com")
    assert gcfg.is_configured()


def test_email_sender_from_quoting_disconnect_diagnostics_and_reconnect(monkeypatch):
    import smtplib
    import pytest
    from email_sender import EmailSender

    sent_messages = []

    class FakeSMTP:
        def __init__(self, host, port, timeout=30):
            self.host = host
            self.port = port
            self.calls = 0

        def ehlo(self):
            pass

        def starttls(self, context=None):
            pass

        def login(self, user, pwd):
            pass

        def send_message(self, msg):
            sent_messages.append(msg)

        def quit(self):
            pass

    monkeypatch.setattr(smtplib, "SMTP", FakeSMTP)
    cfg = SMTPConfig(
        host="smtp.office365.com",
        port=587,
        username="md.sajid@dvdataanalytics.com",
        password="secret",
        sender_name="DV Data & Analytics Team",
    )
    sender = EmailSender(cfg)
    sender.send("student@example.com", "Subject", "Body")
    assert len(sent_messages) == 1
    assert sent_messages[0]["From"] == "DV Data & Analytics Team <md.sajid@dvdataanalytics.com>"

    # Names containing RFC-5322 special characters (e.g. comma/period) are quoted cleanly via formataddr
    quoted_cfg = SMTPConfig(
        host="smtp.office365.com",
        port=587,
        username="md.sajid@dvdataanalytics.com",
        password="secret",
        sender_name="DV Data, Analytics Team",
    )
    EmailSender(quoted_cfg).send("student@example.com", "Subject", "Body")
    assert sent_messages[1]["From"] == '"DV Data, Analytics Team" <md.sajid@dvdataanalytics.com>'

    # Test actionable error when Office 365 closes connection on connect()
    class DisconnectingSMTP(FakeSMTP):
        def starttls(self, context=None):
            raise smtplib.SMTPServerDisconnected("Connection unexpectedly closed")

    monkeypatch.setattr(smtplib, "SMTP", DisconnectingSMTP)
    with pytest.raises(RuntimeError) as exc_info:
        EmailSender(cfg).connect()
    err_msg = str(exc_info.value)
    assert "smtp.office365.com:587" in err_msg
    assert "Microsoft Graph API" in err_msg

    # Test custom host disconnect hint (tries 587 then 465)
    custom_cfg = SMTPConfig(
        host="mail.dvdataanalytics.com",
        port=587,
        username="md.sajid@dvdataanalytics.com",
        password="secret",
        sender_name="DV Team",
    )

    class DisconnectingSMTPSSL(FakeSMTP):
        def __init__(self, host, port, context=None, timeout=30):
            super().__init__(host, port, timeout=timeout)

        def login(self, user, pwd):
            raise smtplib.SMTPServerDisconnected("Connection unexpectedly closed")

    monkeypatch.setattr(smtplib, "SMTP_SSL", DisconnectingSMTPSSL)
    with pytest.raises(RuntimeError) as exc_info2:
        EmailSender(custom_cfg).connect()
    err2 = str(exc_info2.value)
    assert "mail.dvdataanalytics.com:587, 465" in err2
    assert "[stage: login]" in err2

    # Test automatic 1-time reconnect inside send() when persistent server drops
    attempts = {"count": 0}

    class FlakyThenOkSMTP(FakeSMTP):
        def send_message(self, msg):
            attempts["count"] += 1
            if attempts["count"] == 1:
                raise smtplib.SMTPServerDisconnected("Connection unexpectedly closed")
            sent_messages.append(msg)

    monkeypatch.setattr(smtplib, "SMTP", FlakyThenOkSMTP)
    persistent = EmailSender(cfg)
    persistent.connect()
    persistent.send("student@example.com", "Retry Subj", "Body")
    persistent.close()
    assert attempts["count"] == 2
    assert len(sent_messages) == 3


def test_gmail_auto_fallback_587_to_465_and_stage_reporting(monkeypatch):
    import smtplib
    import pytest
    from email_sender import EmailSender

    ssl_calls = []

    class Dropping587:
        def __init__(self, host, port, timeout=30):
            pass

        def ehlo(self):
            pass

        def starttls(self, context=None):
            raise smtplib.SMTPServerDisconnected("Connection unexpectedly closed")

        def quit(self):
            pass

    class Working465:
        def __init__(self, host, port, context=None, timeout=30):
            ssl_calls.append((host, port))

        def login(self, user, pwd):
            pass

        def send_message(self, msg):
            ssl_calls.append(("sent", msg["To"]))

        def quit(self):
            pass

    monkeypatch.setattr(smtplib, "SMTP", Dropping587)
    monkeypatch.setattr(smtplib, "SMTP_SSL", Working465)

    gmail_cfg = SMTPConfig(
        host="smtp.gmail.com",
        port=587,
        username="md.sajid@dvdataanalytics.com",
        password="abcd efgh ijkl mnop",
        sender_name="DV Analytics Team",
    )
    sender = EmailSender(gmail_cfg)
    sender.send("student@example.com", "Test", "Hello")
    assert gmail_cfg.port == 465
    assert ssl_calls == [("smtp.gmail.com", 465), ("sent", "student@example.com")]

    # When both 587 and 465 fail, stage and both attempted ports are reported
    class Failing465:
        def __init__(self, host, port, context=None, timeout=30):
            pass

        def login(self, user, pwd):
            raise smtplib.SMTPServerDisconnected("Connection unexpectedly closed")

        def quit(self):
            pass

    monkeypatch.setattr(smtplib, "SMTP_SSL", Failing465)
    gmail_cfg2 = SMTPConfig(
        host="smtp.gmail.com",
        port=587,
        username="md.sajid@dvdataanalytics.com",
        password="wrong",
        sender_name="DV Analytics Team",
    )
    with pytest.raises(RuntimeError) as exc_info:
        EmailSender(gmail_cfg2).connect()
    msg = str(exc_info.value)
    assert "smtp.gmail.com:587, 465" in msg
    assert "[stage: login]" in msg
    assert "App Password" in msg

