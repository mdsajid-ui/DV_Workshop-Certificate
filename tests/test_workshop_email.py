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
)
from email_sender import is_valid_email, SMTPConfig, GraphConfig
from certificate_generator import generate_certificate


def test_all_six_workshops_defined_and_complete():
    expected = ["FDE", "SQL", "EXCEL AI", "PYTHON", "SAS", "GEN AI AND AGENTICS"]
    assert WORKSHOP_KEYS == expected
    for key in expected:
        preset = WORKSHOP_PRESETS[key]
        assert preset["key"] == key
        assert preset["title"]
        assert preset["file_tag"]
        assert "{{Name}}" in preset["subject"]
        assert "{{Name}}" in preset["body"]
        assert "{{Workshop}}" in preset["body"]
        assert "{{Date}}" in preset["body"]


def test_render_workshop_email_replaces_all_placeholders():
    for key in WORKSHOP_KEYS:
        subj, body = render_workshop_email(
            key,
            name="Aarav Sharma",
            email="aarav@example.com",
            mobile="9876543210",
            date_str="05-Dec-2026",
        )
        assert "Aarav Sharma" in subj
        assert "Aarav Sharma" in body
        assert WORKSHOP_PRESETS[key]["title"] in body
        assert "05-Dec-2026" in body
        assert "{{" not in subj
        assert "{{" not in body


def test_detect_workshop_key_fuzzy_matching():
    cases = {
        "FDE": "FDE",
        "fde workshop": "FDE",
        "AI Forward Deployment Engineer": "FDE",
        "SQL": "SQL",
        "MySQL & Database": "SQL",
        "EXCEL AI": "EXCEL AI",
        "Excel with AI Workshop": "EXCEL AI",
        "Excel": "EXCEL AI",
        "PYTHON": "PYTHON",
        "Python for Data Science": "PYTHON",
        "SAS": "SAS",
        "Base SAS Programming": "SAS",
        "GEN AI AND AGENTICS": "GEN AI AND AGENTICS",
        "Gen AI & Agentic AI": "GEN AI AND AGENTICS",
        "Generative AI Workshop": "GEN AI AND AGENTICS",
        "Agentics": "GEN AI AND AGENTICS",
    }
    for raw, expected in cases.items():
        assert detect_workshop_key(raw) == expected, f"Failed for input: {raw}"

    assert detect_workshop_key("", fallback="SQL") == "SQL"
    assert detect_workshop_key("Unknown Topic", fallback="PYTHON") == "PYTHON"
    assert detect_workshop_key("Unknown Topic") is None


def test_excel_validation_and_normalization_with_and_without_workshop():
    # Without optional Workshop column (backward compatible)
    df_basic = pd.DataFrame([
        {"STU_NAME": "Riya Sen", "MOBILE-1": 9876543210, "EMAIL ID": "riya@example.com"}
    ])
    ok, col_map, missing = validate_excel_columns(df_basic)
    assert ok and not missing
    assert set(col_map.keys()) == {"Name", "Mobile Number", "Email ID"}
    recs = normalize_records(df_basic, col_map)
    assert len(recs) == 1
    assert recs[0]["Name"] == "Riya Sen"
    assert recs[0]["Mobile Number"] == "9876543210"

    # With optional Workshop & Date columns
    df_ws = pd.DataFrame([
        {
            "Participant Name": "Kabir Roy",
            "Phone": "9811112222",
            "Email": "kabir@example.com",
            "Course": "Gen AI & Agentic AI",
            "Workshop Date": "05-Dec-2026",
        },
        {
            "Participant Name": "Meera Das",
            "Phone": "9822223333",
            "Email": "meera@example.com",
            "Course": "Excel with AI",
            "Workshop Date": "05-Dec-2026",
        },
    ])
    ok, col_map, missing = validate_excel_columns(df_ws)
    assert ok and not missing
    assert col_map["Workshop"] == "Course"
    assert col_map["Date"] == "Workshop Date"
    recs = normalize_records(df_ws, col_map)
    assert recs[0]["Workshop"] == "GEN AI AND AGENTICS"
    assert recs[1]["Workshop"] == "EXCEL AI"
    assert recs[0]["Date"] == "05-Dec-2026"


def test_report_dataframe_includes_workshop_column():
    df = build_report_dataframe([
        {
            "Name": "Aarav",
            "Mobile Number": "9999999999",
            "Email ID": "aarav@example.com",
            "Workshop": "FDE",
            "Certificate Generated": "Yes",
            "Email Sent": "Yes",
            "Sent Date & Time": "2026-12-05 12:00:00",
            "Error Message": "",
        }
    ])
    assert list(df.columns) == [
        "Name",
        "Mobile Number",
        "Email ID",
        "Workshop",
        "Certificate Generated",
        "Email Sent",
        "Sent Date & Time",
        "Error Message",
    ]


def test_certificate_filename_tag():
    img = Image.new("RGB", (800, 600), color=(255, 255, 255))
    with tempfile.TemporaryDirectory() as tmp:
        used = {}
        p1 = generate_certificate(img, "Aarav Sharma", tmp, used_names=used, filename_tag="SQL")
        p2 = generate_certificate(img, "Aarav Sharma", tmp, used_names=used, filename_tag="SQL")
        assert os.path.basename(p1) == "Aarav_Sharma_SQL_Certificate.pdf"
        assert os.path.basename(p2) == "Aarav_Sharma_SQL_2_Certificate.pdf"
        assert os.path.exists(p1) and os.path.exists(p2)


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
