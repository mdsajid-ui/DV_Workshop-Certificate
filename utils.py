"""
utils.py
--------
Shared helpers: flexible Excel/CSV validation, optional mobile/workshop/date
column detection, logging setup, secret lookup, .env persistence, persistent
batch send history, and Excel report building.
"""

import json
import logging
import os
from datetime import datetime
from typing import List, Optional

import pandas as pd

from workshop_templates import detect_workshop_key

# Only Name and Email ID are strictly required — Mobile Number, Workshop, and Date
# are automatically detected and populated whenever present in the sheet.
REQUIRED_COLUMNS = ["Name", "Email ID"]
OPTIONAL_COLUMNS = ["Mobile Number", "Workshop", "Date"]

LOG_PATH = "email_log.txt"
HISTORY_PATH = os.path.join("output", "send_history.json")


def get_secret(key: str, default: str = "") -> str:
    """Read a config value from environment variables or Streamlit secrets."""
    val = os.environ.get(key)
    if val not in (None, ""):
        return str(val)
    try:
        import streamlit as st
        if hasattr(st, "secrets") and key in st.secrets:
            sec_val = st.secrets[key]
            if sec_val not in (None, ""):
                return str(sec_val)
    except Exception:
        pass
    return default


def save_env_settings(updates: dict, env_path: str = ".env") -> str:
    """
    Persist non-empty key/value pairs into a local `.env` file while preserving
    existing keys and comments. Returns the resolved `.env` file path.
    """
    clean_updates = {
        str(k).strip(): str(v).strip()
        for k, v in updates.items()
        if str(k).strip() and v is not None and str(v).strip() != ""
    }
    if not clean_updates:
        return os.path.abspath(env_path)

    lines = []
    if os.path.exists(env_path):
        with open(env_path, "r", encoding="utf-8") as f:
            lines = f.read().splitlines()

    seen = set()
    new_lines = []
    for line in lines:
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or "=" not in stripped:
            new_lines.append(line)
            continue
        key = stripped.split("=", 1)[0].strip()
        if key in clean_updates:
            val = clean_updates[key].replace("\n", " ").replace("\r", " ")
            new_lines.append(f"{key}={val}")
            os.environ[key] = val
            seen.add(key)
        else:
            new_lines.append(line)

    for key, val in clean_updates.items():
        if key not in seen:
            safe_val = val.replace("\n", " ").replace("\r", " ")
            new_lines.append(f"{key}={safe_val}")
            os.environ[key] = safe_val

    with open(env_path, "w", encoding="utf-8") as f:
        f.write("\n".join(new_lines).rstrip() + "\n")

    return os.path.abspath(env_path)


def setup_logger() -> logging.Logger:
    logger = logging.getLogger("cert_email_app")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        fh = logging.FileHandler(LOG_PATH, encoding="utf-8")
        fh.setFormatter(logging.Formatter("%(asctime)s | %(message)s"))
        logger.addHandler(fh)
    return logger


def log_event(recipient: str, status: str, error: str = ""):
    logger = setup_logger()
    detail = f"Recipient={recipient} | Status={status}"
    if error:
        detail += f" | Error={error}"
    logger.info(detail)


COLUMN_KEYWORDS = {
    "Name": ["name", "student", "participant", "candidate", "learner", "fullname"],
    "Mobile Number": ["mobile", "phone", "contact", "whatsapp", "cell", "mob"],
    "Email ID": ["email", "e-mail", "mail"],
    "Workshop": ["workshop", "course", "topic", "program", "track", "module", "subject"],
    "Date": ["workshopdate", "completiondate", "sessiondate", "issuedate", "date"],
}


def _normalize(s: str) -> str:
    """Lowercase and strip everything except letters/digits for loose matching."""
    return "".join(ch for ch in str(s).lower() if ch.isalnum())


def find_matching_column(columns, required: str, exclude=None):
    """
    Find the column that best matches a field by keyword.
    Tries:
      1) exact normalized match against the field name or any of its keywords
      2) substring match against any recognized keyword
    """
    exclude = set(exclude or [])
    available = [c for c in columns if c not in exclude]
    keywords = COLUMN_KEYWORDS.get(required, [required.lower()])
    norm_cols = {col: _normalize(col) for col in available}

    # 1) Exact normalized match
    exact_targets = [_normalize(required)] + [_normalize(kw) for kw in keywords]
    for target in exact_targets:
        for col, norm in norm_cols.items():
            if norm == target:
                return col

    # 2) Substring match
    for kw in keywords:
        kw_norm = _normalize(kw)
        for col, norm in norm_cols.items():
            if required != "Date" and "date" in norm:
                continue
            if required == "Name" and any(bad in norm for bad in ("email", "mail", "file", "course", "workshop")):
                continue
            if kw_norm in norm:
                return col

    return None


def validate_excel_columns(df: pd.DataFrame):
    """
    Confirms Name and Email ID columns exist (flexibly matched by keyword).
    Also auto-detects optional Mobile Number, Workshop, and Date columns.
    Returns (is_valid, column_map, missing_columns).
    """
    column_map = {}
    missing = []
    used = set()

    for required in REQUIRED_COLUMNS:
        match = find_matching_column(df.columns, required, exclude=used)
        if match:
            column_map[required] = match
            used.add(match)
        else:
            missing.append(required)

    for optional in OPTIONAL_COLUMNS:
        match = find_matching_column(df.columns, optional, exclude=used)
        if match:
            column_map[optional] = match
            used.add(match)

    return (len(missing) == 0), column_map, missing


def _format_cell_date(val) -> str:
    """Convert an Excel date/timestamp/string cell to a clean DD-MM-YYYY string."""
    if pd.isna(val):
        return ""
    if isinstance(val, (datetime, pd.Timestamp)):
        return val.strftime("%d-%m-%Y")
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return ""
    return s


def normalize_records(df: pd.DataFrame, column_map: dict) -> List[dict]:
    """Return a list of dicts with clean, standardized keys."""
    records = []
    mobile_col = column_map.get("Mobile Number")
    workshop_col = column_map.get("Workshop")
    date_col = column_map.get("Date")

    for _, row in df.iterrows():
        raw_name = row[column_map["Name"]]
        raw_email = row[column_map["Email ID"]]
        raw_mobile = row[mobile_col] if mobile_col else ""

        name = "" if pd.isna(raw_name) else str(raw_name).strip()
        email = "" if pd.isna(raw_email) else str(raw_email).strip()
        mobile = "" if pd.isna(raw_mobile) else str(raw_mobile).strip()

        if mobile.endswith(".0") and mobile[:-2].isdigit():
            mobile = mobile[:-2]
        if not name or name.lower() == "nan":
            continue

        rec = {
            "Name": name,
            "Mobile Number": mobile,
            "Email ID": email,
        }

        if workshop_col:
            raw_ws = "" if pd.isna(row[workshop_col]) else str(row[workshop_col]).strip()
            detected = detect_workshop_key(raw_ws)
            rec["Workshop"] = detected if detected else raw_ws

        if date_col:
            rec["Date"] = _format_cell_date(row[date_col])

        records.append(rec)
    return records


def build_report_dataframe(results: list) -> pd.DataFrame:
    """
    Build a standardized report DataFrame with columns:
      Name, Mobile Number, Email ID, Workshop, Workshop Date,
      Certificate Generated, Email Sent, Sent Date & Time, Error Message
    """
    columns = [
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
    df = pd.DataFrame(results)
    for c in columns:
        if c not in df.columns:
            df[c] = ""
    return df[columns]


def save_batch_history(
    *,
    workshop: str,
    workshop_date: str,
    results: List[dict],
    source_file: str = "",
    history_path: str = HISTORY_PATH,
    batch_id: Optional[str] = None,
) -> dict:
    """
    Persist a batch send report to `send_history.json` so the Dashboard always
    shows current and past workshop reports even across refreshes/restarts.
    If `batch_id` matches an existing batch (e.g. after Retry Failed), updates it in-place.
    """
    os.makedirs(os.path.dirname(os.path.abspath(history_path)), exist_ok=True)
    history = load_batch_history(history_path)

    total = len(results)
    certs_ok = sum(1 for r in results if r.get("Certificate Generated") == "Yes")
    sent_ok = sum(1 for r in results if r.get("Email Sent") == "Yes")
    failed = sum(1 for r in results if r.get("Email Sent") == "No")

    entry = {
        "batch_id": batch_id or datetime.now().strftime("%Y%m%d_%H%M%S"),
        "timestamp": now_str(),
        "workshop": workshop,
        "workshop_date": workshop_date,
        "source_file": source_file,
        "total": total,
        "certs_generated": certs_ok,
        "sent": sent_ok,
        "failed": failed,
        "results": results,
    }

    updated = False
    for idx, existing in enumerate(history):
        if existing.get("batch_id") == entry["batch_id"]:
            history[idx] = entry
            updated = True
            break
    if not updated:
        history.insert(0, entry)

    # Keep most recent 100 batches
    history = history[:100]
    with open(history_path, "w", encoding="utf-8") as f:
        json.dump(history, f, indent=2, ensure_ascii=False)
    return entry


def load_batch_history(history_path: str = HISTORY_PATH) -> List[dict]:
    """Load persisted batch send reports (newest first)."""
    if not os.path.exists(history_path):
        return []
    try:
        with open(history_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) else []
    except Exception:
        return []


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")
