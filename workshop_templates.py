"""
workshop_templates.py
---------------------
Pre-configured, 100% automated DV Analytics workshop presets covering:
  - POWER BI
  - EXCEL BASIC & ADVANCED
  - SQL
  - PYTHON
  - SAS
  - FDE
  - GEN AI AND AGENTICS

Each preset defines:
  - Official DV Analytics email subject & body (zero copy-paste required)
  - Built-in certificate title & 4 workshop highlights matching the official
    DV Analytics certificate templates
  - Filename tag and fuzzy matching aliases for automatic Excel detection
"""

import re
from datetime import datetime
from typing import Dict, Optional, Tuple

DEFAULT_EMAIL_SUBJECT = "Certificate of Completion — {{Workshop}} | DV Analytics"

DEFAULT_EMAIL_BODY = (
    "Dear {{Name}},\n\n"
    "Congratulations on successfully completing the {{Workshop}} conducted by DV Analytics!\n\n"
    "We sincerely appreciate your dedication, active participation, and commitment to enhancing "
    "your professional skills throughout the workshop.\n\n"
    "We are delighted to share your Certificate of Completion, attached to this email, in "
    "recognition of your achievement.\n\n"
    "We hope the knowledge and practical skills acquired during the workshop will empower you to "
    "excel in your professional journey and unlock new career opportunities.\n\n"
    "Thank you for choosing DV Analytics as your learning partner. We wish you continued success "
    "and excellence in your future endeavours.\n\n"
    "Best Regards,\n"
    "DV Data & Analytics Team\n"
    "Email: support@dvdataanalytics.com | md.sajid@dvdataanalytics.com\n"
    "Contact: +91 8431424165 | 9611276828\n"
    "Website: www.dvanalyticsmds.com"
)

WORKSHOP_KEYS = [
    "POWER BI",
    "EXCEL BASIC & ADVANCED",
    "SQL",
    "PYTHON",
    "SAS",
    "FDE",
    "GEN AI AND AGENTICS",
]

WORKSHOP_PRESETS: Dict[str, dict] = {
    "POWER BI": {
        "key": "POWER BI",
        "short_label": "Power BI",
        "title": "Power BI Workshop",
        "certificate_title": "POWER BI",
        "certificate_bullets": [
            "Power BI Fundamentals: Data Connectivity, Power Query, and ETL Transformations.",
            "Data Modeling, Relationships, and Star Schema Architecture.",
            "DAX Formulas, Calculated Columns, Measures, and Time Intelligence.",
            "Interactive Dashboard Creation and Data Visualization Techniques.",
        ],
        "file_tag": "Power_BI",
        "aliases": [
            "power bi",
            "powerbi",
            "pbi",
            "ms power bi",
            "microsoft power bi",
            "power bi workshop",
            "power bi analytics",
            "power bi desktop",
            "business intelligence",
        ],
        "subject": DEFAULT_EMAIL_SUBJECT,
        "body": DEFAULT_EMAIL_BODY,
    },
    "EXCEL BASIC & ADVANCED": {
        "key": "EXCEL BASIC & ADVANCED",
        "short_label": "Excel Basic & Advanced",
        "title": "Basic and Advanced Excel Workshop",
        "certificate_title": "EXCEL BASIC & ADVANCED",
        "certificate_bullets": [
            "Excel Fundamentals: Formulas, Functions, and Data Formatting.",
            "Data Analysis using PivotTables, PivotCharts, and What-If Analysis.",
            "Advanced Lookup Functions: VLOOKUP, INDEX-MATCH, and XLOOKUP.",
            "Dashboard Creation and Data Visualization Techniques.",
        ],
        "file_tag": "Excel_Basic_Advanced",
        "aliases": [
            "excel basic & advanced",
            "excel basic and advanced",
            "basic and advanced excel",
            "basic & advanced excel",
            "excel base and advance",
            "excel base & advance",
            "excel ai",
            "excel with ai",
            "ai excel",
            "excel & ai",
            "excel and ai",
            "ms excel ai",
            "ms excel",
            "excel",
            "advanced excel",
            "excel analytics",
            "excel workshop",
        ],
        "subject": DEFAULT_EMAIL_SUBJECT,
        "body": DEFAULT_EMAIL_BODY,
    },
    "SQL": {
        "key": "SQL",
        "short_label": "SQL",
        "title": "Structured Query Language (SQL) Workshop",
        "certificate_title": "STRUCTURED QUERY LANGUAGE",
        "certificate_bullets": [
            "SQL Fundamentals: SELECT, WHERE, GROUP BY, and ORDER BY Clauses.",
            "Joins, Subqueries, and Set Operations for Multi-Table Analysis.",
            "Window Functions, CTEs, and Advanced Query Optimization.",
            "Real-World Database Design and Query Performance Tuning.",
        ],
        "file_tag": "SQL",
        "aliases": [
            "sql",
            "structured query language",
            "mysql",
            "postgresql",
            "postgres",
            "tsql",
            "t-sql",
            "plsql",
            "database",
            "dbms",
            "sql workshop",
        ],
        "subject": DEFAULT_EMAIL_SUBJECT,
        "body": DEFAULT_EMAIL_BODY,
    },
    "PYTHON": {
        "key": "PYTHON",
        "short_label": "Python Programming & AI",
        "title": "Python Programming & AI Workshop",
        "certificate_title": "Python Programming & AI",
        "certificate_bullets": [
            "Python Fundamentals: Data Types, Loops, Functions, and OOP Concepts.",
            "Data Manipulation and Analysis using Pandas and NumPy.",
            "Data Visualization with Matplotlib and Seaborn.",
            "Automation Scripts and Real-World Data Analytics Projects.",
        ],
        "file_tag": "Python",
        "aliases": [
            "python",
            "py",
            "python programming",
            "python programming & ai",
            "python programming and ai",
            "python for data science",
            "python analytics",
            "python workshop",
        ],
        "subject": DEFAULT_EMAIL_SUBJECT,
        "body": DEFAULT_EMAIL_BODY,
    },
    "SAS": {
        "key": "SAS",
        "short_label": "SAS Base & Advance",
        "title": "Base and Advanced SAS Workshop",
        "certificate_title": "SAS Base And Advance",
        "certificate_bullets": [
            "SAS Fundamentals: DATA Step Programming and PROC Procedures.",
            "Data Manipulation, Merging, and Transformation Techniques.",
            "Advanced SAS Macros and SQL Procedures within SAS.",
            "Statistical Reporting and Real-Time Business Analysis using SAS.",
        ],
        "file_tag": "SAS",
        "aliases": [
            "sas",
            "base sas",
            "advanced sas",
            "sas base and advance",
            "sas base & advance",
            "base and advanced sas",
            "sas programming",
            "sas analytics",
            "sas workshop",
        ],
        "subject": DEFAULT_EMAIL_SUBJECT,
        "body": DEFAULT_EMAIL_BODY,
    },
    "FDE": {
        "key": "FDE",
        "short_label": "Forward Deployment Engineering",
        "title": "Forward Deployment Engineering (FDE) Workshop",
        "certificate_title": "Forward Deployment Engineering",
        "certificate_bullets": [
            "Client-Facing Solution Architecture and Requirement Gathering.",
            "Rapid Prototyping and Deployment of AI-Driven Tools.",
            "Cross-Functional Integration of Data, Automation, and Analytics Systems.",
            "End-to-End Project Ownership from Design to Production Deployment.",
        ],
        "file_tag": "FDE",
        "aliases": [
            "fde",
            "forward deployment",
            "forward deployed",
            "forward deployment engineering",
            "ai forward deployment",
            "forward deployment engineer",
            "forward deployed engineer",
        ],
        "subject": DEFAULT_EMAIL_SUBJECT,
        "body": DEFAULT_EMAIL_BODY,
    },
    "GEN AI AND AGENTICS": {
        "key": "GEN AI AND AGENTICS",
        "short_label": "Gen AI & Agentic AI",
        "title": "Generative AI and Agentic AI Workshop",
        "certificate_title": "Gen AI And Agentic AI",
        "certificate_bullets": [
            "Foundations of Generative AI and Large Language Models (LLMs).",
            "Prompt Engineering and Retrieval-Augmented Generation (RAG).",
            "Building Agentic AI Workflows and Autonomous Task Automation.",
            "Real-World AI Application Development and Deployment.",
        ],
        "file_tag": "GenAI_Agentics",
        "aliases": [
            "gen ai and agentics",
            "gen ai & agentics",
            "gen ai and agentic ai",
            "gen ai & agentic ai",
            "genai and agentics",
            "genai & agentic ai",
            "generative ai and agentic ai",
            "generative ai & agentic ai",
            "generative ai",
            "agentic ai",
            "agentics",
            "gen ai",
            "genai",
        ],
        "subject": DEFAULT_EMAIL_SUBJECT,
        "body": DEFAULT_EMAIL_BODY,
    },
}


def _norm_text(text: str) -> str:
    """Lowercase and collapse non-alphanumeric separators to single spaces."""
    cleaned = re.sub(r"[^a-z0-9]+", " ", str(text or "").lower()).strip()
    return re.sub(r"\s+", " ", cleaned)


def detect_workshop_key(raw_value: str, fallback: Optional[str] = None) -> Optional[str]:
    """
    Resolve a free-form workshop/course name from an Excel cell or UI input
    to one of the canonical WORKSHOP_KEYS.

    Matching order:
      1. Exact match against canonical key, title, certificate_title, or alias
      2. Longest-alias-first word-boundary match
      3. Fallback value if provided
    """
    norm = _norm_text(raw_value)
    if not norm or norm == "nan":
        return fallback

    # 1. Exact match on key, title, certificate_title, or alias
    for key in WORKSHOP_KEYS:
        preset = WORKSHOP_PRESETS[key]
        if norm in (
            _norm_text(key),
            _norm_text(preset["title"]),
            _norm_text(preset.get("certificate_title", "")),
            _norm_text(preset.get("short_label", "")),
        ):
            return key
        for alias in preset["aliases"]:
            if norm == _norm_text(alias):
                return key

    # 2. Longest-alias-first word-boundary match
    candidates = []
    for key in WORKSHOP_KEYS:
        for alias in WORKSHOP_PRESETS[key]["aliases"]:
            alias_norm = _norm_text(alias)
            if alias_norm:
                candidates.append((len(alias_norm), alias_norm, key))
    candidates.sort(key=lambda item: item[0], reverse=True)

    for _, alias_norm, key in candidates:
        pattern = r"(?:^|\s)" + re.escape(alias_norm) + r"(?:$|\s)"
        if re.search(pattern, norm):
            return key

    return fallback


def get_workshop_preset(workshop_key: str) -> dict:
    """Return the preset dict for a workshop key (falls back to POWER BI if unknown)."""
    resolved = detect_workshop_key(workshop_key, fallback=WORKSHOP_KEYS[0])
    return WORKSHOP_PRESETS[resolved]


def apply_placeholders(
    template: str,
    *,
    name: str = "",
    workshop: str = "",
    date_str: str = "",
    email: str = "",
    mobile: str = "",
) -> str:
    """Case-insensitively substitute supported {{Placeholder}} and [Student Name] tags."""
    if not template:
        return ""
    resolved_date = date_str.strip() if date_str else datetime.now().strftime("%d-%m-%Y")
    res = str(template)
    res = re.sub(
        r"\{\{\s*(?:student_|participant_)?name\s*\}\}|\[Student Name\]",
        str(name).strip(),
        res,
        flags=re.IGNORECASE,
    )
    res = re.sub(
        r"\{\{\s*(?:workshop|workshop_name|course|course_name|topic|program)\s*\}\}",
        str(workshop).strip(),
        res,
        flags=re.IGNORECASE,
    )
    res = re.sub(
        r"\{\{\s*(?:date|workshop_date|issue_date|completion_date)\s*\}\}",
        resolved_date,
        res,
        flags=re.IGNORECASE,
    )
    res = re.sub(r"\{\{\s*(?:email|email_id)\s*\}\}", str(email).strip(), res, flags=re.IGNORECASE)
    res = re.sub(r"\{\{\s*(?:mobile|phone|mobile_number)\s*\}\}", str(mobile).strip(), res, flags=re.IGNORECASE)
    return res


def render_workshop_email(
    workshop_key: str,
    *,
    name: str,
    email: str = "",
    mobile: str = "",
    date_str: str = "",
    custom_subject: Optional[str] = None,
    custom_body: Optional[str] = None,
) -> Tuple[str, str]:
    """
    Render the personalized (subject, body) tuple for a participant.
    Uses `custom_subject` / `custom_body` if explicitly passed, otherwise
    uses the built-in official DV Analytics email preset for `workshop_key`.
    """
    preset = get_workshop_preset(workshop_key)
    subj_tpl = custom_subject if custom_subject is not None else preset["subject"]
    body_tpl = custom_body if custom_body is not None else preset["body"]
    workshop_title = preset["title"]

    subject = apply_placeholders(
        subj_tpl,
        name=name,
        workshop=workshop_title,
        date_str=date_str,
        email=email,
        mobile=mobile,
    )
    body = apply_placeholders(
        body_tpl,
        name=name,
        workshop=workshop_title,
        date_str=date_str,
        email=email,
        mobile=mobile,
    )
    return subject, body
