"""
workshop_templates.py
---------------------
Pre-configured, ready-to-send DV Analytics workshop email templates for:
  - FDE
  - SQL
  - EXCEL AI
  - PYTHON
  - SAS
  - GEN AI AND AGENTICS

Supports one-click workshop selection as well as automatic per-row detection
from an optional Workshop / Course / Topic column in the uploaded Excel file.
"""

import re
from datetime import datetime
from typing import Dict, Optional, Tuple

WORKSHOP_KEYS = [
    "FDE",
    "SQL",
    "EXCEL AI",
    "PYTHON",
    "SAS",
    "GEN AI AND AGENTICS",
]

WORKSHOP_PRESETS: Dict[str, dict] = {
    "FDE": {
        "key": "FDE",
        "short_label": "FDE",
        "title": "AI Forward Deployment Engineer (FDE) Workshop",
        "file_tag": "FDE",
        "aliases": [
            "fde",
            "forward deployment",
            "forward deployed",
            "ai forward deployment",
            "forward deployment engineer",
            "forward deployed engineer",
        ],
        "subject": "Congratulations {{Name}}! Your FDE Workshop Certificate from DV Analytics 🎓",
        "body": (
            "Dear {{Name}},\n\n"
            "Congratulations on successfully completing the {{Workshop}} conducted by DV Analytics!\n\n"
            "Throughout this hands-on workshop, you explored how AI Forward Deployment Engineers bridge "
            "software engineering, applied AI, and real-world client delivery — covering LLM integration, "
            "RAG pipelines, agentic workflows, and production deployment best practices.\n\n"
            "Please find your Certificate of Participation attached to this email.\n"
            "Workshop: {{Workshop}}\n"
            "Date: {{Date}}\n\n"
            "We appreciate your active participation and enthusiasm. Feel free to showcase this certificate "
            "on your LinkedIn profile and resume — tag DV Analytics so we can celebrate your milestone with you!\n\n"
            "Wishing you continued growth and success in your AI & Engineering journey.\n\n"
            "Warm regards,\n"
            "DV Analytics Team"
        ),
    },
    "SQL": {
        "key": "SQL",
        "short_label": "SQL",
        "title": "SQL & Database Programming Workshop",
        "file_tag": "SQL",
        "aliases": [
            "sql",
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
        "subject": "Congratulations {{Name}}! Your SQL Workshop Certificate from DV Analytics 🎓",
        "body": (
            "Dear {{Name}},\n\n"
            "Congratulations on successfully completing the {{Workshop}} conducted by DV Analytics!\n\n"
            "During this practical session, you built strong hands-on skills in relational databases, "
            "writing structured queries, joins, aggregations, subqueries, and extracting actionable "
            "business insights directly from real-world datasets using SQL.\n\n"
            "Please find your Certificate of Participation attached to this email.\n"
            "Workshop: {{Workshop}}\n"
            "Date: {{Date}}\n\n"
            "We appreciate your dedication and engagement throughout the session. We encourage you to share "
            "your achievement on LinkedIn and keep practicing your querying skills on real analytics problems!\n\n"
            "Wishing you all the best in your data career.\n\n"
            "Warm regards,\n"
            "DV Analytics Team"
        ),
    },
    "EXCEL AI": {
        "key": "EXCEL AI",
        "short_label": "EXCEL AI",
        "title": "Excel with AI & Analytics Workshop",
        "file_tag": "Excel_AI",
        "aliases": [
            "excel ai",
            "excel with ai",
            "ai excel",
            "excel & ai",
            "excel and ai",
            "ms excel ai",
            "excel",
            "advanced excel",
            "excel analytics",
        ],
        "subject": "Congratulations {{Name}}! Your Excel AI Workshop Certificate from DV Analytics 🎓",
        "body": (
            "Dear {{Name}},\n\n"
            "Congratulations on successfully completing the {{Workshop}} conducted by DV Analytics!\n\n"
            "In this hands-on workshop, you learned how to supercharge Microsoft Excel with AI — automating "
            "complex formulas, cleaning and transforming datasets faster, building dynamic dashboards, "
            "and generating intelligent business insights with AI-assisted workflows.\n\n"
            "Please find your Certificate of Participation attached to this email.\n"
            "Workshop: {{Workshop}}\n"
            "Date: {{Date}}\n\n"
            "Thank you for your enthusiastic participation! Don't forget to showcase your certificate on "
            "LinkedIn and apply these AI-powered Excel techniques to boost your daily productivity.\n\n"
            "Wishing you continued success!\n\n"
            "Warm regards,\n"
            "DV Analytics Team"
        ),
    },
    "PYTHON": {
        "key": "PYTHON",
        "short_label": "PYTHON",
        "title": "Python Programming & Data Analytics Workshop",
        "file_tag": "Python",
        "aliases": [
            "python",
            "py",
            "python programming",
            "python for data science",
            "python analytics",
            "python workshop",
        ],
        "subject": "Congratulations {{Name}}! Your Python Workshop Certificate from DV Analytics 🎓",
        "body": (
            "Dear {{Name}},\n\n"
            "Congratulations on successfully completing the {{Workshop}} conducted by DV Analytics!\n\n"
            "Throughout this interactive workshop, you gained hands-on experience with Python programming "
            "fundamentals, data manipulation and analysis using core libraries, automation techniques, "
            "and practical problem-solving for real-world analytics and data science use cases.\n\n"
            "Please find your Certificate of Participation attached to this email.\n"
            "Workshop: {{Workshop}}\n"
            "Date: {{Date}}\n\n"
            "We appreciate your focus and participation during the session. Feel free to add this certificate "
            "to your LinkedIn profile and portfolio to highlight your Python skills!\n\n"
            "Wishing you every success in your coding and analytics journey.\n\n"
            "Warm regards,\n"
            "DV Analytics Team"
        ),
    },
    "SAS": {
        "key": "SAS",
        "short_label": "SAS",
        "title": "SAS Programming & Enterprise Analytics Workshop",
        "file_tag": "SAS",
        "aliases": [
            "sas",
            "base sas",
            "advanced sas",
            "sas programming",
            "sas analytics",
            "sas workshop",
        ],
        "subject": "Congratulations {{Name}}! Your SAS Workshop Certificate from DV Analytics 🎓",
        "body": (
            "Dear {{Name}},\n\n"
            "Congratulations on successfully completing the {{Workshop}} conducted by DV Analytics!\n\n"
            "During this focused workshop, you developed practical exposure to SAS programming, data step "
            "processing, PROC procedures, statistical reporting, and enterprise-grade analytics workflows "
            "widely used across banking, healthcare, and corporate analytics domains.\n\n"
            "Please find your Certificate of Participation attached to this email.\n"
            "Workshop: {{Workshop}}\n"
            "Date: {{Date}}\n\n"
            "Thank you for your commitment and active participation. We encourage you to showcase this "
            "certificate on LinkedIn and continue strengthening your enterprise analytics expertise!\n\n"
            "Wishing you great success ahead.\n\n"
            "Warm regards,\n"
            "DV Analytics Team"
        ),
    },
    "GEN AI AND AGENTICS": {
        "key": "GEN AI AND AGENTICS",
        "short_label": "GEN AI AND AGENTICS",
        "title": "Generative AI & Agentic AI Workshop",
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
        "subject": "Congratulations {{Name}}! Your Gen AI & Agentic AI Workshop Certificate from DV Analytics 🎓",
        "body": (
            "Dear {{Name}},\n\n"
            "Congratulations on successfully completing the {{Workshop}} conducted by DV Analytics!\n\n"
            "In this cutting-edge workshop, you explored the foundations and real-world applications of "
            "Generative AI and Agentic AI — including Large Language Models (LLMs), prompt engineering, "
            "tool-using autonomous AI agents, RAG architectures, and end-to-end agentic workflow automation.\n\n"
            "Please find your Certificate of Participation attached to this email.\n"
            "Workshop: {{Workshop}}\n"
            "Date: {{Date}}\n\n"
            "We truly appreciate your curiosity and energy throughout the session. Showcase this certificate "
            "on LinkedIn and tag DV Analytics to share your achievement with your network!\n\n"
            "Wishing you tremendous success as you build the future with AI.\n\n"
            "Warm regards,\n"
            "DV Analytics Team"
        ),
    },
}


def _norm_text(text: str) -> str:
    """Lowercase and collapse non-alphanumeric separators to single spaces."""
    cleaned = re.sub(r"[^a-z0-9]+", " ", str(text or "").lower()).strip()
    return re.sub(r"\s+", " ", cleaned)


def detect_workshop_key(raw_value: str, fallback: Optional[str] = None) -> Optional[str]:
    """
    Resolve a free-form workshop/course name from an Excel cell or UI input
    to one of the 6 canonical WORKSHOP_KEYS.

    Matching order:
      1. Exact match against canonical key or alias (normalized)
      2. Word-boundary / phrase match against longer aliases first (prevents
         'excel ai' from colliding with generic substrings, and handles strings
         like 'Gen AI & Agentic AI Workshop' or 'SQL Bootcamp')
      3. Fallback value if provided
    """
    norm = _norm_text(raw_value)
    if not norm or norm == "nan":
        return fallback

    # 1. Exact match on key or alias
    for key in WORKSHOP_KEYS:
        preset = WORKSHOP_PRESETS[key]
        if norm == _norm_text(key) or norm == _norm_text(preset["title"]):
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
    """Return the preset dict for a workshop key (falls back to FDE if unknown)."""
    resolved = detect_workshop_key(workshop_key, fallback="FDE")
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
    """Case-insensitively substitute supported {{Placeholder}} tags."""
    if not template:
        return ""
    resolved_date = date_str.strip() if date_str else datetime.now().strftime("%d-%b-%Y")
    res = str(template)
    res = re.sub(r"\{\{\s*(?:student_|participant_)?name\s*\}\}", str(name).strip(), res, flags=re.IGNORECASE)
    res = re.sub(r"\{\{\s*(?:workshop|workshop_name|course|course_name|topic|program)\s*\}\}", str(workshop).strip(), res, flags=re.IGNORECASE)
    res = re.sub(r"\{\{\s*(?:date|workshop_date|issue_date|completion_date)\s*\}\}", resolved_date, res, flags=re.IGNORECASE)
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
    uses the built-in official preset for `workshop_key`.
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
