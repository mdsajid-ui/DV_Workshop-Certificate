# DV Analytics — Automated Workshop Certificate & Email Suite

A fully automated Streamlit web application for DV Analytics that turns a
workshop selection, date, and Excel participant sheet into print-ready official
PDF certificates and personalized emails — with **zero template uploading and
zero copy-pasting**.

## How It Works (3-Step Automation)

1. **Select Workshop & Date** — pick from 7 built-in official DV Analytics workshops (`Power BI`, `Excel Basic & Advanced`, `SQL`, `Python Programming & AI`, `SAS Base & Advance`, `Forward Deployment Engineering`, `Gen AI & Agentic AI`) and pick the workshop date from the calendar.
2. **Upload Participant Excel Sheet** — drag and drop `.xlsx`, `.xls`, or `.csv` (only `Name` and `Email ID` are required; `Mobile Number`, `Workshop`, and `Date` are detected automatically if present).
3. **Preview & 1-Click Send** — inspect the exact live certificate preview (with student name, workshop title, chosen date, and highlights) alongside the exact auto-filled email preview, then click **Send Certificates to All Participants**.
4. **Click Dashboard & Reports** — view instant KPIs (Total, Generated, Sent, Failed, Success Rate), search/filter participants, browse past workshop batches, and download `.zip` certificates, Excel reports, error reports, and logs.

## Built-in Workshops

| Workshop | Certificate Title | Email Workshop Name |
| --- | --- | --- |
| **Power BI** | `POWER BI` | Power BI Workshop |
| **Excel Basic & Advanced** | `EXCEL BASIC & ADVANCED` | Basic and Advanced Excel Workshop |
| **SQL** | `STRUCTURED QUERY LANGUAGE` | Structured Query Language (SQL) Workshop |
| **Python Programming & AI** | `Python Programming & AI` | Python Programming & AI Workshop |
| **SAS Base & Advance** | `SAS Base And Advance` | Base and Advanced SAS Workshop |
| **Forward Deployment Engineering** | `Forward Deployment Engineering` | Forward Deployment Engineering (FDE) Workshop |
| **Gen AI & Agentic AI** | `Gen AI And Agentic AI` | Generative AI and Agentic AI Workshop |

## Setup & Run

```bash
pip install -r requirements.txt
cp .env.example .env
# Edit .env once (or configure directly in the sidebar and click "Save .env")
streamlit run app.py
```

## Project Structure

```
app.py                      # Streamlined 2-tab Streamlit UI (Send Certificates + Dashboard)
certificate_generator.py    # Built-in official DV Analytics PDF certificate renderer
workshop_templates.py       # 7 workshop presets + official DV Data & Analytics email body
email_sender.py             # Microsoft Graph API OAuth & SMTP delivery
utils.py                    # Flexible Excel/CSV parsing, .env saving & persistent batch history
assets/                     # Bundled official certificate canvas & fonts (works on Windows/Linux/Cloud)
tests/                      # Automated unit tests (pytest)
```
