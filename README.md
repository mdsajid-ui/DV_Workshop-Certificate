# Automated Certificate Generation and Email Sending System

A Streamlit app that turns an Excel participant list + a certificate template
into personalized PDF certificates, then emails each one out automatically —
with a live progress bar, dashboard, and downloadable reports.

## Features

- **6 Ready-to-Send Workshop Email Presets (Zero Manual Typing):**
  - **FDE** — AI Forward Deployment Engineer (FDE) Workshop
  - **SQL** — SQL & Database Programming Workshop
  - **EXCEL AI** — Excel with AI & Analytics Workshop
  - **PYTHON** — Python Programming & Data Analytics Workshop
  - **SAS** — SAS Programming & Enterprise Analytics Workshop
  - **GEN AI AND AGENTICS** — Generative AI & Agentic AI Workshop
- **Automatic Per-Row Workshop Detection** — include an optional `Workshop` (or `Course` / `Topic`) column in Excel and each participant automatically gets the exact email for their workshop
- Upload an `.xlsx` file with **Name**, **Mobile Number**, **Email ID** (and optional **Workshop**, **Date**) — flexible column matching + built-in Sample Excel download
- Upload a PNG/JPG/PDF certificate template; name placement, size & color are auto-detected (and customizable)
- One-click **Generate Certificates** → saved as `Name_<Workshop>_Certificate.pdf` in `output/certificates/`
- One-click **Test Connection**, **Save to `.env`**, **Send Test Email to Myself**, **Send All Certificates**, and **Retry Failed Only**
- Live email preview (To, Workshop, Attachment, Subject & Body) before bulk sending
- Email address validation before sending (supports Microsoft Graph API OAuth, Outlook/O365 SMTP, Gmail SMTP, and Custom SMTP including SSL port 465)
- Auto-generated `Email_Sending_Report.xlsx` (including `Workshop` column) and `Error_Report.xlsx` after each send
- `email_log.txt` — timestamped log of every send attempt
- Dashboard: total participants, certificates generated, emails sent, failed, success rate
- Download buttons for certificates (.zip), report, error report, and log file
- Credentials read only from environment variables / Streamlit secrets / UI — nothing hardcoded

## Setup

```bash
pip install -r requirements.txt
cp .env.example .env
# edit .env with your real SMTP credentials (or configure directly in the Streamlit UI sidebar)
```

### Configuring your Email Account

#### 🔹 Method 1: Microsoft Graph API (Recommended for Office 365 / Microsoft 365)
Bypasses legacy SMTP AUTH policies. Configure directly in the **Streamlit Web UI sidebar** or in `.env`:

```env
MS_TENANT_ID=your_azure_tenant_id
MS_CLIENT_ID=your_azure_client_id
MS_CLIENT_SECRET=your_azure_client_secret
MS_SENDER_EMAIL=md.sajid@dvdataanalytics.com
```

**Azure App Registration Steps:**
1. Open [portal.azure.com](https://portal.azure.com) ➔ **Microsoft Entra ID** ➔ **App registrations** ➔ **New registration**.
2. Name it `Certificate Email Automation` and click **Register**.
3. Copy **Application (client) ID** and **Directory (tenant) ID**.
4. Go to **Certificates & secrets** ➔ **New client secret** ➔ click **Add** and copy the secret **Value**.
5. Go to **API permissions** ➔ **Add a permission** ➔ **Microsoft Graph** ➔ **Application permissions** ➔ select `Mail.Send` ➔ click **Add permissions**.
6. Click **Grant admin consent for <Your Organization>**.

#### 🔹 Method 2: Outlook / Office 365 (SMTP)
```env
SMTP_HOST=smtp.office365.com
SMTP_PORT=587
SMTP_EMAIL=your_email@outlook.com
SMTP_PASSWORD=your_password_or_app_password
```
*Note: Requires SMTP AUTH enabled in Microsoft 365 Admin Center for work/school accounts.*

#### 🔹 Method 3: Gmail (SMTP)
- Enable 2-Step Verification, then create an [App Password](https://myaccount.google.com/apppasswords) — use that as `SMTP_PASSWORD`. Set `SMTP_HOST=smtp.gmail.com`.

## Run

```bash
streamlit run app.py
```

Then open the local URL Streamlit prints (usually `http://localhost:8501`).

## Usage flow

1. **① Upload & Workshop** — select your workshop (`FDE`, `SQL`, `EXCEL AI`, `PYTHON`, `SAS`, or `GEN AI AND AGENTICS`), upload your Excel list (or include a `Workshop` column for mixed batches) and certificate template, and confirm the live preview.
2. **② Generate** — click **Generate Certificates**; review the generated PDF list.
3. **③ Ready-to-Send Email** — the matching workshop Subject & Body are already pre-filled automatically; inspect the live preview, optionally send yourself a test email, then click **Send All Certificates** (or **Retry Failed Only** if needed).
4. **④ Dashboard** — view KPIs and download the certificates zip, the Excel report, the error report, and the log file.

## File structure

```
app.py                    # Streamlit UI (Lamp Login + 6-Workshop Auto Email Suite)
workshop_templates.py     # Ready-to-send email presets & auto-detection for all 6 workshops
lamp_login.html           # Standalone HTML/CSS/JS Lamp Login template with interactive pull cord
certificate_generator.py  # PIL-based certificate rendering + PDF export
email_sender.py           # SMTP (STARTTLS/SSL) & Microsoft Graph API delivery + connection testing
utils.py                  # Excel validation, optional Workshop/Date detection, .env saving, reports
tests/                    # Automated unit tests
requirements.txt
.env.example
```

## Notes

- Certificates and reports are written to `output/` (created automatically).
- For very large batches (thousands of records), sending happens sequentially
  in one connection to stay within SMTP rate limits — expect it to take a
  while; the progress bar and counters update live throughout.
- SQLite persistence (to resume a partially-completed batch) was left out of
  this version for simplicity, per the spec noting it as optional — the
  Excel report + log file already give you a full audit trail. Ask if you'd
  like resume/retry support added.
