# Automated Certificate Generation and Email Sending System

A Streamlit app that turns an Excel participant list + a certificate template
into personalized PDF certificates, then emails each one out automatically —
with a live progress bar, dashboard, and downloadable reports.

## Features

- Upload an `.xlsx` file with **Name**, **Mobile Number**, **Email ID** columns (flexible column matching, order-independent)
- Upload a PNG/JPG/PDF certificate template; name is drawn centered on top (adjustable font size, position, color)
- One-click **Generate Certificates** → saved as `Name_Certificate.pdf` in `output/certificates/`
- One-click **Send Certificates** → personalized email per participant via SMTP, certificate attached, live progress bar + running Total/Sent/Failed/Pending counts
- Email address validation before sending
- Auto-generated `Email_Sending_Report.xlsx` and `Error_Report.xlsx` after each send
- `email_log.txt` — timestamped log of every send attempt
- Dashboard: total participants, certificates generated, emails sent, failed, success rate
- Download buttons for certificates (.zip), report, error report, and log file
- Credentials read only from environment variables — nothing hardcoded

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

1. **① Upload** — upload your Excel list and certificate template; preview the sample certificate.
2. **② Generate Certificates** — click the button; review the generated list.
3. **③ Send Certificates** — write your subject/body (`{{Name}}` is replaced per participant), click Send, watch the progress bar.
4. **④ Report & Dashboard** — view KPIs and download the certificates zip, the Excel report, the error report, and the log file.

## File structure

```
app.py                    # Streamlit UI and orchestration
certificate_generator.py  # PIL-based certificate rendering + PDF export
email_sender.py           # SMTP wrapper, attachment handling, email validation
utils.py                  # Excel validation, logging, report building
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
