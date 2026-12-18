"""
email_sender.py
----------------
Handles SMTP and Microsoft Graph API email delivery with certificate attachments.
Credentials are read from environment variables, Streamlit secrets, or explicit
UI parameters — never hardcoded.
"""

import base64
import os
import re
import smtplib
import ssl
from email.message import EmailMessage
from email.utils import formataddr

import requests

from utils import get_secret

EMAIL_REGEX = re.compile(r"^[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+$")
EMAIL_SENDER_AUTO_FALLBACK = True


def is_valid_email(email: str) -> bool:
    if not email or not isinstance(email, str):
        return False
    return bool(EMAIL_REGEX.match(email.strip()))


class SMTPConfig:
    """Loads SMTP credentials/settings from environment variables, Streamlit secrets, or explicit parameters."""

    OUTLOOK_DOMAINS = ("outlook.com", "hotmail.com", "live.com", "msn.com", "office365.com")

    def __init__(
        self,
        host: str = None,
        port: int = None,
        username: str = None,
        password: str = None,
        sender_name: str = None,
    ):
        self.username = (
            username if username is not None else get_secret("SMTP_EMAIL", "")
        ).strip()
        self.password = (
            password if password is not None else get_secret("SMTP_PASSWORD", "")
        ).strip()
        self.sender_name = (
            sender_name if sender_name is not None else get_secret("SMTP_SENDER_NAME", "DV Analytics Team")
        ).strip() or "DV Analytics Team"

        env_host = get_secret("SMTP_HOST", "")
        if host:
            self.host = host.strip()
        elif env_host:
            self.host = env_host.strip()
        elif any(self.username.lower().endswith(d) for d in self.OUTLOOK_DOMAINS):
            self.host = "smtp.office365.com"
        else:
            self.host = "smtp.gmail.com"

        env_port = get_secret("SMTP_PORT", "")
        if port is not None:
            self.port = int(port)
        elif env_port:
            try:
                self.port = int(env_port)
            except (ValueError, TypeError):
                self.port = 587
        else:
            self.port = 587

    def is_configured(self) -> bool:
        return bool(self.username and self.password)


class EmailSender:
    def __init__(self, config: SMTPConfig = None):
        self.config = config or SMTPConfig()
        self._server = None

    def _format_disconnect_error(
        self, exc: Exception, stage: str = "connect", attempted_ports: list = None
    ) -> RuntimeError:
        ports_str = (
            ", ".join(str(p) for p in attempted_ports)
            if attempted_ports
            else str(self.config.port)
        )
        host_port = f"{self.config.host}:{ports_str}"
        host_l = (self.config.host or "").lower()
        if any(k in host_l for k in ("office365", "outlook", "hotmail", "live.com")):
            hint = (
                "Microsoft 365 / Outlook closed the SMTP connection (this happens when SMTP AUTH is disabled "
                "for your mailbox or Security Defaults blocks Basic Auth). Switch Email Delivery Method in the "
                "sidebar to 'Microsoft Graph API (Office 365 OAuth)' or 'Gmail (SMTP)' with an App Password."
            )
        elif "gmail" in host_l:
            hint = (
                "Gmail closed the connection. Verify: (1) 2-Step Verification is ON and Password is a "
                "16-character Google App Password (not your regular password), (2) Sender Email matches "
                "the exact Google/Workspace account, and (3) your cloud host allows outbound SMTP on port 465 or 587."
            )
        else:
            hint = (
                "The mail server closed the connection unexpectedly. Verify your SMTP Host, username, "
                "and password in the sidebar (Custom SMTP), and check whether your host uses port 465 (SSL) or 587 (STARTTLS)."
            )
        return RuntimeError(
            f"SMTP server {host_port} closed the connection [stage: {stage}] ({exc}). {hint}"
        )

    def _connect_once(self, port: int):
        """Attempt one full SMTP connect + TLS + login cycle on `port`, tracking exact stage."""
        context = ssl.create_default_context()
        stage = "connect"
        try:
            if port == 465:
                self._server = smtplib.SMTP_SSL(
                    self.config.host, port, context=context, timeout=30
                )
            else:
                self._server = smtplib.SMTP(self.config.host, port, timeout=30)
                stage = "ehlo"
                self._server.ehlo()
                stage = "starttls"
                self._server.starttls(context=context)
                stage = "ehlo"
                self._server.ehlo()

            stage = "login"
            # Strip accidental spaces in App Passwords (e.g. Gmail's 4-char blocks)
            cleaned_password = self.config.password.replace(" ", "").strip()
            self._server.login(self.config.username.strip(), cleaned_password)
        except Exception as exc:
            self.close()
            exc._smtp_stage = stage  # type: ignore[attr-defined]
            raise

    def connect(self):
        """Open an SMTP connection, automatically falling back between ports 465 (SSL) and 587 (STARTTLS)."""
        if not self.config.is_configured():
            raise RuntimeError(
                "SMTP credentials are not configured. Set SMTP_EMAIL and "
                "SMTP_PASSWORD in the sidebar or in .env (see .env.example)."
            )

        primary_port = int(self.config.port or 587)
        host_l = (self.config.host or "").lower()
        is_office365 = any(k in host_l for k in ("office365", "outlook", "hotmail", "live.com"))

        ports_to_try = [primary_port]
        if not is_office365:
            alt_port = 465 if primary_port == 587 else (587 if primary_port == 465 else None)
            if alt_port is not None:
                ports_to_try.append(alt_port)

        last_exc = None
        last_stage = "connect"
        attempted = []
        recoverable = (smtplib.SMTPServerDisconnected, TimeoutError, ConnectionError, ssl.SSLError, OSError)

        for port in ports_to_try:
            attempted.append(port)
            try:
                self._connect_once(port)
                self.config.port = port
                return self
            except recoverable as exc:
                last_exc = exc
                last_stage = getattr(exc, "_smtp_stage", "connect")
                continue
            except Exception:
                raise

        raise self._format_disconnect_error(
            last_exc, stage=last_stage, attempted_ports=attempted
        ) from last_exc

    def test_connection(self) -> str:
        """Verify SMTP login works and close cleanly. Returns a status message."""
        with self:
            return f"Connected successfully to {self.config.host}:{self.config.port} as {self.config.username}"

    def close(self):
        if self._server is not None:
            try:
                self._server.quit()
            except Exception:
                pass
            self._server = None

    def __enter__(self):
        return self.connect()

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()

    def send(self, to_email: str, subject: str, body: str, attachment_path: str = None):
        """Send a single email with an optional file attachment. Raises on failure."""
        if not is_valid_email(to_email):
            raise ValueError(f"Invalid email address: {to_email}")

        msg = EmailMessage()
        msg["Subject"] = subject
        msg["From"] = formataddr((self.config.sender_name, self.config.username.strip()))
        msg["To"] = to_email.strip()
        msg.set_content(body)

        if attachment_path and os.path.exists(attachment_path):
            with open(attachment_path, "rb") as f:
                data = f.read()
            filename = os.path.basename(attachment_path)
            msg.add_attachment(
                data, maintype="application", subtype="pdf", filename=filename
            )

        if self._server is None:
            with self:
                try:
                    self._server.send_message(msg)
                except smtplib.SMTPServerDisconnected as e:
                    raise self._format_disconnect_error(e, stage="send_message") from e
        else:
            try:
                self._server.send_message(msg)
            except smtplib.SMTPServerDisconnected:
                # Reconnect once if the idle/persistent connection dropped mid-batch
                self.close()
                self.connect()
                try:
                    self._server.send_message(msg)
                except smtplib.SMTPServerDisconnected as e:
                    raise self._format_disconnect_error(e, stage="send_message") from e


class GraphConfig:
    """Loads Microsoft Graph OAuth2 credentials from environment variables, Streamlit secrets, or parameters."""

    def __init__(
        self,
        tenant_id: str = None,
        client_id: str = None,
        client_secret: str = None,
        sender_email: str = None,
    ):
        self.tenant_id = (
            tenant_id if tenant_id is not None else get_secret("MS_TENANT_ID", "")
        ).strip()
        self.client_id = (
            client_id if client_id is not None else get_secret("MS_CLIENT_ID", "")
        ).strip()
        self.client_secret = (
            client_secret if client_secret is not None else get_secret("MS_CLIENT_SECRET", "")
        ).strip()
        self.sender_email = (
            sender_email
            if sender_email is not None
            else get_secret("MS_SENDER_EMAIL", get_secret("SMTP_EMAIL", ""))
        ).strip()

    def is_configured(self) -> bool:
        return bool(self.tenant_id and self.client_id and self.client_secret and self.sender_email)


class MSGraphSender:
    """Sends emails via Microsoft Graph API (OAuth 2.0 Client Credentials flow)."""

    def __init__(self, config: GraphConfig = None):
        self.config = config or GraphConfig()
        self._access_token = None

    def connect(self):
        """Acquire an OAuth 2.0 access token from Azure AD / Microsoft Entra ID."""
        if not self.config.is_configured():
            raise RuntimeError(
                "Microsoft Graph API credentials are not configured. Provide Tenant ID, Client ID, Client Secret, and Sender Email."
            )

        token_url = f"https://login.microsoftonline.com/{self.config.tenant_id}/oauth2/v2.0/token"
        payload = {
            "client_id": self.config.client_id,
            "client_secret": self.config.client_secret,
            "scope": "https://graph.microsoft.com/.default",
            "grant_type": "client_credentials",
        }

        resp = requests.post(token_url, data=payload, timeout=30)
        if resp.status_code != 200:
            err_data = resp.json() if "json" in resp.headers.get("Content-Type", "") else {}
            err_msg = err_data.get("error_description", resp.text)
            raise RuntimeError(f"Microsoft OAuth Authentication failed ({resp.status_code}): {err_msg}")

        self._access_token = resp.json().get("access_token")
        return self

    def test_connection(self) -> str:
        """Verify OAuth token acquisition works and close cleanly."""
        with self:
            return f"Authenticated with Microsoft Graph API for {self.config.sender_email}"

    def close(self):
        self._access_token = None

    def __enter__(self):
        return self.connect()

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()

    def send(self, to_email: str, subject: str, body: str, attachment_path: str = None):
        """Send email via graph.microsoft.com/v1.0/users/{sender_email}/sendMail"""
        if not is_valid_email(to_email):
            raise ValueError(f"Invalid email address: {to_email}")

        if not self._access_token:
            self.connect()

        headers = {
            "Authorization": f"Bearer {self._access_token}",
            "Content-Type": "application/json",
        }

        attachments = []
        if attachment_path and os.path.exists(attachment_path):
            with open(attachment_path, "rb") as f:
                content_bytes = base64.b64encode(f.read()).decode("utf-8")
            filename = os.path.basename(attachment_path)
            attachments.append({
                "@odata.type": "#microsoft.graph.fileAttachment",
                "name": filename,
                "contentType": "application/pdf",
                "contentBytes": content_bytes,
            })

        body_payload = {
            "message": {
                "subject": subject,
                "body": {
                    "contentType": "Text",
                    "content": body,
                },
                "toRecipients": [
                    {
                        "emailAddress": {
                            "address": to_email.strip(),
                        }
                    }
                ],
                "attachments": attachments,
            },
            "saveToSentItems": "true",
        }

        endpoint = f"https://graph.microsoft.com/v1.0/users/{self.config.sender_email}/sendMail"
        resp = requests.post(endpoint, headers=headers, json=body_payload, timeout=30)
        if resp.status_code not in (200, 202):
            err_data = resp.json() if "json" in resp.headers.get("Content-Type", "") else resp.text
            raise RuntimeError(f"Microsoft Graph API sendMail failed ({resp.status_code}): {err_data}")
