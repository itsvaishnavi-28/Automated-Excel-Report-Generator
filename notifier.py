"""
notifier.py
Sends the generated Excel report via email (SMTP).
"""

import smtplib
import os
import logging
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime

logger = logging.getLogger(__name__)


class EmailNotifier:
    """Sends a report file as an email attachment."""

    def __init__(self, smtp_host: str, smtp_port: int,
                 username: str, password: str, use_tls: bool = True):
        self.host      = smtp_host
        self.port      = smtp_port
        self.username  = username
        self.password  = password
        self.use_tls   = use_tls

    def send(self, to: list, subject: str, body: str, attachment_path: str = None):
        msg = MIMEMultipart()
        msg["From"]    = self.username
        msg["To"]      = ", ".join(to)
        msg["Subject"] = subject
        msg.attach(MIMEText(body, "html"))

        if attachment_path and os.path.exists(attachment_path):
            with open(attachment_path, "rb") as f:
                part = MIMEBase("application", "octet-stream")
                part.set_payload(f.read())
            encoders.encode_base64(part)
            part.add_header(
                "Content-Disposition",
                f'attachment; filename="{os.path.basename(attachment_path)}"'
            )
            msg.attach(part)

        try:
            server = smtplib.SMTP(self.host, self.port)
            if self.use_tls:
                server.starttls()
            server.login(self.username, self.password)
            server.sendmail(self.username, to, msg.as_string())
            server.quit()
            logger.info("Email sent to: %s", to)
        except Exception as exc:
            logger.error("Failed to send email: %s", exc, exc_info=True)
            raise

    def send_report(self, recipients: list, report_path: str, period: str = ""):
        subject = f"📊 Automated Excel Report — {period or datetime.now().strftime('%B %Y')}"
        body = f"""
        <html><body>
        <h2 style="color:#1F3864;">Automated Excel Report</h2>
        <p>Please find attached the latest generated Excel report for <b>{period}</b>.</p>
        <p>This report includes:</p>
        <ul>
          <li>Executive Summary with KPIs</li>
          <li>Detailed Sales Data</li>
          <li>Product Analysis</li>
          <li>Regional Breakdown</li>
          <li>Charts &amp; Visualizations</li>
          <li>KPI Dashboard</li>
        </ul>
        <p style="color:#888;">This is an automated message. Do not reply.</p>
        </body></html>
        """
        self.send(recipients, subject, body, report_path)
