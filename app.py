"""
NexGenU – Google Sheets-Based Automated Email Outreach System
=============================================================
Reads student leads from a Google Sheet, sends personalised welcome
emails via Gmail SMTP, updates status in the sheet, and shows a dashboard.

Last updated: 2026-06-24
"""

import os
import re
import ssl
import time
import json
import smtplib
import logging
import certifi
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.utils import make_msgid, formatdate
from datetime import datetime, timezone, timedelta

import gspread
from google.oauth2.service_account import Credentials
from flask import Flask, render_template, jsonify
from dotenv import load_dotenv
from apscheduler.schedulers.background import BackgroundScheduler

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
load_dotenv()

GOOGLE_SHEET_ID = os.getenv("GOOGLE_SHEET_ID", "")
SHEET_WORKSHEET_NAME = os.getenv("SHEET_WORKSHEET_NAME", "Sheet1")
GOOGLE_CLIENT_EMAIL = os.getenv("GOOGLE_CLIENT_EMAIL", "")
GOOGLE_PRIVATE_KEY = os.getenv("GOOGLE_PRIVATE_KEY", "").replace("\\n", "\n")
GMAIL_ADDRESS = os.getenv("GMAIL_ADDRESS", "")
GMAIL_APP_PASSWORD = os.getenv("GMAIL_APP_PASSWORD", "")
SCHEDULER_INTERVAL_MINUTES = int(os.getenv("SCHEDULER_INTERVAL_MINUTES", "30"))
EMAIL_DELAY_SECONDS = int(os.getenv("EMAIL_DELAY_SECONDS", "5"))
REGISTRATION_URL = os.getenv("REGISTRATION_URL", "https://yourwebsite.com/register")
FLASK_SECRET_KEY = os.getenv("FLASK_SECRET_KEY", "nexgenu-secret-key")
FLASK_DEBUG = os.getenv("FLASK_DEBUG", "False").lower() in ("true", "1", "yes")
FLASK_PORT = int(os.getenv("FLASK_PORT", "5000"))

# IST timezone (UTC+5:30)
IST = timezone(timedelta(hours=5, minutes=30))

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  [%(levelname)s]  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("nexgenu_outreach")

# ---------------------------------------------------------------------------
# In-memory state
# ---------------------------------------------------------------------------
run_log: list[dict] = []
last_run_time: str = "Never"
is_running: bool = False

# ---------------------------------------------------------------------------
# Google Sheets connection
# ---------------------------------------------------------------------------

def get_gspread_client() -> gspread.Client:
    """Build gspread client from environment variables (no JSON file)."""
    creds_info = {
        "type": "service_account",
        "project_id": "nexgenu",
        "private_key_id": "key1",
        "private_key": GOOGLE_PRIVATE_KEY,
        "client_email": GOOGLE_CLIENT_EMAIL,
        "client_id": "",
        "auth_uri": "https://accounts.google.com/o/oauth2/auth",
        "token_uri": "https://oauth2.googleapis.com/token",
        "auth_provider_x509_cert_url": "https://www.googleapis.com/oauth2/v1/certs",
        "client_x509_cert_url": f"https://www.googleapis.com/robot/v1/metadata/x509/{GOOGLE_CLIENT_EMAIL.replace('@', '%40')}",
        "universe_domain": "googleapis.com",
    }
    creds = Credentials.from_service_account_info(creds_info, scopes=SCOPES)
    return gspread.authorize(creds)


def get_sheet(max_retries: int = 3) -> gspread.Worksheet:
    """Connect to the Google Sheet with retries."""
    for attempt in range(1, max_retries + 1):
        try:
            client = get_gspread_client()
            spreadsheet = client.open_by_key(GOOGLE_SHEET_ID)
            worksheet = spreadsheet.worksheet(SHEET_WORKSHEET_NAME)
            return worksheet
        except Exception as e:
            logger.warning("⚠️  Sheet connection attempt %d/%d failed: %s", attempt, max_retries, e)
            if attempt < max_retries:
                time.sleep(3 * attempt)
            else:
                raise


def detect_columns(headers: list[str]) -> dict:
    """
    Auto-detect column indices from header names.
    Returns dict mapping 'name', 'email', 'phone', 'status' to 0-based index.
    """
    col_map = {"name": -1, "email": -1, "phone": -1, "status": -1, "timestamp": -1}

    for i, h in enumerate(headers):
        h_lower = h.strip().lower()
        if h_lower in ("name", "full name", "student name", "first name"):
            col_map["name"] = i
        elif h_lower in ("email", "email address", "email id", "mail", "mail id"):
            col_map["email"] = i
        elif h_lower in ("phone", "phone number", "mobile", "mobile number", "contact", "contact number"):
            col_map["phone"] = i
        elif h_lower in ("email status", "status", "mail status"):
            col_map["status"] = i
        elif h_lower in ("timestamp", "date", "submitted at", "created at"):
            col_map["timestamp"] = i

    return col_map


# ---------------------------------------------------------------------------
# Email helpers
# ---------------------------------------------------------------------------

EMAIL_REGEX = re.compile(r"^[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+$")


def is_valid_email(email: str) -> bool:
    return bool(EMAIL_REGEX.match(email.strip()))


def build_email_body(name: str) -> str:
    """Return the personalised plain-text email body."""
    return f"""NexGenU

AI-Powered Career Success Ecosystem

Hello {name},

Thank you for joining NexGenU.

We are delighted to welcome you to a community dedicated to helping students build successful careers through technology, mentorship, industry exposure, and career-focused opportunities.

At NexGenU, our mission is to bridge the gap between education and employment by providing students with the guidance, skills, and opportunities needed to thrive in today's competitive world.

### What You Get with NexGenU

🤖 AI-Powered Career Guidance
💼 Internship Opportunities
🎯 Placement Preparation & Career Readiness
📄 ATS-Friendly Resume Building
🎤 Mock Interviews & Career Coaching
🤝 Recruiter Connections & Hiring Opportunities
🏛️ Government Job Preparation Support
🚀 Startup & Entrepreneurship Support
💡 Hackathons, Innovation Challenges & Competitions
🎓 Alumni Mentorship & Professional Networking
🛠️ Industry-Relevant Skill Development Programs
🏆 Dedicated Placement Assistance & Career Support

### Join Our Student Community

Stay connected with fellow students and receive updates on internships, workshops, hackathons, career opportunities, and exclusive NexGenU announcements.

📱 WhatsApp Community
https://chat.whatsapp.com/LELSGg21pvw5b223CU9JKX?s=sh&p=a&mlu=4

### Exclusive Student Benefits

📸 Follow NexGenU on Instagram and receive **50% OFF** on future course registrations.
Instagram: https://www.instagram.com/nexgenu_/

👥 Refer 10 students to join and follow the NexGenU community and receive an **additional 15% OFF** on your course registration.

### How to Claim Your Benefits

1. Follow NexGenU on Instagram.
2. Join the WhatsApp Community.
3. Refer 10 students to the NexGenU community.
4. Share proof with our support team.
5. Receive your discount benefits during enrollment.

We are excited to support your academic, professional, and career growth journey.

Thank you for choosing NexGenU.

Best Regards,

NexGenU Team
AI-Powered Career Success Ecosystem
📧 nexgenu.technologies@gmail.com

Empowering Students. Building Careers. Creating Futures.

If you no longer wish to receive emails from NexGenU, simply reply with "UNSUBSCRIBE"."""


def build_html_email_body(name: str) -> str:
    """Return a styled HTML version of the email."""
    return f"""<!DOCTYPE html>
<html>
<head><meta charset="utf-8"></head>
<body style="font-family:'Segoe UI',Arial,sans-serif;background:#f4f6fb;margin:0;padding:0;">
<table width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;margin:30px auto;background:#ffffff;border-radius:12px;overflow:hidden;box-shadow:0 2px 12px rgba(0,0,0,0.08);">
  <tr>
    <td style="background:linear-gradient(135deg,#6C63FF,#3B82F6);padding:30px 40px;">
      <h1 style="color:#fff;margin:0;font-size:26px;">NexGenU</h1>
      <p style="color:rgba(255,255,255,0.85);margin:6px 0 0;font-size:14px;">AI-Powered Career Success Ecosystem</p>
    </td>
  </tr>
  <tr>
    <td style="padding:32px 40px;">
      <p style="font-size:16px;color:#1e293b;">Hello <strong>{name}</strong>,</p>
      <p style="font-size:15px;color:#475569;line-height:1.7;">
        Thank you for joining <strong>NexGenU</strong>.
      </p>
      <p style="font-size:15px;color:#475569;line-height:1.7;">
        We are delighted to welcome you to a community dedicated to helping students build successful careers through technology, mentorship, industry exposure, and career-focused opportunities.
      </p>
      <p style="font-size:15px;color:#475569;line-height:1.7;">
        At NexGenU, our mission is to bridge the gap between education and employment by providing students with the guidance, skills, and opportunities needed to thrive in today's competitive world.
      </p>
      
      <p style="font-size:16px;color:#1e293b;line-height:1.7;font-weight:600;margin-top:24px;">
        What You Get with NexGenU
      </p>
      <ul style="font-size:15px;color:#475569;line-height:2;padding-left:20px;">
        <li>🤖 AI-Powered Career Guidance</li>
        <li>💼 Internship Opportunities</li>
        <li>🎯 Placement Preparation &amp; Career Readiness</li>
        <li>📄 ATS-Friendly Resume Building</li>
        <li>🎤 Mock Interviews &amp; Career Coaching</li>
        <li>🤝 Recruiter Connections &amp; Hiring Opportunities</li>
        <li>🏛️ Government Job Preparation Support</li>
        <li>🚀 Startup &amp; Entrepreneurship Support</li>
        <li>💡 Hackathons, Innovation Challenges &amp; Competitions</li>
        <li>🎓 Alumni Mentorship &amp; Professional Networking</li>
        <li>🛠️ Industry-Relevant Skill Development Programs</li>
        <li>🏆 Dedicated Placement Assistance &amp; Career Support</li>
      </ul>

      <div style="background:#f0fdf4;border:1px solid #bbf7d0;border-radius:8px;padding:20px;margin:24px 0;">
        <p style="font-size:15px;color:#166534;margin:0 0 10px;font-weight:600;">📱 Join Our Student Community</p>
        <p style="font-size:14px;color:#475569;margin:0 0 14px;line-height:1.6;">
          Stay connected with fellow students and receive updates on internships, workshops, hackathons, career opportunities, and exclusive NexGenU announcements.
        </p>
        <a href="https://chat.whatsapp.com/LELSGg21pvw5b223CU9JKX?s=sh&amp;p=a&amp;mlu=4" style="background:#25D366;color:#fff;padding:12px 28px;border-radius:8px;text-decoration:none;font-size:14px;font-weight:600;display:inline-block;">Join WhatsApp Community →</a>
      </div>

      <p style="font-size:16px;color:#1e293b;line-height:1.7;font-weight:600;margin-top:24px;">
        Exclusive Student Benefits
      </p>
      <ul style="font-size:15px;color:#475569;line-height:2;padding-left:20px;">
        <li>📸 Follow NexGenU on Instagram and receive <strong>50% OFF</strong> on future course registrations.<br>
        Instagram: <a href="https://www.instagram.com/nexgenu_/" style="color:#6366f1;text-decoration:none;">https://www.instagram.com/nexgenu_/</a></li>
        <li>👥 Refer 10 students to join and follow the NexGenU community and receive an <strong>additional 15% OFF</strong> on your course registration.</li>
      </ul>

      <p style="font-size:16px;color:#1e293b;line-height:1.7;font-weight:600;margin-top:24px;">
        How to Claim Your Benefits
      </p>
      <ol style="font-size:15px;color:#475569;line-height:2;padding-left:20px;">
        <li>Follow NexGenU on Instagram.</li>
        <li>Join the WhatsApp Community.</li>
        <li>Refer 10 students to the NexGenU community.</li>
        <li>Share proof with our support team.</li>
        <li>Receive your discount benefits during enrollment.</li>
      </ol>

      <p style="font-size:15px;color:#475569;line-height:1.7;margin-top:24px;">
        We are excited to support your academic, professional, and career growth journey.
      </p>
      <p style="font-size:15px;color:#475569;line-height:1.7;">
        Thank you for choosing NexGenU.
      </p>
    </td>
  </tr>
  <tr>
    <td style="background:#f8fafc;padding:20px 40px;border-top:1px solid #e2e8f0;">
      <p style="font-size:13px;color:#94a3b8;margin:0;">Best Regards,<br><strong style="color:#475569;">NexGenU Team</strong><br>AI-Powered Career Success Ecosystem<br>📧 <a href="mailto:nexgenu.technologies@gmail.com" style="color:#6366f1;text-decoration:none;">nexgenu.technologies@gmail.com</a></p>
      <p style="font-size:13px;color:#64748b;margin-top:10px;font-style:italic;">Empowering Students. Building Careers. Creating Futures.</p>
      <p style="font-size:11px;color:#94a3b8;margin-top:16px;">If you no longer wish to receive emails from NexGenU, simply reply with "UNSUBSCRIBE".</p>
    </td>
  </tr>
</table>
</body>
</html>"""


def send_email(to_email: str, name: str) -> bool:
    """Send a personalised welcome email via Gmail SMTP with retries."""
    subject = "Welcome to NexGenU – Your AI-Powered Career Journey Starts Now 🚀"

    msg = MIMEMultipart("alternative")
    msg["From"] = f"NexGenU <{GMAIL_ADDRESS}>"
    msg["To"] = to_email
    msg["Subject"] = subject
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=GMAIL_ADDRESS.split('@')[1] if '@' in GMAIL_ADDRESS else 'gmail.com')
    msg["Reply-To"] = GMAIL_ADDRESS
    msg["List-Unsubscribe"] = f"<mailto:{GMAIL_ADDRESS}?subject=Unsubscribe>"
    msg.attach(MIMEText(build_email_body(name), "plain"))
    msg.attach(MIMEText(build_html_email_body(name), "html"))

    for attempt in range(1, 4):
        try:
            context = ssl.create_default_context(cafile=certifi.where())
            with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30, context=context) as server:
                server.login(GMAIL_ADDRESS, GMAIL_APP_PASSWORD)
                server.sendmail(GMAIL_ADDRESS, to_email, msg.as_string())
            logger.info("✅  Email SENT to %s (%s)", name, to_email)
            return True
        except Exception as exc:
            logger.warning("⚠️  SMTP attempt %d/3 for %s failed: %s", attempt, to_email, exc)
            if attempt < 3:
                time.sleep(3 * attempt)
    logger.error("❌  FAILED to send email to %s (%s) after 3 attempts", name, to_email)
    return False


# ---------------------------------------------------------------------------
# Core processing logic
# ---------------------------------------------------------------------------

def process_pending_emails() -> dict:
    """Scan the Google Sheet for pending rows, send emails, update status."""
    global last_run_time, is_running

    if is_running:
        logger.warning("⏳  Previous run still in progress — skipping.")
        return {"skipped": True}

    is_running = True
    summary = {"processed": 0, "sent": 0, "failed": 0, "skipped_invalid": 0, "errors": []}

    try:
        logger.info("=" * 50)
        logger.info("📋  Starting email processing run...")

        ws = get_sheet()
        all_rows = ws.get_all_values()

        if len(all_rows) <= 1:
            logger.info("Sheet has no data rows (only header).")
            now = datetime.now(IST).strftime("%Y-%m-%d %H:%M:%S IST")
            last_run_time = now
            summary["run_time"] = now
            return summary

        # Auto-detect columns from header
        headers = all_rows[0]
        col_map = detect_columns(headers)
        logger.info("📊  Headers found: %s", headers)
        logger.info("📊  Column mapping: %s", col_map)

        if col_map["email"] == -1:
            logger.error("❌  Could not find an 'Email' column in headers: %s", headers)
            summary["errors"].append("No 'Email' column found in sheet headers")
            return summary

        if col_map["name"] == -1:
            logger.warning("⚠️  No 'Name' column found — will use 'Student' as default name")

        # Add 'Email Status' column if not found
        status_col_idx = col_map["status"]
        if status_col_idx == -1:
            # Add it as the next column after the last header
            status_col_idx = len(headers)
            ws.update_cell(1, status_col_idx + 1, "Email Status")
            col_map["status"] = status_col_idx
            logger.info("✅  Added 'Email Status' header at column %d", status_col_idx + 1)

        data_rows = all_rows[1:]
        pending_count = 0
        for row in data_rows:
            status = ""
            if len(row) > status_col_idx:
                status = row[status_col_idx].strip().lower()
            if status in ("", "pending"):
                pending_count += 1

        logger.info("📊  Total rows: %d | Pending: %d", len(data_rows), pending_count)

        if pending_count == 0:
            logger.info("✅  No pending emails to send.")
            now = datetime.now(IST).strftime("%Y-%m-%d %H:%M:%S IST")
            last_run_time = now
            summary["run_time"] = now
            return summary

        for row_idx, row in enumerate(data_rows, start=2):  # row 2 onwards in sheet
            # Get status
            status = ""
            if len(row) > status_col_idx:
                status = row[status_col_idx].strip().lower()

            if status not in ("", "pending"):
                continue

            # Get email
            email = row[col_map["email"]].strip() if col_map["email"] < len(row) else ""

            # Get name
            name = ""
            if col_map["name"] != -1 and col_map["name"] < len(row):
                name = row[col_map["name"]].strip()
            if not name:
                name = "Student"

            # Validate email
            if not email or not is_valid_email(email):
                logger.warning("⚠️  Row %d: invalid email '%s' — skipping", row_idx, email)
                try:
                    ws.update_cell(row_idx, status_col_idx + 1, "Failed – Invalid Email")
                except Exception:
                    pass
                summary["skipped_invalid"] += 1
                continue

            summary["processed"] += 1
            logger.info("📧  Row %d: Sending to %s (%s)...", row_idx, name, email)

            # Send email
            success = send_email(email, name)
            if success:
                try:
                    ws.update_cell(row_idx, status_col_idx + 1, "Sent")
                except Exception as e:
                    logger.error("Could not update sheet status: %s", e)
                summary["sent"] += 1
            else:
                try:
                    ws.update_cell(row_idx, status_col_idx + 1, "Failed")
                except Exception as e:
                    logger.error("Could not update sheet status: %s", e)
                summary["failed"] += 1
                summary["errors"].append(f"Row {row_idx}: {email}")

            # Delay between emails
            if EMAIL_DELAY_SECONDS > 0:
                time.sleep(EMAIL_DELAY_SECONDS)

        now = datetime.now(IST).strftime("%Y-%m-%d %H:%M:%S IST")
        last_run_time = now
        summary["run_time"] = now

        run_log.append(summary)
        if len(run_log) > 50:
            run_log.pop(0)

        logger.info(
            "🏁  Run complete — Processed: %d | Sent: %d | Failed: %d | Invalid: %d",
            summary["processed"], summary["sent"], summary["failed"], summary["skipped_invalid"],
        )

    except Exception as exc:
        logger.exception("💥  Error during processing: %s", exc)
        summary["errors"].append(str(exc))
        now = datetime.now(IST).strftime("%Y-%m-%d %H:%M:%S IST")
        last_run_time = now
        summary["run_time"] = now
    finally:
        is_running = False

    return summary


def get_dashboard_stats() -> dict:
    """Read the sheet and compute live dashboard numbers."""
    try:
        ws = get_sheet()
        all_rows = ws.get_all_values()

        if len(all_rows) <= 1:
            return {
                "total_leads": 0, "sent": 0, "failed": 0, "pending": 0,
                "last_run_time": last_run_time,
                "scheduler_interval": SCHEDULER_INTERVAL_MINUTES,
                "is_running": is_running,
            }

        col_map = detect_columns(all_rows[0])
        status_col_idx = col_map["status"]

        total = len(all_rows) - 1
        sent = failed = pending = 0

        for row in all_rows[1:]:
            status = ""
            if status_col_idx != -1 and len(row) > status_col_idx:
                status = row[status_col_idx].strip().lower()
            if status == "sent":
                sent += 1
            elif status.startswith("failed"):
                failed += 1
            else:
                pending += 1

        return {
            "total_leads": total, "sent": sent, "failed": failed, "pending": pending,
            "last_run_time": last_run_time,
            "scheduler_interval": SCHEDULER_INTERVAL_MINUTES,
            "is_running": is_running,
        }
    except Exception as exc:
        logger.error("Dashboard stats error: %s", exc)
        return {
            "total_leads": "—", "sent": "—", "failed": "—", "pending": "—",
            "last_run_time": last_run_time,
            "scheduler_interval": SCHEDULER_INTERVAL_MINUTES,
            "is_running": is_running,
            "error": str(exc),
        }


def get_recent_leads(limit: int = 20) -> list[dict]:
    """Return the most recent leads from the sheet."""
    try:
        ws = get_sheet()
        all_rows = ws.get_all_values()

        if len(all_rows) <= 1:
            return []

        col_map = detect_columns(all_rows[0])
        leads = []

        for row in all_rows[1:]:
            lead = {
                "timestamp": row[col_map["timestamp"]] if col_map["timestamp"] != -1 and col_map["timestamp"] < len(row) else "",
                "name": row[col_map["name"]] if col_map["name"] != -1 and col_map["name"] < len(row) else "",
                "email": row[col_map["email"]] if col_map["email"] != -1 and col_map["email"] < len(row) else "",
                "phone": row[col_map["phone"]] if col_map["phone"] != -1 and col_map["phone"] < len(row) else "",
                "status": "Pending",
            }
            if col_map["status"] != -1 and col_map["status"] < len(row) and row[col_map["status"]].strip():
                lead["status"] = row[col_map["status"]].strip()
            leads.append(lead)

        return list(reversed(leads[-limit:]))
    except Exception as exc:
        logger.error("Error fetching recent leads: %s", exc)
        return []


# ---------------------------------------------------------------------------
# Flask application
# ---------------------------------------------------------------------------

app = Flask(__name__)
app.secret_key = FLASK_SECRET_KEY


@app.route("/")
def dashboard():
    stats = get_dashboard_stats()
    leads = get_recent_leads(20)
    return render_template("dashboard.html", stats=stats, leads=leads, run_log=run_log[-10:])


@app.route("/api/stats")
def api_stats():
    return jsonify(get_dashboard_stats())


@app.route("/api/leads")
def api_leads():
    return jsonify(get_recent_leads(20))


@app.route("/api/run-now", methods=["POST"])
def api_run_now():
    summary = process_pending_emails()
    return jsonify(summary)


@app.route("/api/run-log")
def api_run_log():
    return jsonify(run_log[-10:])


# ---------------------------------------------------------------------------
# Startup connection test
# ---------------------------------------------------------------------------

def test_connections():
    """Test both Google Sheets and Gmail at startup."""
    ok = True

    # Test Google Sheets
    logger.info("🔍  Testing Google Sheets connection...")
    try:
        ws = get_sheet()
        all_rows = ws.get_all_values()
        headers = all_rows[0] if all_rows else []
        logger.info("✅  Google Sheets OK! %d rows found.", len(all_rows))
        logger.info("   Headers: %s", headers)
        col_map = detect_columns(headers)
        logger.info("   Column mapping: %s", col_map)
        if col_map["email"] == -1:
            logger.error("   ❌  No 'Email' column found in headers!")
            ok = False
    except Exception as e:
        logger.error("❌  Google Sheets FAILED: %s", e)
        ok = False

    # Test Gmail SMTP
    logger.info("🔍  Testing Gmail SMTP connection...")
    try:
        context = ssl.create_default_context(cafile=certifi.where())
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30, context=context) as server:
            server.login(GMAIL_ADDRESS, GMAIL_APP_PASSWORD)
        logger.info("✅  Gmail SMTP OK! Logged in as %s", GMAIL_ADDRESS)
    except Exception as e:
        logger.error("❌  Gmail SMTP FAILED: %s", e)
        ok = False

    return ok


# ---------------------------------------------------------------------------
# Scheduler
# ---------------------------------------------------------------------------

scheduler = BackgroundScheduler(daemon=True)
scheduler.add_job(
    process_pending_emails,
    "interval",
    minutes=SCHEDULER_INTERVAL_MINUTES,
    id="email_outreach",
    replace_existing=True,
    max_instances=1,
    next_run_time=datetime.now(IST) + timedelta(seconds=30),
)


def start_app():
    """Initialise scheduler — called both locally and by gunicorn."""
    logger.info("=" * 60)
    logger.info("  NexGenU Email Outreach System")
    logger.info("  Gmail: %s", GMAIL_ADDRESS)
    logger.info("  Sheet ID: %s", GOOGLE_SHEET_ID[:20] + "..." if len(GOOGLE_SHEET_ID) > 20 else GOOGLE_SHEET_ID)
    logger.info("  Worksheet: %s", SHEET_WORKSHEET_NAME)
    logger.info("  Scheduler: every %d minutes", SCHEDULER_INTERVAL_MINUTES)
    logger.info("=" * 60)

    connections_ok = test_connections()

    if connections_ok:
        scheduler.start()
        logger.info("🚀  Scheduler started! First run in 30 seconds.")
    else:
        logger.warning("⚠️  Connection issues detected. Fix errors above and restart.")
        logger.warning("   Starting dashboard anyway so you can see the errors.")


# Auto-start when loaded by gunicorn (--preload)
start_app()


# ---------------------------------------------------------------------------
# Entry point (local development)
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=FLASK_PORT, debug=FLASK_DEBUG)

