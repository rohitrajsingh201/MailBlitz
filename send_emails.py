"""
MailBlitz — Step 2: Send Emails
This script is triggered automatically by Windows Task Scheduler / cron.
It reads 'scheduled_emails.json' and sends all emails via Gmail.
You do NOT run this manually — the OS scheduler runs it at your chosen time.
"""

import smtplib
import os
import sys
import json
from datetime import datetime
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders

SCHEDULED_FILE = "scheduled_emails.json"

# Change this to the folder where your MailBlitz files live
# so Task Scheduler can find scheduled_emails.json
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(SCRIPT_DIR)


def send_email(gmail, password, resume, to_email, subject, body):
    msg = MIMEMultipart()
    msg["Subject"] = subject
    msg["From"]    = gmail
    msg["To"]      = to_email
    msg.attach(MIMEText(body, "plain"))

    if resume and os.path.exists(resume):
        with open(resume, "rb") as f:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(f.read())
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(resume)}"')
        msg.attach(part)

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
        server.login(gmail, password)
        server.sendmail(gmail, to_email, msg.as_string())


def main():
    log_file = f"send_log_{datetime.now().strftime('%Y%m%d_%H%M')}.txt"

    def log(msg):
        print(msg)
        with open(log_file, "a", encoding="utf-8") as f:
            f.write(msg + "\n")

    log(f"\n{'='*55}")
    log(f"  MailBlitz — Sending emails")
    log(f"  Started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    log(f"{'='*55}\n")

    if not os.path.exists(SCHEDULED_FILE):
        log(f"[ERROR]  '{SCHEDULED_FILE}' not found.")
        log("    Run 'python generate_emails.py' first to generate and approve emails.")
        sys.exit(1)

    with open(SCHEDULED_FILE, "r") as f:
        payload = json.load(f)

    gmail    = payload["gmail"]
    password = payload["password"]
    resume   = payload["resume"]
    emails   = payload["emails"]

    log(f"  {len(emails)} emails to send from {gmail}\n")

    success, failed = 0, 0
    import time

    for i, entry in enumerate(emails, 1):
        log(f"  [EMAIL]  [{i}/{len(emails)}] → {entry['hr_name']} at {entry['company']}... ", )
        try:
            send_email(gmail, password, resume, entry["hr_email"], entry["subject"], entry["body"])
            log("    [OK]  Sent!")
            success += 1
            time.sleep(3)
        except Exception as e:
            log(f"    [ERROR]  Failed: {e}")
            failed += 1

    log(f"\n{'='*55}")
    log(f"  Campaign Complete!")
    log(f"  [OK]  Sent:   {success}")
    log(f"  [ERROR]  Failed: {failed}")
    log(f"  Log saved: {log_file}")
    log(f"{'='*55}\n")

    # Remove the scheduled file after sending so it doesn't send again
    if success > 0:
        os.remove(SCHEDULED_FILE)
        log(f"     '{SCHEDULED_FILE}' deleted (emails sent successfully).")

if __name__ == "__main__":
    main()
