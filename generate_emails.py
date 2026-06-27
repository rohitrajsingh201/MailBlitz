"""
MailBlitz — Step 1: Generate Emails
Run this manually. It reads your HR sheet, generates personalised emails,
saves a Word doc preview, asks for your approval, then saves emails to
'scheduled_emails.json' for the sender script to pick up at 9 AM.
"""

import pandas as pd
import time
import getpass
import os
import sys
import json
from datetime import datetime
from google import genai
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

DETAILS_FILE       = "my_details.txt"
SCHEDULED_FILE     = "scheduled_emails.json"
MAX_RETRIES        = 5
RETRY_WAIT         = 30


# ══════════════════════════════════════════════
#  HELPERS
# ══════════════════════════════════════════════

def ask(prompt, default=None, secret=False):
    display = f"  {prompt}"
    if default:
        display += f" [{default}]"
    display += ": "
    if secret:
        val = getpass.getpass(display)
    else:
        val = input(display).strip()
    return val if val else (default or "")

def load_details_file(filepath):
    data = {}
    with open(filepath, "r") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            if "=" in line:
                key, _, value = line.partition("=")
                data[key.strip()] = value.strip()
    return data


# ══════════════════════════════════════════════
#  STEP 1 — COLLECT USER INFO
# ══════════════════════════════════════════════

def collect_info():
    print("\n" + "═"*58)
    print("   MailBlitz — Step 1: Generate Emails")
    print("═"*58)

    if os.path.exists(DETAILS_FILE):
        print(f"\n  ✅  Found '{DETAILS_FILE}' — loading your saved details...\n")
        raw = load_details_file(DETAILS_FILE)
        info = {
            "name":       raw.get("YOUR_NAME", ""),
            "role":       raw.get("YOUR_ROLE", ""),
            "experience": raw.get("YOUR_EXPERIENCE", ""),
            "skills":     raw.get("YOUR_SKILLS", ""),
            "portfolio":  raw.get("YOUR_PORTFOLIO", ""),
            "linkedin":   raw.get("YOUR_LINKEDIN", ""),
            "phone":      raw.get("YOUR_PHONE", ""),
            "gmail":      raw.get("GMAIL_ADDRESS", ""),
        }
        fields = [
            ("Name",       info["name"]),
            ("Role",       info["role"]),
            ("Experience", info["experience"]),
            ("Skills",     info["skills"]),
            ("Portfolio",  info["portfolio"] or "(not set)"),
            ("LinkedIn",   info["linkedin"]  or "(not set)"),
            ("Phone",      info["phone"]),
            ("Gmail",      info["gmail"]),
        ]
        print("  ┌──────────────────────────────────────────────────┐")
        print("  │  Loaded from my_details.txt                      │")
        print("  ├──────────────────────────────────────────────────┤")
        for label, value in fields:
            truncated = value[:34] if len(value) > 34 else value
            print(f"  │  {label:<13} {truncated:<35}│")
        print("  └──────────────────────────────────────────────────┘")

        confirm = input("\n  Proceed with these details? (y/n): ").strip().lower()
        if confirm != "y":
            info = collect_manually()
    else:
        print(f"\n  ℹ️   No '{DETAILS_FILE}' found.")
        choice = input("  Enter manually (m) or create file first (f)? ").strip().lower()
        if choice == "f":
            create_details_file()
            sys.exit(0)
        else:
            info = collect_manually()

    # Secrets
    print("\n  ── CREDENTIALS ──────────────────────────────────────\n")
    raw_secrets = load_details_file(DETAILS_FILE) if os.path.exists(DETAILS_FILE) else {}

    saved_pw  = raw_secrets.get("GMAIL_APP_PASSWORD", "")
    saved_key = raw_secrets.get("GEMINI_API_KEY", "")

    if saved_pw:
        use = input("  ℹ️   Gmail App Password found in file. Use it? (y/n): ").strip().lower()
        info["password"] = saved_pw if use == "y" else ask("Gmail App Password", secret=True)
    else:
        print("  ℹ️   Get App Password: myaccount.google.com → Security → App Passwords\n")
        info["password"] = ask("Gmail App Password (16 chars)", secret=True)

    print()
    if saved_key:
        use = input("  ℹ️   Gemini API Key found in file. Use it? (y/n): ").strip().lower()
        info["api_key"] = saved_key if use == "y" else ask("Gemini API Key", secret=True)
    else:
        print("  ℹ️   Get free key: aistudio.google.com/apikey → Create key in new project\n")
        info["api_key"] = ask("Gemini API Key", secret=True)

    # Resume
    print("\n  ── RESUME ───────────────────────────────────────────\n")
    attach = input("  Attach your resume to every email? (y/n): ").strip().lower()
    if attach == "y":
        resume = ask("Resume filename (e.g. Resume_Rohit.pdf)", default="resume.pdf")
        if not os.path.exists(resume):
            print(f"  ⚠️   Warning: '{resume}' not found — make sure it's here before sending.")
        info["resume"] = resume
    else:
        info["resume"] = ""

    # Schedule time
    print("\n  ── SCHEDULE ─────────────────────────────────────────\n")
    info["send_time"]  = ask("Time to send emails tomorrow (24hr, e.g. 09:00)", default="09:00")
    info["excel_file"] = ask("Spreadsheet filename", default="hr_contacts.xlsx")
    print()

    return info


def collect_manually():
    print("\n  ── YOUR DETAILS ─────────────────────────────────────\n")
    return {
        "name":       ask("Your full name"),
        "role":       ask("Your job role"),
        "experience": ask("Years of experience"),
        "skills":     ask("Your top skills (comma-separated)"),
        "portfolio":  ask("Portfolio URL (Enter to skip)", default=""),
        "linkedin":   ask("LinkedIn URL (Enter to skip)", default=""),
        "phone":      ask("Your phone number"),
        "gmail":      ask("Your Gmail address"),
    }


def create_details_file():
    content = """\
# my_details.txt — Fill this once, reuse every time
YOUR_NAME        = 
YOUR_ROLE        = 
YOUR_EXPERIENCE  = 
YOUR_SKILLS      = 
YOUR_PORTFOLIO   = 
YOUR_LINKEDIN    = 
YOUR_PHONE       = 
GMAIL_ADDRESS      = 
GMAIL_APP_PASSWORD = 
GEMINI_API_KEY     = 
"""
    with open(DETAILS_FILE, "w") as f:
        f.write(content)
    print(f"\n  ✅  Created '{DETAILS_FILE}' — fill it in and run again.\n")


# ══════════════════════════════════════════════
#  STEP 2 — GEMINI MODEL DETECTION
# ══════════════════════════════════════════════

MODELS_TO_TRY = ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-1.5-flash"]

def get_working_model(client):
    print("🔍  Detecting available Gemini model...")
    for m in MODELS_TO_TRY:
        try:
            client.models.generate_content(model=m, contents="Say OK")
            print(f"    ✅  Using: {m}\n")
            return m
        except Exception:
            print(f"    ⚠️   {m} unavailable, trying next...")
    return None


# ══════════════════════════════════════════════
#  STEP 3 — EMAIL GENERATION
# ══════════════════════════════════════════════

def generate_email(client, model_name, info, hr_name, company, job_role, requirements):
    resume_note = "Note: A resume is attached to this email." if info["resume"] else ""
    prompt = f"""You are a professional job seeker writing a cold email to an HR manager.
Write a concise, professional, personalised cold email applying for a job.

Details:
- HR Name: {hr_name}
- Company: {company}
- Job Role: {job_role}
- Job Requirements: {requirements}

Applicant Info:
- Name: {info['name']}
- Experience: {info['experience']}
- Key Skills: {info['skills']}
- Portfolio: {info['portfolio'] if info['portfolio'] else 'N/A'}
- LinkedIn: {info['linkedin'] if info['linkedin'] else 'N/A'}
- Phone: {info['phone']}
{resume_note}

Instructions:
- Address the HR by first name only
- Mention the specific job role and company
- Highlight 2-3 skills matching the job requirements
- Keep under 200 words — short, confident, direct
- If resume is attached, mention it naturally
- End with a clear call to action
- Do NOT use "I hope this email finds you well"
- Do NOT include a subject line — only the body
- Sign off with full name and contact details

Return ONLY the email body, nothing else."""

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = client.models.generate_content(model=model_name, contents=prompt)
            return response.text.strip()
        except Exception as e:
            err = str(e)
            is_server_err = any(x in err for x in ["503", "UNAVAILABLE", "502", "overloaded"])
            if is_server_err and attempt < MAX_RETRIES:
                print(f"\n      ⏳  Gemini busy (attempt {attempt}/{MAX_RETRIES}) — retrying in {RETRY_WAIT}s...", end=" ", flush=True)
                time.sleep(RETRY_WAIT)
            else:
                raise


# ══════════════════════════════════════════════
#  STEP 4 — WORD DOC PREVIEW
# ══════════════════════════════════════════════

def save_preview_doc(emails_data, info):
    doc = Document()
    for section in doc.sections:
        section.top_margin = section.bottom_margin = Inches(1)
        section.left_margin = section.right_margin = Inches(1)

    title = doc.add_heading("MailBlitz — Email Preview", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = meta.add_run(
        f"Sender: {info['name']}  |  Generated: {datetime.now().strftime('%d %b %Y, %I:%M %p')}"
        f"  |  Total: {len(emails_data)} emails  |  Scheduled: {info['send_time']}"
        + (f"  |  Resume: {info['resume']}" if info["resume"] else "")
    )
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x70, 0x70, 0x70)
    doc.add_paragraph()

    for i, entry in enumerate(emails_data, 1):
        h = doc.add_heading(f"Email {i} — {entry['hr_name']} at {entry['company']}", level=2)
        h.runs[0].font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

        table = doc.add_table(rows=4, cols=2)
        table.style = "Table Grid"
        for r_idx, (lbl, val) in enumerate([
            ("To",       f"{entry['hr_name']} <{entry['hr_email']}>"),
            ("Company",  entry["company"]),
            ("Job Role", entry["job_role"]),
            ("Subject",  entry["subject"]),
        ]):
            row = table.rows[r_idx]
            lr = row.cells[0].paragraphs[0].add_run(lbl)
            lr.bold = True; lr.font.size = Pt(10)
            vr = row.cells[1].paragraphs[0].add_run(val)
            vr.font.size = Pt(10)

        if info["resume"]:
            doc.add_paragraph()
            p = doc.add_paragraph()
            r = p.add_run(f"📎  Resume attached: {info['resume']}")
            r.font.size = Pt(9)
            r.font.color.rgb = RGBColor(0x22, 0x8B, 0x22)

        doc.add_paragraph()
        bl = doc.add_paragraph()
        blr = bl.add_run("EMAIL BODY:")
        blr.bold = True; blr.font.size = Pt(9)
        blr.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
        bp = doc.add_paragraph(entry["body"])
        bp.runs[0].font.size = Pt(11)
        sep = doc.add_paragraph("─" * 72)
        sep.runs[0].font.color.rgb = RGBColor(0xCC, 0xCC, 0xCC)
        sep.runs[0].font.size = Pt(8)

    filename = f"email_preview_{datetime.now().strftime('%Y%m%d_%H%M')}.docx"
    doc.save(filename)
    return filename


# ══════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════

def main():
    info = collect_info()

    # Load spreadsheet
    print(f"📂  Loading '{info['excel_file']}'...")
    try:
        df = pd.read_excel(info["excel_file"])
    except FileNotFoundError:
        print(f"\n❌  '{info['excel_file']}' not found.")
        sys.exit(1)

    df.columns = df.columns.str.strip().str.lower().str.replace(" ", "_")
    for col in ["company_name", "hr_name", "hr_email", "job_role", "requirements"]:
        if col not in df.columns:
            print(f"\n❌  Missing column '{col}'. Found: {list(df.columns)}")
            sys.exit(1)
    print(f"    ✅  {len(df)} entries found.\n")

    # Connect Gemini
    client = genai.Client(api_key=info["api_key"])
    model_name = get_working_model(client)
    if not model_name:
        print("❌  No Gemini model available. Recreate your key at aistudio.google.com/apikey")
        sys.exit(1)

    # Generate
    print("═"*58)
    print(f"  ✍️   GENERATING {len(df)} PERSONALISED EMAILS")
    print("═"*58 + "\n")

    emails_data = []
    for idx, row in df.iterrows():
        hr_name      = str(row["hr_name"]).strip()
        company      = str(row["company_name"]).strip()
        hr_email     = str(row["hr_email"]).strip()
        job_role     = str(row["job_role"]).strip()
        requirements = str(row["requirements"]).strip()

        if not hr_email or hr_email.lower() == "nan":
            print(f"  ⚠️   Skipping {hr_name} — no email.")
            continue

        print(f"  📝  [{idx+1}/{len(df)}] {hr_name} at {company}...", end=" ", flush=True)
        try:
            body    = generate_email(client, model_name, info, hr_name, company, job_role, requirements)
            subject = f"Application for {job_role} – {info['name']}"
            emails_data.append({
                "hr_name":  hr_name, "hr_email": hr_email,
                "company":  company, "job_role": job_role,
                "subject":  subject, "body":     body,
            })
            print("✅")
            time.sleep(2)
        except Exception as e:
            err = str(e)
            if "503" in err or "UNAVAILABLE" in err:
                print(f"❌  Gemini still unavailable after {MAX_RETRIES} retries. Skipping.")
            else:
                print(f"❌  {err[:120]}")

    if not emails_data:
        print("\n❌  No emails generated. If seeing 503 errors, wait a few minutes and retry.")
        sys.exit(1)

    # Save Word preview
    print(f"\n📄  Saving preview Word document...")
    doc_file = save_preview_doc(emails_data, info)
    print(f"    ✅  Saved: {doc_file}")
    print(f"\n    👉  Open '{doc_file}' to review all emails, then come back here.\n")

    # Approval
    print("═"*58)
    print("  REVIEW & APPROVE")
    print("═"*58)
    print(f"\n  {len(emails_data)} emails ready")
    print(f"  Scheduled time : {info['send_time']}")
    print(f"  From           : {info['gmail']}")
    if info["resume"]:
        print(f"  Resume         : {info['resume']}")
    print()

    approval = input("  Type 'y' to approve and save for scheduled sending, or 'n' to cancel: ").strip().lower()
    if approval != "y":
        print("\n  ❌  Cancelled.")
        sys.exit(0)

    # Save to JSON for sender script
    payload = {
        "gmail":     info["gmail"],
        "password":  info["password"],
        "resume":    info["resume"],
        "send_time": info["send_time"],
        "emails":    emails_data,
    }
    with open(SCHEDULED_FILE, "w") as f:
        json.dump(payload, f, indent=2)

    print(f"\n  ✅  Saved {len(emails_data)} emails to '{SCHEDULED_FILE}'.")
    print(f"\n  ──────────────────────────────────────────────────────")
    print(f"  NEXT STEP — Schedule the sender:")
    print(f"  ──────────────────────────────────────────────────────")
    print(f"\n  Windows Task Scheduler:")
    print(f"    Program : python")
    print(f"    Argument: \"{os.path.abspath('send_emails.py')}\"")
    print(f"    Time    : {info['send_time']} daily")
    print(f"\n  Mac/Linux (crontab -e):")
    h, m = info['send_time'].split(":")
    print(f"    {m} {h} * * * python3 \"{os.path.abspath('send_emails.py')}\"")
    print(f"\n  OR — just run it manually when ready:")
    print(f"    python send_emails.py")
    print(f"\n  You can now close this terminal. ✅\n")

if __name__ == "__main__":
    main()
