# MailBlitz

AI-powered cold email automation for job seekers. Reads your HR contacts from Excel, writes a unique personalised email for each one using Google Gemini AI, lets you review everything in a Word document, attaches your resume, and sends all emails via Gmail — in one command.

---

## What it does

- Reads 50–60 HR contacts from your Excel spreadsheet
- Generates a unique personalised cold email per HR using Google Gemini AI (free)
- Saves all emails to a Word document so you can review before sending
- Attaches your resume (PDF) to every email
- Sends everything via your Gmail account
- Saves a send log after each campaign

---

## Project structure

```
MailBlitz/
│
├── generate_emails.py       <- Run this first. Generates emails, saves Word preview, asks approval.
├── send_emails.py           <- Run this second. Sends all emails via Gmail.
├── create_sample_sheet.py   <- Run once to create a sample Excel template.
│
├── my_details.txt           <- Your personal details. Fill this once.
├── hr_contacts.xlsx         <- Your HR spreadsheet. You create this.
├── resume.pdf               <- Your resume. Place it in this folder.
│
├── requirements.txt         <- Python packages.
├── .gitignore               <- Keeps your personal data off GitHub.
└── README.md
```

Files that are gitignored and will never be uploaded to GitHub:
- `my_details.txt`
- `hr_contacts.xlsx`
- `scheduled_emails.json`
- `email_preview_*.docx`
- `send_log_*.txt`
- Your resume PDF

---

## Setup — do this once

### 1. Install Python

Go to https://www.python.org/downloads and download Python 3.x.

When the installer opens, **check the box that says "Add Python to PATH"** before clicking Install Now. This is the most important step — without it nothing will work.

After installing, open PowerShell and verify:

```
python --version
pip --version
```

Both should print a version number.

### 2. Install required packages

Open PowerShell in your MailBlitz folder and run:

```
pip install pandas openpyxl google-genai python-docx
```

If pip is not found, try:

```
python -m pip install pandas openpyxl google-genai python-docx
```

### 3. Get a free Gemini API key

Google Gemini is completely free — no credit card needed.

1. Go to https://aistudio.google.com/apikey
2. Sign in with your Google account
3. Click "Create API key"
4. In the popup, select "Create API key in new project"
   - Always choose new project — existing projects may have quota issues
5. Copy the key. It starts with AIzaSy...

Free tier limit: 1500 requests per day. More than enough for 60 emails.

If you get a 503 error (Gemini overloaded), the script automatically retries up to 5 times with a 30 second wait between each attempt.

If you get a "limit: 0" error, delete your API key and create a new one with the "new project" option.

### 4. Get a Gmail App Password

Your normal Gmail password will not work. You need an App Password.

1. Go to https://myaccount.google.com/security
2. Make sure 2-Step Verification is ON (required)
3. Go to https://myaccount.google.com/apppasswords
4. Under App name, type "MailBlitz" and click Create
5. Google shows a 16-character password like: abcd efgh ijkl mnop
6. Copy it. Spaces are fine, Gmail ignores them.

### 5. Fill in my_details.txt

Open `my_details.txt` and fill in all your details:

```
YOUR_NAME        = Rohit Raj Singh
YOUR_ROLE        = Software Engineer
YOUR_EXPERIENCE  = 3 years
YOUR_SKILLS      = Python, React, Node.js
YOUR_PORTFOLIO   = https://yourportfolio.com
YOUR_LINKEDIN    = https://linkedin.com/in/yourprofile
YOUR_PHONE       = +91-9876543210

GMAIL_ADDRESS      = yourname@gmail.com
GMAIL_APP_PASSWORD = abcd efgh ijkl mnop
GEMINI_API_KEY     = AIzaSy...
```

You can leave GMAIL_APP_PASSWORD and GEMINI_API_KEY blank here if you prefer to type them in the terminal each time for extra security.

### 6. Prepare your HR spreadsheet

Run this once to generate a ready-made Excel template:

```
python create_sample_sheet.py
```

Open `hr_contacts.xlsx` and fill in your real HR data. Required column names (exact spelling):

| Column | Example |
|--------|---------|
| Company Name | Google India |
| HR Name | Priya Sharma |
| HR Email | priya.sharma@google.com |
| Job Role | Software Engineer II |
| Requirements | Python, REST APIs, 2+ years experience, GCP preferred |

### 7. Place your resume in the folder

Copy your resume PDF into the MailBlitz folder:

```
MailBlitz/
├── Resume_YourName.pdf    <- place it here
```

---

## How to use it

### Step 1 — Generate emails

```
python generate_emails.py
```

The script will:
- Load your details from `my_details.txt` and show them for confirmation
- Ask for your Gmail App Password and Gemini API key (if not saved in file)
- Ask whether to attach your resume and what filename
- Ask what time you want to send (e.g. 09:00)
- Auto-detect the best available Gemini model
- Generate a personalised email for every HR in your spreadsheet
- Save a Word document preview (email_preview_YYYYMMDD_HHMM.docx)
- Ask for your approval before proceeding
- Save everything to `scheduled_emails.json`

### Step 2 — Review the Word document

Open the Word document that was saved. It shows every email with:
- HR name and email address
- Company and job role
- Subject line
- Full email body
- Resume attachment note

Only approve in the terminal once you are happy with all the emails.

### Step 3 — Send emails

```
python send_emails.py
```

This reads `scheduled_emails.json` and sends all emails immediately. It saves a `send_log_*.txt` file with the results.

That's it. You can run both scripts back to back:

```
python generate_emails.py
python send_emails.py
```

---

## Do you need to keep your laptop on?

Yes — your laptop must be on for the emails to send. If you want to send at a specific time:

**Option A (simplest):** Run `python send_emails.py` manually whenever you want to send.

**Option B (automatic):** Use Windows Task Scheduler to run `send_emails.py` at a set time. Your laptop must be on at that time.

### Setting up Windows Task Scheduler (optional)

1. Press Windows + S, search "Task Scheduler", open it
2. Click "Task Scheduler Library" in the left panel
3. Click "Create Basic Task" in the right panel
4. Name: MailBlitz Send → click Next
5. Trigger: Daily → click Next → set your time → click Next
6. Action: Start a program → click Next
7. Fill in these three boxes:

```
Program/script:   C:\Users\YourName\AppData\Local\Python\pythoncore-3.14-64\python.exe
Add arguments:    send_emails.py
Start in:         C:\Users\YourName\Downloads\MailBlitz
```

Replace YourName with your actual Windows username. The "Start in" box must not be left blank.

8. Click Next → Finish
9. Right-click the task → Run to test it immediately

---

## Troubleshooting

**pip is not recognized**
Python was installed without adding to PATH. Either reinstall Python and check the "Add Python to PATH" box, or run `python -m pip install ...` instead.

**SMTPAuthenticationError**
You used your normal Gmail password instead of an App Password. Follow Step 4 in the setup guide above.

**Gemini quota error with limit: 0**
Your API key is linked to a project that has not enabled the Gemini API. Delete the key and create a new one by choosing "Create API key in new project" at aistudio.google.com/apikey.

**503 UNAVAILABLE from Gemini**
Gemini servers are temporarily overloaded. The script retries automatically 5 times. If it still fails, wait a few minutes and run again.

**Missing column error**
Your Excel column names do not match what the script expects. Check that your headers are exactly: Company Name, HR Name, HR Email, Job Role, Requirements.

**scheduled_emails.json not found**
You need to run `python generate_emails.py` first and approve the emails before running `send_emails.py`.

**UnicodeEncodeError on Windows**
This was a known issue with emoji characters in log files on Windows. It is fixed in the current version.

**Emails not sending via Task Scheduler**
Make sure the "Start in" field is filled in with your MailBlitz folder path. Without it, the script cannot find `scheduled_emails.json`.

---

## Uploading to GitHub

```
git init
git add .
git commit -m "Initial commit"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/MailBlitz.git
git push -u origin main
```

Your personal data is protected by `.gitignore` and will not be uploaded.

---

## Tech stack

| Tool | Purpose |
|------|---------|
| Python | Core scripting |
| Google Gemini API | AI email generation (free) |
| Gmail SMTP | Email sending |
| pandas + openpyxl | Excel reading |
| python-docx | Word document preview |
| Windows Task Scheduler | Optional scheduled sending |

---

## License

MIT — free to use, modify, and share.
