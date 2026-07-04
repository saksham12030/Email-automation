# 📧 Email Automation Dashboard

A complete email automation system for sending job application emails and follow-ups to recruiters/HR contacts. Includes a web dashboard for managing contacts, tracking status, and running the automation.

---

## ✨ Features

### 🖥️ Web Dashboard (Flask)
- **Add Contacts** — Bulk add contacts (Company, Email, Name, LinkedIn) via an interactive form. Saves to `contacts.xlsx`.
- **Tracking Dashboard** — Search by company name, person name, or email. View all sent emails with status. Update status inline via dropdown (Sent, No Response, Replied, Follow-Up Sent, Not Interested, Invalid Email).
- **Run Automation** — One-click execution of the full email automation pipeline with live output logs.

### 📧 Email Automation
- **Initial Emails** — Sends your resume + personalized email to new contacts from `contacts.xlsx`
- **Smart Follow-ups** — Automatically checks tracking data. Sends follow-up emails to contacts where:
  - It's been **3+ days** since the last email
  - Follow-up count is **less than 3**
  - Status is **not** Replied / Not Interested / Invalid Email
- **3 Unique Follow-up Templates** — Each follow-up has a different subject line and body to avoid looking spammy
- **Duplicate Prevention** — Never sends duplicate emails to the same address

### 📊 Data Management
- `contacts.xlsx` — Master list of contacts to email
- `tracking.xlsx` — Auto-generated tracking with columns: Company, Email, LinkedIn, Name, Date_Sent, Status, Follow_Up_Count, Last_Follow_Up_Date
- **Test Mode** — Simulate emails without actually sending (set `TEST_MODE = True` in `config.py`)

---

## 🚀 Quick Start

### 1. Install Dependencies
```bash
pip install -r requirements.txt
```

### 2. Configure Settings
Edit `config.py`:
```python
TEST_MODE = True  # Set to False to send real emails
SENDER_EMAIL = "your.email@gmail.com"
SENDER_PASSWORD = "your-gmail-app-password"  # Use App Password, not regular password
```

### 3. Add Contacts
Add contacts to `contacts.xlsx` with columns: `Company`, `Mailid`, `Name`, `Linkedin Profile` (optional)

### 4. Run the Web Dashboard
```bash
python app.py
```
Open your browser to: **http://127.0.0.1:5000**

### 5. Or Run Directly (CLI)
```bash
python email_automation.py
```

---

## 📁 File Structure

```
email_automation/
├── app.py                    # Flask web server (dashboard)
├── email_automation.py       # Unified email automation script
├── config.py                 # Configuration settings
├── contacts.xlsx             # Input contacts database
├── tracking.xlsx             # Auto-generated tracking log
├── requirements.txt          # Python dependencies
├── templates/
│   └── index.html            # Web UI template
├── static/
│   └── style.css             # Dashboard styling
├── follow_up.py              # (Legacy - use email_automation.py instead)
├── send_emails.py            # (Legacy - use email_automation.py instead)
└── README.md                 # This file
```

---

## ⚙️ Configuration (config.py)

| Setting | Description | Default |
|---------|-------------|---------|
| `TEST_MODE` | Test mode (no emails sent) | `True` |
| `SENDER_EMAIL` | Your Gmail address | — |
| `SENDER_PASSWORD` | Gmail App Password | — |
| `EMAIL_DELAY_REAL` | Delay between real emails (sec) | `10` |
| `EMAIL_DELAY_TEST` | Delay in test mode (sec) | `5` |
| `FOLLOW_UP_DAYS` | Days before follow-up | `3` |
| `MAX_FOLLOW_UPS` | Max follow-up attempts | `3` |

> 💡 **Gmail App Password**: Go to Google Account → Security → 2-Step Verification → App Passwords. Generate one for "Mail".

---

## 🔄 Workflow

1. **Add Contacts** via web form or edit `contacts.xlsx` directly
2. **Run Automation** from the dashboard (or run `python email_automation.py`)
3. **Check Status** in the Tracking dashboard
4. **Update Status** — Mark as "Replied" when you get a response, "Not Interested" if rejected, etc.
5. **Repeat** — Next run will skip Replied/Not Interested contacts and send follow-ups to pending ones

---

## 📝 Changelog

### v2.0.0 (Current)
- ✅ **Unified automation script** — Single `email_automation.py` handles both initial emails and follow-ups
- ✅ **Flask web dashboard** — Add contacts, search tracking, update status, run automation from browser
- ✅ **Refactored email bodies** — More conversational, impact-driven, with clear CTAs
- ✅ **3 unique follow-up templates** — Different subject lines and bodies for each follow-up attempt
- ✅ **Max follow-up limit** = 3 (configurable via `MAX_FOLLOW_UPS` in config.py)
- ✅ **New tracking column**: `Last_Follow_Up_Date`
- ✅ **Inline status editing** in tracking dashboard
- ✅ **Dashboard stats** — Total contacts, sent, replied, follow-ups, pending
- ✅ **Dark mode UI** — Modern dark theme with responsive design
- ✅ **README.md with changelog** — Track all changes going forward

### v1.0.0 (Legacy)
- Basic email sending (`send_emails.py`)
- Basic follow-up script (`follow_up.py`)
- Google Sheet integration
- Tracking via Excel

---

## 🤝 Contributing

To update this project, edit the relevant files and update the Changelog section above with your changes.