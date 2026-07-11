import smtplib
import pandas as pd
import time
import uuid
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime, timedelta
import os
import sys

from config import (
    SENDER_EMAIL, SENDER_PASSWORD, SMTP_SERVER, SMTP_PORT,
    CONTACTS_FILE, TRACKING_FILE, RESUME_FILE,
    EMAIL_DELAY_REAL, EMAIL_DELAY_TEST, TEST_MODE,
    FOLLOW_UP_DAYS, FOLLOW_UP_DAYS_TEST, MAX_FOLLOW_UPS,
    YOUR_NAME, YOUR_PHONE, YOUR_LINKEDIN, YOUR_GITHUB,
    PUBLIC_URL
)

# Set values based on mode
EMAIL_DELAY = EMAIL_DELAY_TEST if TEST_MODE else EMAIL_DELAY_REAL
DAYS_THRESHOLD = FOLLOW_UP_DAYS_TEST if TEST_MODE else FOLLOW_UP_DAYS


# =================== TRACKING PIXEL HELPER ====================

def generate_tracking_id():
    """Generate a unique tracking ID for each email"""
    return str(uuid.uuid4())


def get_tracking_pixel_html(tracking_id):
    """Generate the invisible tracking pixel HTML to embed in email"""
    pixel_url = f"{PUBLIC_URL}/track/{tracking_id}"
    return f'<img src="{pixel_url}" width="1" height="1" style="display:none;width:1px!important;height:1px!important;" alt="" />'


def get_email_body_with_pixel(body, tracking_id=None):
    """Append tracking pixel to email body"""
    if tracking_id:
        pixel = get_tracking_pixel_html(tracking_id)
        return body + f"\n\n{pixel}"
    return body


# =================== TRACKING COLUMNS ====================
TRACKING_COLUMNS = [
    "Company", "Email", "LinkedIn", "Name",
    "Date_Sent", "Status", "Follow_Up_Count", "Last_Follow_Up_Date",
    "Tracking_ID", "Opened", "First_Opened_Date", "Open_Count"
]


# =================== DATA LOADING FUNCTIONS ====================

def expand_multiple_emails(df):
    """Split rows that have multiple emails in one cell"""
    if 'Mailid' not in df.columns:
        return df

    expanded_rows = []
    split_count = 0

    for _, row in df.iterrows():
        email_cell = str(row.get('Mailid', ''))

        if not email_cell or email_cell.lower() == 'nan':
            continue

        email_cell = email_cell.replace('\n', ' ').replace('\r', ' ').replace(';', ',')

        emails = []

        if ',' in email_cell:
            parts = email_cell.split(',')
            for part in parts:
                part = part.strip()
                if '@' in part:
                    emails.append(part)
        elif ' ' in email_cell:
            parts = email_cell.split()
            for part in parts:
                part = part.strip()
                if '@' in part:
                    emails.append(part)
        else:
            if '@' in email_cell:
                emails.append(email_cell.strip())

        if len(emails) > 1:
            split_count += 1
            for email in emails:
                new_row = row.copy()
                new_row['Mailid'] = email.strip()
                expanded_rows.append(new_row)
        elif len(emails) == 1:
            row_copy = row.copy()
            row_copy['Mailid'] = emails[0].strip()
            expanded_rows.append(row_copy)

    if split_count > 0:
        print(f"   Split {split_count} rows with multiple emails")

    new_df = pd.DataFrame(expanded_rows)
    print(f"   Total contacts after expansion: {len(new_df)}")
    return new_df


def load_contacts_from_excel():
    """Load contacts from local Excel file"""
    try:
        if not os.path.exists(CONTACTS_FILE):
            print(f"Contacts file not found: {CONTACTS_FILE}")
            return None

        if os.path.getsize(CONTACTS_FILE) == 0:
            print(f"Contacts file is empty: {CONTACTS_FILE}")
            return None

        df = pd.read_excel(CONTACTS_FILE, engine='openpyxl')
        print(f"Loaded {len(df)} contacts from {CONTACTS_FILE}")

        # Standardize column names
        column_mapping = {
            'mailid': 'Mailid', 'Mail Id': 'Mailid', 'mail id': 'Mailid',
            'Mail id': 'Mailid', 'Email': 'Mailid', 'email': 'Mailid', 'EMAIL': 'Mailid',
            'company': 'Company', 'COMPANY': 'Company',
            'name': 'Name', 'NAME': 'Name', 'Person Name': 'Name', 'person name': 'Name',
            'linkedin profile': 'Linkedin Profile', 'Linkedin Profile': 'Linkedin Profile',
            'LinkedIn Profile': 'Linkedin Profile', 'LinkedIn': 'Linkedin Profile',
            'linkedin': 'Linkedin Profile', 'LINKEDIN PROFILE': 'Linkedin Profile'
        }
        df = df.rename(columns=column_mapping)

        df = expand_multiple_emails(df)
        return df

    except Exception as e:
        print(f"Error loading Excel file: {e}")
        return None


def load_contacts():
    """Load contacts from Excel file"""
    return load_contacts_from_excel()


# =================== EMAIL CONTENT FUNCTIONS ====================

def get_email_subject(company):
    """Generate impressive subject line"""
    return f"Backend Developer | Full Stack Developer | Node.js & Python | Interested in SDE Role at {company}"


def get_email_body(company, name=None):
    """Generate email body with dynamic company name"""

    if name and str(name).lower() != "nan" and str(name).strip():
        first_name = str(name).split()[0]
        greeting = f"Hi {first_name},"
    else:
        greeting = "Hi Team,"

    body = f"""{greeting}

I came across {company} and was really impressed by the work you all are doing. I'm a backend engineer with around 1.5 years of industry experience (including internship) building fintech systems at MobiKwik and Stashfin — working on live transaction debugging, REST/gRPC APIs for compliance, and incident automation.

My go-to stack is Node.js, Python, PostgreSQL, MongoDB, Docker, and gRPC.

I'd love to be part of what you're building at {company}. If my experience sounds like a fit, I'm happy to hop on a call, take a test, or follow whatever process you have in place.

Resume attached for reference.

Looking forward to hearing from you!

Best Regards,
{YOUR_NAME}
Phone: {YOUR_PHONE}
LinkedIn: {YOUR_LINKEDIN}
"""
    return body


def get_follow_up_subject(company, attempt=1):
    """Generate follow-up subject line"""
    if attempt == 1:
        return f"Following Up — Backend Developer | Full Stack | {company}"
    elif attempt == 2:
        return f"Quick Check-In — SDE Role at {company}"
    else:
        return f"Still Interested — Backend Developer | {company}"


def get_follow_up_body(company, attempt=1, name=None):
    """Generate follow-up email body"""
    
    if name and str(name).lower() != "nan" and str(name).strip():
        first_name = str(name).split()[0]
        greeting = f"Hi {first_name},"
    else:
        greeting = "Hi Team,"

    if attempt == 1:
        body = f"""{greeting}

Just following up on my previous note — wanted to make sure it didn't get buried!

I'm a Software engineer (MobiKwik, Stashfin) who really enjoys building APIs, debugging production issues, and working with Node.js, Python, and databases.

If there's a potential fit at {company}, I'd love to explore — whether that's a quick chat, an assignment, or anything else that works for you.

Resume attached just in case.

Thanks for your time!

BBest Regards,
{YOUR_NAME}
Phone: {YOUR_PHONE}
LinkedIn: {YOUR_LINKEDIN}
"""
    elif attempt == 2:
        body = f"""{greeting}

Hope you're doing well! Just circling back once more — I'm still really interested in {company}.

Quick refresher: backend engineer with fintech experience, immediate joiner, comfortable with Node.js, Python, Docker, and more.

If you think I could be useful, I'd be happy to chat or take any test you have. Totally understand if not!

Resume attached.

Best Regards,
{YOUR_NAME}
Phone: {YOUR_PHONE}
LinkedIn: {YOUR_LINKEDIN}
"""
    else:
        body = f"""{greeting}

This will be my last follow-up — don't want to spam you!

Just wanted to say I'm still very interested in {company} in case something opens up. Backend engineer here with production fintech experience and immediate availability.

If nothing right now, I completely understand. Wishing you all the best!

Resume attached for reference.

Best Regards,
{YOUR_NAME}
Phone: {YOUR_PHONE}
LinkedIn: {YOUR_LINKEDIN}
"""
    return body


# =================== RESUME & EMAIL SENDING ====================

def check_resume_exists():
    """Check if resume file exists"""
    if os.path.exists(RESUME_FILE):
        print(f"Resume found: {RESUME_FILE}")
        return True
    else:
        print(f"Resume not found: {RESUME_FILE}")
        if TEST_MODE:
            print("   (Continuing in TEST_MODE without resume)")
            return True
        return False


def attach_resume(msg):
    """Attach resume to email"""
    try:
        with open(RESUME_FILE, "rb") as attachment:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(attachment.read())
        encoders.encode_base64(part)
        part.add_header(
            "Content-Disposition",
            f"attachment; filename={os.path.basename(RESUME_FILE)}",
        )
        msg.attach(part)
        return True
    except FileNotFoundError:
        print(f"Resume file not found: {RESUME_FILE}")
        return False


def preview_email(to_email, company, name, subject, body, email_type="Initial", tracking_id=None):
    """Print email preview in test mode"""
    print("\n" + "=" * 70)
    print(f"{email_type.upper()} EMAIL PREVIEW (TEST MODE)")
    print("=" * 70)
    print(f"To:      {to_email}")
    print(f"Name:    {name if name else 'N/A'}")
    print(f"Company: {company}")
    print(f"From:    {SENDER_EMAIL}")
    print(f"Subject: {subject}")
    if tracking_id:
        print(f"Tracking: {PUBLIC_URL}/track/{tracking_id}")
    print("-" * 70)
    print("Body:")
    print("-" * 70)
    print(body)
    print("-" * 70)
    print(f"Attachment: {RESUME_FILE}")
    print("=" * 70)


def send_email(to_email, company, linkedin="", name=None, email_type="initial", follow_up_attempt=0):
    """Send email — handles both initial and follow-up emails with tracking pixel"""

    raw_emails = [e.strip() for e in to_email.replace(';', ',').split(',') if '@' in e.strip()]

    if not raw_emails:
        print(f"No valid email addresses found in: {to_email}")
        return False, None

    if email_type == "initial":
        subject = get_email_subject(company)
        body = get_email_body(company, name)
        type_label = "Initial"
    else:
        subject = get_follow_up_subject(company, follow_up_attempt)
        body = get_follow_up_body(company, follow_up_attempt, name)
        type_label = f"Follow-Up ({follow_up_attempt})"

    # Generate tracking ID for this email
    tracking_id = generate_tracking_id()
    body_with_pixel = get_email_body_with_pixel(body, tracking_id)

    # TEST MODE
    if TEST_MODE:
        for addr in raw_emails:
            preview_email(addr, company, name, subject, body_with_pixel, type_label, tracking_id)
        print(f"[TEST MODE] {type_label} email simulated successfully!")
        return True, tracking_id

    # REAL MODE
    all_success = True
    server = None

    try:
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)

        for addr in raw_emails:
            try:
                msg = MIMEMultipart("alternative")
                msg["From"] = SENDER_EMAIL
                msg["To"] = addr
                msg["Subject"] = subject

                # Plain text version (without pixel)
                msg.attach(MIMEText(body, "plain"))
                # HTML version (with tracking pixel)
                html_body = body_with_pixel.replace('\n', '<br>\n')
                msg.attach(MIMEText(html_body, "html"))

                if not attach_resume(msg):
                    print(f"   Skipping {addr} - Resume attachment failed")
                    all_success = False
                    continue

                server.sendmail(SENDER_EMAIL, addr, msg.as_string())
                print(f"   {type_label} sent to: {addr} (Tracking: {tracking_id[:8]}...)")

            except Exception as e:
                print(f"   Failed to send to {addr}: {str(e)}")
                all_success = False

    except smtplib.SMTPAuthenticationError:
        print(f"SMTP Authentication failed! Check your email/password in config.py")
        print("   Make sure you're using an App Password, not your regular password")
        return False, None
    except Exception as e:
        print(f"SMTP error: {str(e)}")
        return False, None
    finally:
        if server:
            try:
                server.quit()
            except Exception:
                pass

    return all_success, tracking_id


# =================== TRACKING FUNCTIONS ====================

def load_or_create_tracking():
    """Load existing tracking file or create new one"""
    if os.path.exists(TRACKING_FILE):
        try:
            if os.path.getsize(TRACKING_FILE) > 0:
                df = pd.read_excel(TRACKING_FILE, engine='openpyxl')
                # Ensure all required columns exist
                for col in TRACKING_COLUMNS:
                    if col not in df.columns:
                        df[col] = ""
                return df
            else:
                print("Tracking file is empty. Creating new one...")
                return pd.DataFrame(columns=TRACKING_COLUMNS)
        except Exception as e:
            print(f"Error reading tracking file: {e}")
            return pd.DataFrame(columns=TRACKING_COLUMNS)
    else:
        return pd.DataFrame(columns=TRACKING_COLUMNS)


def save_tracking(df):
    """Save tracking dataframe to Excel"""
    df.to_excel(TRACKING_FILE, index=False, engine='openpyxl')


def is_already_sent(tracking_df, email):
    """Check if email was already sent to this address"""
    if len(tracking_df) == 0:
        return False
    if "Email" not in tracking_df.columns:
        return False
    return email.lower() in tracking_df["Email"].str.lower().values


# =================== MAIN AUTOMATION LOGIC ====================

def send_initial_emails(contacts_df, tracking_df):
    """Send initial emails to new contacts and update tracking"""
    sent_count = 0
    skipped_count = 0
    failed_count = 0

    # Validate required columns
    required_columns = ["Company", "Mailid"]
    missing_columns = [col for col in required_columns if col not in contacts_df.columns]

    if missing_columns:
        print(f"Missing required columns: {missing_columns}")
        print(f"   Found columns: {list(contacts_df.columns)}")
        return 0, 0, 0, tracking_df

    for index, row in contacts_df.iterrows():
        company = str(row["Company"]).strip()
        email = str(row["Mailid"]).strip()

        linkedin = ""
        if "Linkedin Profile" in contacts_df.columns and pd.notna(row.get("Linkedin Profile")):
            linkedin_val = row.get("Linkedin Profile")
            if linkedin_val and str(linkedin_val).lower() != "nan":
                linkedin = str(linkedin_val).strip()

        name = None
        if "Name" in contacts_df.columns and pd.notna(row.get("Name")):
            name_raw = str(row["Name"]).strip()
            if name_raw and name_raw.lower() != "nan":
                name = name_raw

        if not company or company.lower() == "nan":
            print(f"Missing company name — Skipping")
            failed_count += 1
            continue

        if not email or email.lower() == "nan" or "@" not in email:
            print(f"Invalid email '{email}' for {company} — Skipping")
            failed_count += 1
            continue

        if is_already_sent(tracking_df, email):
            print(f"{company} ({email}) — Already sent, skipping")
            skipped_count += 1
            continue

        print(f"\n[{sent_count + 1}] Sending initial email to: {company}")
        print(f"   Email: {email}")
        if name:
            print(f"   Name: {name}")
        print(f"   Time: {datetime.now().strftime('%H:%M:%S')}")

        success, tracking_id = send_email(email, company, linkedin, name, email_type="initial")
        if success:
            new_row = {
                "Company": company,
                "Email": email,
                "LinkedIn": linkedin,
                "Name": name if name else "",
                "Date_Sent": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "Status": "Sent",
                "Follow_Up_Count": 0,
                "Last_Follow_Up_Date": "",
                "Tracking_ID": tracking_id if tracking_id else "",
                "Opened": "",
                "First_Opened_Date": "",
                "Open_Count": ""
            }
            tracking_df = pd.concat([tracking_df, pd.DataFrame([new_row])], ignore_index=True)
            save_tracking(tracking_df)
            sent_count += 1

            remaining = None  # We don't know total new yet
            delay_msg = f"{EMAIL_DELAY} seconds" if EMAIL_DELAY < 60 else f"{EMAIL_DELAY // 60} minutes"
            print(f"Waiting {delay_msg}...")
            time.sleep(EMAIL_DELAY)
        else:
            print(f"Failed to send initial email to {company}")
            failed_count += 1

    return sent_count, skipped_count, failed_count, tracking_df


def send_follow_ups(tracking_df):
    """Check tracking and send follow-ups where needed"""
    follow_up_sent = 0
    follow_up_skipped = 0
    follow_up_failed = 0

    today = datetime.now()

    for index, row in tracking_df.iterrows():
        company = row["Company"]
        email = row["Email"]
        status = str(row.get("Status", ""))
        date_sent_str = row.get("Date_Sent", "")
        follow_up_count = int(row.get("Follow_Up_Count", 0))

        # Parse date
        try:
            date_sent = pd.to_datetime(date_sent_str)
        except Exception:
            print(f"Invalid date for {company} ({email}) — Skipping follow-up check")
            continue

        # Determine reference date based on follow-up count
        if follow_up_count == 0:
            # First follow-up: count from initial Date_Sent
            reference_date = date_sent
        else:
            # 2nd/3rd follow-up: count from Last_Follow_Up_Date
            try:
                last_fu_str = row.get("Last_Follow_Up_Date", "")
                if last_fu_str and str(last_fu_str).lower() != "nan" and str(last_fu_str).strip():
                    reference_date = pd.to_datetime(last_fu_str)
                else:
                    reference_date = date_sent  # fallback
            except Exception:
                reference_date = date_sent  # fallback

        days_passed = (today - reference_date).days

        # Determine if follow-up is needed
        needs_follow_up = (
            days_passed >= DAYS_THRESHOLD
            and follow_up_count < MAX_FOLLOW_UPS
            and status not in ["Replied", "Not Interested", "Invalid Email"]
        )

        if needs_follow_up:
            follow_up_attempt = follow_up_count + 1
            print(f"\n[{follow_up_attempt}/{MAX_FOLLOW_UPS}] Follow-up to: {company} ({email})")
            print(f"   Days since initial: {days_passed}")
            print(f"   Time: {datetime.now().strftime('%H:%M:%S')}")

            # Get name from tracking row
            follow_up_name = row.get("Name", "")
            if pd.isna(follow_up_name) or str(follow_up_name).lower() == "nan":
                follow_up_name = ""

            success, tracking_id = send_email(email, company, "", follow_up_name, email_type="follow_up", follow_up_attempt=follow_up_attempt)
            if success:
                tracking_df.at[index, "Status"] = "Follow-Up Sent"
                tracking_df.at[index, "Follow_Up_Count"] = follow_up_count + 1
                tracking_df.at[index, "Last_Follow_Up_Date"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                # CRITICAL: Save the new tracking ID so follow-up opens can be tracked
                if tracking_id:
                    tracking_df.at[index, "Tracking_ID"] = tracking_id
                save_tracking(tracking_df)
                follow_up_sent += 1

                delay_msg = f"{EMAIL_DELAY} seconds" if EMAIL_DELAY < 60 else f"{EMAIL_DELAY // 60} minutes"
                print(f"Waiting {delay_msg}...")
                time.sleep(EMAIL_DELAY)
            else:
                print(f"Failed to send follow-up to {company}")
                follow_up_failed += 1
        else:
            if status not in ["Replied", "Not Interested", "Invalid Email"]:
                if follow_up_count >= MAX_FOLLOW_UPS:
                    print(f"{company} — Max follow-ups ({MAX_FOLLOW_UPS}) reached, skipping")

    return follow_up_sent, follow_up_skipped, follow_up_failed


def run_automation():
    """Main automation: send initial emails + follow-ups"""
    print("\n" + "=" * 70)
    print("EMAIL AUTOMATION SCRIPT")
    print("=" * 70)

    if TEST_MODE:
        print("MODE: TEST (No emails will be sent)")
    else:
        print("MODE: REAL (Emails will be sent!)")

    print(f"DATA SOURCE: Local Excel File ({CONTACTS_FILE})")
    print(f"TRACKING PIXEL: {PUBLIC_URL}/track/<id>")
    print("=" * 70)

    # Check resume
    if not check_resume_exists():
        return {
            "initial_sent": 0,
            "follow_up_sent": 0,
            "error": "Resume file not found"
        }

    # Load contacts
    contacts_df = load_contacts()
    if contacts_df is None or len(contacts_df) == 0:
        print("No contacts loaded. Exiting.")
        return {
            "initial_sent": 0,
            "follow_up_sent": 0,
            "error": "No contacts loaded"
        }

    # Load tracking
    tracking_df = load_or_create_tracking()
    print(f"Tracking records: {len(tracking_df)}")

    # --- STEP 1: Send Initial Emails ---
    print("\n" + "=" * 70)
    print("STEP 1: SENDING INITIAL EMAILS")
    print("=" * 70)

    initial_sent, initial_skipped, initial_failed, tracking_df = send_initial_emails(contacts_df, tracking_df)

    # --- STEP 2: Send Follow-Ups ---
    print("\n" + "=" * 70)
    print("STEP 2: SENDING FOLLOW-UP EMAILS")
    print("=" * 70)

    follow_up_sent, follow_up_skipped, follow_up_failed = send_follow_ups(tracking_df)

    # --- SUMMARY ---
    print("\n" + "=" * 70)
    print("FINAL SUMMARY")
    print("=" * 70)
    print(f"Initial emails {'simulated' if TEST_MODE else 'sent'}: {initial_sent}")
    print(f"Skipped (already sent): {initial_skipped}")
    print(f"Failed/Invalid: {initial_failed}")
    print(f"Follow-ups {'simulated' if TEST_MODE else 'sent'}: {follow_up_sent}")
    print(f"Tracking saved to: {TRACKING_FILE}")

    if TEST_MODE:
        print("\n" + "-" * 70)
        print("TO SEND REAL EMAILS:")
        print("   1. Generate Gmail App Password")
        print("   2. Update SENDER_PASSWORD in config.py")
        print("   3. Set TEST_MODE = False in config.py")
        print("   4. Delete tracking.xlsx (if you want to resend)")
        print("   5. Run: python email_automation.py")

    print("=" * 70)

    return {
        "initial_sent": initial_sent,
        "initial_skipped": initial_skipped,
        "initial_failed": initial_failed,
        "follow_up_sent": follow_up_sent,
        "follow_up_failed": follow_up_failed,
        "test_mode": TEST_MODE
    }


if __name__ == "__main__":
    run_automation()