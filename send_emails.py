import smtplib
import pandas as pd
import time
import uuid
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime
import os
import requests
from io import StringIO

from config import (
    SENDER_EMAIL, SENDER_PASSWORD, SMTP_SERVER, SMTP_PORT,
    CONTACTS_FILE, TRACKING_FILE, RESUME_FILE,
    EMAIL_DELAY_REAL, EMAIL_DELAY_TEST, TEST_MODE,
    YOUR_NAME, YOUR_PHONE, YOUR_LINKEDIN, YOUR_GITHUB,
    USE_GOOGLE_SHEET, GOOGLE_SHEET_ID, SHEET_NAME,
    PUBLIC_URL
)

# Set delay based on mode
EMAIL_DELAY = EMAIL_DELAY_TEST if TEST_MODE else EMAIL_DELAY_REAL

# Tracking columns
TRACKING_COLUMNS = [
    "Company", "Email", "LinkedIn", "Name",
    "Date_Sent", "Status", "Follow_Up_Count", "Last_Follow_Up_Date",
    "Tracking_ID", "Opened", "First_Opened_Date", "Open_Count"
]


# =================== TRACKING PIXEL HELPER ====================

def generate_tracking_id():
    """Generate a unique tracking ID for each email"""
    return str(uuid.uuid4())


def get_tracking_pixel_html(tracking_id):
    """Generate the invisible tracking pixel HTML to embed in email"""
    pixel_url = f"{PUBLIC_URL}/track/{tracking_id}"
    return f'<img src="{pixel_url}" width="1" height="1" style="display:none;width:1px!important;height:1px!important;" alt="" />'


def get_email_body_with_pixel(company, name=None, tracking_id=None):
    """Generate email body with embedded tracking pixel"""
    body = get_email_body(company, name)
    if tracking_id:
        pixel = get_tracking_pixel_html(tracking_id)
        body = body + f"\n\n{pixel}"
    return body


# =================== DATA LOADING FUNCTIONS ====================

def expand_multiple_emails(df):
    """Split rows that have multiple emails in one cell"""
    
    if 'Mailid' not in df.columns:
        return df
    
    expanded_rows = []
    split_count = 0
    
    for _, row in df.iterrows():
        email_cell = str(row.get('Mailid', ''))
        
        # Skip empty cells
        if not email_cell or email_cell.lower() == 'nan':
            continue
        
        # Split by common separators: comma, semicolon, space, newline
        email_cell = email_cell.replace('\n', ' ').replace('\r', ' ').replace(';', ',')
        
        emails = []
        
        # Try splitting by comma first
        if ',' in email_cell:
            parts = email_cell.split(',')
            for part in parts:
                part = part.strip()
                if '@' in part:
                    emails.append(part)
        # Then try splitting by space
        elif ' ' in email_cell:
            parts = email_cell.split()
            for part in parts:
                part = part.strip()
                if '@' in part:
                    emails.append(part)
        else:
            if '@' in email_cell:
                emails.append(email_cell.strip())
        
        # Create a row for each email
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
        print(f"   ℹ️  Split {split_count} rows with multiple emails")
    
    new_df = pd.DataFrame(expanded_rows)
    print(f"   📊 Total contacts after expansion: {len(new_df)}")
    
    return new_df


def load_contacts_from_google_sheet():
    """Load contacts from public Google Sheet (CSV export)"""
    try:
        # Construct CSV export URL
        csv_url = f"https://docs.google.com/spreadsheets/d/{GOOGLE_SHEET_ID}/gviz/tq?tqx=out:csv&sheet={SHEET_NAME}"
        
        print(f"📊 Fetching data from Google Sheet...")
        print(f"   Sheet ID: {GOOGLE_SHEET_ID}")
        print(f"   Sheet Name: {SHEET_NAME}")
        
        # Fetch CSV data
        response = requests.get(csv_url, timeout=30)
        
        if response.status_code != 200:
            print(f"❌ Failed to fetch Google Sheet. Status code: {response.status_code}")
            print("\n💡 Troubleshooting:")
            print("   1. Make sure the sheet is shared as 'Anyone with the link can view'")
            print("   2. Check if GOOGLE_SHEET_ID is correct")
            print("   3. Check if SHEET_NAME matches the tab name (e.g., 'Sheet1')")
            return None
        
        # Check if response has data
        if not response.text or len(response.text) < 10:
            print(f"❌ Google Sheet appears to be empty")
            return None
        
        # Parse CSV data
        csv_data = StringIO(response.text)
        df = pd.read_csv(csv_data)
        
        # Remove completely empty rows
        df = df.dropna(how='all')
        
        print(f"✅ Loaded {len(df)} rows from Google Sheet")
        print(f"   Columns found: {list(df.columns)}")
        
        # Standardize column names
        column_mapping = {
            'company': 'Company', 'Company': 'Company', 'COMPANY': 'Company',
            'mailid': 'Mailid', 'Mailid': 'Mailid', 'MAILID': 'Mailid',
            'Mail Id': 'Mailid', 'mail id': 'Mailid', 'Mail id': 'Mailid',
            'Email': 'Mailid', 'email': 'Mailid', 'EMAIL': 'Mailid',
            'linkedin profile': 'Linkedin Profile', 
            'Linkedin Profile': 'Linkedin Profile',
            'LinkedIn Profile': 'Linkedin Profile',
            'LinkedIn': 'Linkedin Profile', 
            'linkedin': 'Linkedin Profile',
            'LINKEDIN PROFILE': 'Linkedin Profile',
            'name': 'Name', 'Name': 'Name', 'NAME': 'Name',
            'Person Name': 'Name', 'person name': 'Name'
        }
        df = df.rename(columns=column_mapping)
        
        # Handle multiple emails in single cell
        df = expand_multiple_emails(df)
        
        return df
        
    except requests.exceptions.Timeout:
        print(f"❌ Request timed out. Check your internet connection.")
        return None
    except requests.exceptions.ConnectionError:
        print(f"❌ Connection error. Check your internet connection.")
        return None
    except Exception as e:
        print(f"❌ Error loading Google Sheet: {e}")
        import traceback
        traceback.print_exc()
        return None


def load_contacts_from_excel():
    """Load contacts from local Excel file"""
    try:
        if not os.path.exists(CONTACTS_FILE):
            print(f"❌ Contacts file not found: {CONTACTS_FILE}")
            return None
        
        if os.path.getsize(CONTACTS_FILE) == 0:
            print(f"❌ Contacts file is empty: {CONTACTS_FILE}")
            return None
        
        df = pd.read_excel(CONTACTS_FILE, engine='openpyxl')
        print(f"✅ Loaded {len(df)} contacts from {CONTACTS_FILE}")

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
        
        # Handle multiple emails in single cell
        df = expand_multiple_emails(df)
        
        return df
        
    except Exception as e:
        print(f"❌ Error loading Excel file: {e}")
        return None


def load_contacts():
    """Load contacts from configured source"""
    if USE_GOOGLE_SHEET:
        return load_contacts_from_google_sheet()
    else:
        return load_contacts_from_excel()


# =================== EMAIL FUNCTIONS ====================

def get_email_subject(company):
    """Generate impressive subject line"""
    return f"Backend Developer | Full Stack Developer | Node.js & Python | Interested in SDE Role at {company}"


def get_email_body(company, name=None):
    """Generate email body with dynamic company name"""
    
    # Personalized greeting
    if name and str(name).lower() != "nan" and str(name).strip():
        first_name = str(name).split()[0]
        greeting = f"Hi {first_name},"
    else:
        greeting = "Hi Team,"
    
    body = f"""{greeting}

I came across {company} and was impressed by the engineering work your team is building. I'm reaching out to explore opportunities for Software Development Engineer (Backend / Full Stack) roles.

A quick introduction about me:

• 1.5+ years of industry experience in backend systems, API integrations, production debugging, monitoring, and financial workflows

• Currently working at MobiKwik as Integration Engineer / TechOps Engineer, where I diagnose production API and transaction issues, build monitoring dashboards, optimize SQL/MongoDB queries, and automate incident investigation workflows using LLM-based analysis

• Previously worked at Stashfin, building REST and gRPC APIs for AML, CKYC, PAN verification, and third-party integrations supporting large-scale onboarding systems

• Strong backend expertise in Node.js, Fastify, Express.js, Python, Django, FastAPI, PostgreSQL, MongoDB, Redis, Docker, REST APIs, and Microservices

• Built production-focused projects including a Digital Wallet API with secure transactions and a Healthcare Management System with JWT authentication and Docker-based deployment

• 300+ problems solved across LeetCode and GeeksforGeeks with a solid foundation in Data Structures and Algorithms

• B.Tech in Computer Science (CGPA: 8.3) from MAIT and available for immediate joining

I would love the opportunity to contribute to {company}'s engineering team. My resume is attached for your review.

If there are any suitable openings, I would greatly appreciate the opportunity to discuss how my experience aligns with your requirements.

Looking forward to hearing from you.

Best regards,

{YOUR_NAME}
{YOUR_PHONE}
LinkedIn: {YOUR_LINKEDIN}
GitHub: {YOUR_GITHUB}
"""
    return body


def check_resume_exists():
    """Check if resume file exists"""
    if os.path.exists(RESUME_FILE):
        print(f"✅ Resume found: {RESUME_FILE}")
        return True
    else:
        print(f"⚠️  Resume not found: {RESUME_FILE}")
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
        print(f"❌ Resume file not found: {RESUME_FILE}")
        return False


# =================== TRACKING FUNCTIONS ====================

def load_or_create_tracking():
    """Load existing tracking file or create new one"""
    if os.path.exists(TRACKING_FILE):
        try:
            if os.path.getsize(TRACKING_FILE) > 0:
                df = pd.read_excel(TRACKING_FILE, engine='openpyxl')
                # Ensure all tracking columns exist
                for col in TRACKING_COLUMNS:
                    if col not in df.columns:
                        df[col] = ""
                return df
            else:
                print("⚠️  Tracking file is empty. Creating new one...")
                return pd.DataFrame(columns=TRACKING_COLUMNS)
        except Exception as e:
            print(f"⚠️  Error reading tracking file: {e}")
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
    return email.lower() in tracking_df["Email"].str.lower().values


# =================== PREVIEW & SEND FUNCTIONS ====================

def preview_email(to_email, company, name, subject, body, tracking_id=None):
    """Print email preview in test mode"""
    print("\n" + "=" * 70)
    print("📧 EMAIL PREVIEW (TEST MODE)")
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
    print(f"📎 Attachment: {RESUME_FILE}")
    print("=" * 70)


def send_email(to_email, company, linkedin, name=None):
    """Send email to one or more recipients (handles comma/semicolon-separated emails)"""

    # Safety split: handle cases where expansion didn't catch multiple emails
    raw_emails = [e.strip() for e in to_email.replace(';', ',').split(',') if '@' in e.strip()]

    if not raw_emails:
        print(f"❌ No valid email addresses found in: {to_email}")
        return False, None

    subject = get_email_subject(company)
    
    # Generate a single tracking ID for this email (shared across all recipients if multiple)
    tracking_id = generate_tracking_id()
    body = get_email_body_with_pixel(company, name, tracking_id)

    # TEST MODE — Just preview, don't send
    if TEST_MODE:
        for addr in raw_emails:
            preview_email(addr, company, name, subject, body, tracking_id)
        print("✅ [TEST MODE] Email simulated successfully!")
        return True, tracking_id

    # REAL MODE — Send with connection reuse for efficiency
    all_success = True
    server = None
    
    try:
        # Open SMTP connection once
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)

        for addr in raw_emails:
            try:
                # Create fresh message for each recipient
                msg = MIMEMultipart("alternative")
                msg["From"] = SENDER_EMAIL
                msg["To"] = addr
                msg["Subject"] = subject
                
                # Plain text version (without pixel)
                msg.attach(MIMEText(body.replace(get_tracking_pixel_html(tracking_id), ""), "plain"))
                # HTML version (with tracking pixel)
                html_body = body.replace('\n', '<br>\n')
                msg.attach(MIMEText(html_body, "html"))

                # Attach resume
                if not attach_resume(msg):
                    print(f"   ⚠️  Skipping {addr} - Resume attachment failed")
                    all_success = False
                    continue

                # Send email
                server.sendmail(SENDER_EMAIL, addr, msg.as_string())
                print(f"   ✅ Sent to: {addr} (Tracking: {tracking_id[:8]}...)")

            except smtplib.SMTPRecipientsRefused as e:
                print(f"   ❌ Recipient refused: {addr} - {str(e)}")
                all_success = False
            except smtplib.SMTPDataError as e:
                print(f"   ❌ Data error for {addr}: {str(e)}")
                all_success = False
            except Exception as e:
                print(f"   ❌ Failed to send to {addr}: {str(e)}")
                all_success = False

    except smtplib.SMTPAuthenticationError:
        print(f"❌ SMTP Authentication failed! Check your email/password in config.py")
        print("   💡 Make sure you're using an App Password, not your regular password")
        return False, None
    except smtplib.SMTPConnectError as e:
        print(f"❌ SMTP Connection error: {str(e)}")
        return False, None
    except Exception as e:
        print(f"❌ SMTP error: {str(e)}")
        return False, None
    finally:
        # Always close connection
        if server:
            try:
                server.quit()
            except Exception:
                pass

    return all_success, tracking_id


# =================== MAIN FUNCTION ====================

def main():
    print("\n" + "=" * 70)
    print("📧 EMAIL AUTOMATION SCRIPT")
    print("=" * 70)
    
    if TEST_MODE:
        print("🧪 MODE: TEST (No emails will be sent)")
    else:
        print("🚀 MODE: REAL (Emails will be sent!)")
    
    if USE_GOOGLE_SHEET:
        print("📊 DATA SOURCE: Google Sheet")
    else:
        print("📊 DATA SOURCE: Local Excel File")
    
    print(f"📡 Tracking pixel: {PUBLIC_URL}/track/<id>")
    print("=" * 70)
    
    # Check resume exists
    if not check_resume_exists():
        return
    
    # Load contacts
    contacts_df = load_contacts()
    if contacts_df is None or len(contacts_df) == 0:
        print("❌ No contacts loaded. Exiting.")
        return
    
    # Validate required columns
    required_columns = ["Company", "Mailid"]
    missing_columns = [col for col in required_columns if col not in contacts_df.columns]
    
    if missing_columns:
        print(f"❌ Missing required columns: {missing_columns}")
        print(f"   Found columns: {list(contacts_df.columns)}")
        print(f"\n💡 Your Google Sheet should have these headers:")
        print("   Company | Mailid | Linkedin Profile | Name")
        print(f"\n⚠️  Also check SHEET_NAME in config.py matches your tab name!")
        return
    
    print(f"✅ Columns validated")
    
    # Load tracking
    tracking_df = load_or_create_tracking()
    print(f"📊 Already sent: {len(tracking_df)} emails")
    
    # Count new contacts
    new_contacts = 0
    for _, row in contacts_df.iterrows():
        email = str(row["Mailid"]).strip()
        if email and email.lower() != "nan" and "@" in email:
            if not is_already_sent(tracking_df, email):
                new_contacts += 1
    
    print(f"📬 New contacts to email: {new_contacts}")
    
    if new_contacts == 0:
        print("\n✅ All contacts have already been emailed!")
        print("💡 Add new contacts to Google Sheet or delete tracking.xlsx to resend")
        return
    
    print("\n" + "-" * 70)
    
    # Send emails
    sent_count = 0
    skipped_count = 0
    failed_count = 0
    
    for index, row in contacts_df.iterrows():
        company = str(row["Company"]).strip()
        email = str(row["Mailid"]).strip()
        
        # Get optional fields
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
        
        # Validate company
        if not company or company.lower() == "nan":
            print(f"⚠️  Missing company name — Skipping")
            failed_count += 1
            continue
        
        # Validate email
        if not email or email.lower() == "nan" or "@" not in email:
            print(f"⚠️  Invalid email '{email}' for {company} — Skipping")
            failed_count += 1
            continue
        
        # Skip if already sent
        if is_already_sent(tracking_df, email):
            print(f"⏭️  {company} ({email}) — Already sent, skipping")
            skipped_count += 1
            continue
        
        # Send email
        print(f"\n📤 [{sent_count + 1}/{new_contacts}] Sending to: {company}")
        print(f"   📧 Email: {email}")
        if name:
            print(f"   👤 Name: {name}")
        print(f"   🕐 Time: {datetime.now().strftime('%H:%M:%S')}")
        
        success, tracking_id = send_email(email, company, linkedin, name)
        
        if success:
            # Add to tracking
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
            
            # Delay before next email
            remaining = new_contacts - sent_count
            if remaining > 0:
                delay_msg = f"{EMAIL_DELAY} seconds" if EMAIL_DELAY < 60 else f"{EMAIL_DELAY // 60} minutes"
                print(f"⏳ Waiting {delay_msg}... ({remaining} remaining)")
                time.sleep(EMAIL_DELAY)
        else:
            print(f"❌ Failed to send to {company}")
            failed_count += 1
    
    # Summary
    print("\n" + "=" * 70)
    print("📊 SUMMARY")
    print("=" * 70)
    print(f"✅ Emails {'simulated' if TEST_MODE else 'sent'}: {sent_count}")
    print(f"⏭️  Skipped (already sent): {skipped_count}")
    print(f"❌ Failed/Invalid: {failed_count}")
    print(f"📁 Tracking saved to: {TRACKING_FILE}")
    
    if TEST_MODE:
        print("\n" + "-" * 70)
        print("💡 TO SEND REAL EMAILS:")
        print("   1. Generate Gmail App Password")
        print("   2. Update SENDER_PASSWORD in config.py")
        print("   3. Set TEST_MODE = False in config.py")
        print("   4. Delete tracking.xlsx (if you want to resend)")
        print("   5. Run: python send_emails.py")
    
    print("=" * 70)


if __name__ == "__main__":
    main()