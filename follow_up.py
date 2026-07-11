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

from config import (
    SENDER_EMAIL, SENDER_PASSWORD, SMTP_SERVER, SMTP_PORT,
    TRACKING_FILE, RESUME_FILE, EMAIL_DELAY_REAL, EMAIL_DELAY_TEST,
    FOLLOW_UP_DAYS, FOLLOW_UP_DAYS_TEST, TEST_MODE, MAX_FOLLOW_UPS,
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


def get_follow_up_body_with_pixel(body, tracking_id=None):
    """Append tracking pixel to follow-up email body"""
    if tracking_id:
        pixel = get_tracking_pixel_html(tracking_id)
        return body + f"\n\n{pixel}"
    return body


def get_follow_up_subject(company):
    """Generate follow-up subject line"""
    return f"Following Up — Backend Developer | Full Stack | {company}"

def get_follow_up_body(company, name=None):
    """Generate follow-up email body"""
    
    if name and str(name).lower() != "nan" and str(name).strip():
        first_name = str(name).split()[0]
        greeting = f"Hi {first_name},"
    else:
        greeting = "Hi Team,"

    body = f"""{greeting}

Just following up on my previous note — wanted to make sure it didn't get buried!

I'm a backend engineer (MobiKwik, Stashfin) who really enjoys building APIs, debugging production issues, and working with Node.js, Python, and databases.

If there's a potential fit at {company}, I'd love to explore — whether that's a quick chat, an assignment, or anything else that works for you.

Resume attached just in case.

Thanks for your time!

Best,
{YOUR_NAME}
Phone: {YOUR_PHONE}
LinkedIn: {YOUR_LINKEDIN}
"""
    return body


def preview_email(to_email, company, subject, body, tracking_id=None):
    """Print email preview in test mode"""
    print("\n" + "=" * 60)
    print("FOLLOW-UP EMAIL PREVIEW (TEST MODE)")
    print("=" * 60)
    print(f"To:      {to_email}")
    print(f"From:    {SENDER_EMAIL}")
    print(f"Subject: {subject}")
    if tracking_id:
        print(f"Tracking: {PUBLIC_URL}/track/{tracking_id}")
    print("-" * 60)
    print("Body:")
    print("-" * 60)
    print(body)
    print("-" * 60)
    print(f"Attachment: {RESUME_FILE}")
    print("=" * 60)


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


def send_follow_up(to_email, company, name=None):
    """Send follow-up email to a single recipient with tracking pixel"""
    
    subject = get_follow_up_subject(company)
    body = get_follow_up_body(company, name)
    
    # Generate tracking ID
    tracking_id = generate_tracking_id()
    body_with_pixel = get_follow_up_body_with_pixel(body, tracking_id)
    
    # TEST MODE
    if TEST_MODE:
        preview_email(to_email, company, subject, body_with_pixel, tracking_id)
        print("[TEST MODE] Follow-up simulated successfully!")
        return True, tracking_id
    
    # REAL MODE
    try:
        msg = MIMEMultipart("alternative")
        msg["From"] = SENDER_EMAIL
        msg["To"] = to_email
        msg["Subject"] = subject
        
        # Plain text version (without pixel)
        msg.attach(MIMEText(body, "plain"))
        # HTML version (with tracking pixel)
        html_body = body_with_pixel.replace('\n', '<br>\n')
        msg.attach(MIMEText(html_body, "html"))
        
        if not attach_resume(msg):
            return False, None
        
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.sendmail(SENDER_EMAIL, to_email, msg.as_string())
        server.quit()
        
        return True, tracking_id
        
    except Exception as e:
        print(f"Error sending to {to_email}: {str(e)}")
        return False, None


def main():
    print("\n" + "=" * 60)
    print("FOLLOW-UP EMAIL SCRIPT STARTED")
    if TEST_MODE:
        print("RUNNING IN TEST MODE — No emails will be sent!")
        print(f"   (Follow-up threshold: {DAYS_THRESHOLD} days for testing)")
    else:
        print("RUNNING IN REAL MODE — Emails will be sent!")
    print(f"TRACKING PIXEL: {PUBLIC_URL}/track/<id>")
    print("=" * 60)
    
    # Load tracking file
    if not os.path.exists(TRACKING_FILE):
        print(f"Tracking file not found: {TRACKING_FILE}")
        print("Run send_emails.py first!")
        return
    
    tracking_df = pd.read_excel(TRACKING_FILE, engine='openpyxl')
    print(f"Loaded {len(tracking_df)} records from tracking file {datetime.now()}")
    
    # Find emails needing follow-up
    today = datetime.now()
    follow_up_list = []
    
    for index, row in tracking_df.iterrows():
        status = str(row["Status"])
        date_sent = pd.to_datetime(row["Date_Sent"])
        follow_up_count = int(row.get("Follow_Up_Count", 0))
        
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
        
        # Show status of each record
        print(f"   {row['Company']}: Status={status}, Days={days_passed}, Follow-ups={follow_up_count}")
        
        if status in ["Sent", "No Response", "Follow-Up Sent"] and days_passed >= DAYS_THRESHOLD and follow_up_count < MAX_FOLLOW_UPS:
            if status != "Replied":
                follow_up_list.append(index)
    
    if not follow_up_list:
        print("\nNo follow-ups needed at this time!")
        print(f"Follow-ups are sent after {DAYS_THRESHOLD} days of no response.")
        print("Update 'Status' column to 'No Response' for contacts who haven't replied.")
        return
    
    print(f"\nFound {len(follow_up_list)} contacts needing follow-up")
    
    # Send follow-ups
    sent_count = 0
    
    for idx, index in enumerate(follow_up_list):
        row = tracking_df.loc[index]
        company = row["Company"]
        email = row["Email"]
        
        # Get name from tracking row
        follow_up_name = row.get("Name", "")
        if pd.isna(follow_up_name) or str(follow_up_name).lower() == "nan":
            follow_up_name = ""

        print(f"\nSending follow-up to: {company} ({email})...")
        
        success, tracking_id = send_follow_up(email, company, follow_up_name)
        
        if success:
            # Update tracking
            tracking_df.at[index, "Status"] = "Follow-Up Sent"
            tracking_df.at[index, "Follow_Up_Count"] = int(row.get("Follow_Up_Count", 0)) + 1
            tracking_df.at[index, "Last_Follow_Up_Date"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            # CRITICAL: Save the new tracking ID so follow-up opens can be tracked
            if tracking_id:
                tracking_df.at[index, "Tracking_ID"] = tracking_id
            tracking_df.to_excel(TRACKING_FILE, index=False)
            
            sent_count += 1
            
            # Delay
            remaining = len(follow_up_list) - idx - 1
            if remaining > 0:
                print(f"Waiting {EMAIL_DELAY} seconds before next email... ({remaining} remaining)")
                print(datetime.now())
                time.sleep(EMAIL_DELAY)
                print(datetime.now())
        else:
            print(f"Failed to send follow-up to {company}")
    
    print("\n" + "=" * 60)
    print("FOLLOW-UP SUMMARY")
    print("=" * 60)
    print(f"Follow-ups {'simulated' if TEST_MODE else 'sent'}: {sent_count}")
    print(f"Tracking updated: {TRACKING_FILE}")
    print("=" * 60)


if __name__ == "__main__":
    main()