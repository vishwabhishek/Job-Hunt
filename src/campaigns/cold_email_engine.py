import os
import sys
import time
import json
import random
import smtplib
import argparse
import logging
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

from email_templates import get_cold_email_content

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("email_outreach.log", mode="a", encoding="utf-8")
    ]
)

EXCEL_FILE = "Data_Analyst_Companies_Ahmedabad.xlsx"
JSON_FILE = "Data_Analyst_Companies_Ahmedabad.json"
DEFAULT_RESUME_PDF = "Developer_Data_Analyst_Resume.pdf"
DEFAULT_SENDER_EMAIL = "your_email@example.com"
CONFIG_FILE = "email_config.json"

def load_or_create_config():
    """Loads email credentials securely from email_config.json or environment."""
    cfg = {
        "sender_email": os.environ.get("SENDER_EMAIL", DEFAULT_SENDER_EMAIL),
        "app_password": os.environ.get("GMAIL_APP_PASSWORD", ""),
        "sender_name": "Full Stack / Python Developer",
        "resume_pdf_path": DEFAULT_RESUME_PDF,
        "daily_limit": 30,
        "min_delay_seconds": 45,
        "max_delay_seconds": 75
    }

    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                cfg.update(saved)
        except Exception as e:
            logging.warning(f"Could not load config file: {e}")
    else:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
        logging.info(f"Created template config at '{CONFIG_FILE}'")

    # Clean app password (remove spaces)
    if isinstance(cfg.get("app_password"), str):
        cfg["app_password"] = cfg["app_password"].replace(" ", "").strip()

    return cfg

def create_email_message(sender_email, sender_name, recipient_email, subject, body_html, body_text, resume_pdf_path=None):
    """Creates a standard MIME multipart email with PDF attachment."""
    msg = MIMEMultipart("mixed")
    msg["From"] = f"{sender_name} <{sender_email}>"
    msg["To"] = recipient_email
    msg["Subject"] = subject

    # Alternative part for text/html
    alt_part = MIMEMultipart("alternative")
    alt_part.attach(MIMEText(body_text, "plain", "utf-8"))
    alt_part.attach(MIMEText(body_html, "html", "utf-8"))
    msg.attach(alt_part)

    # Attach resume PDF if present
    if resume_pdf_path and os.path.exists(resume_pdf_path):
        with open(resume_pdf_path, "rb") as f:
            pdf_data = f.read()
            pdf_part = MIMEApplication(pdf_data, _subtype="pdf")
            pdf_name = os.path.basename(resume_pdf_path)
            pdf_part.add_header("Content-Disposition", "attachment", filename=pdf_name)
            msg.attach(pdf_part)
    elif resume_pdf_path:
        logging.warning(f"Resume PDF not found at {resume_pdf_path}, sending without attachment.")

    return msg

def send_single_email(server, sender_email, recipient_email, msg):
    """Sends an email through an active SMTP server connection."""
    server.sendmail(sender_email, [recipient_email], msg.as_string())

def preview_mode(limit=3):
    """Prints a preview of the emails without sending."""
    print("=" * 70)
    print("COLD EMAIL PREVIEW MODE (DRY RUN - NO EMAILS WILL BE SENT)")
    print("=" * 70)

    if not os.path.exists(JSON_FILE):
        print(f"Error: {JSON_FILE} not found.")
        return

    with open(JSON_FILE, "r", encoding="utf-8") as f:
        companies = json.load(f)

    valid_targets = [c for c in companies if c.get("primary_email")]
    print(f"Total companies with verified emails: {len(valid_targets)} / {len(companies)}\n")

    for idx, c in enumerate(valid_targets[:limit], 1):
        subject, html, text = get_cold_email_content(c['name'], role_type="Internship")
        print(f"--- PREVIEW #{idx} ---")
        print(f"To: {c['primary_email']} ({c['name']})")
        print(f"Subject: {subject}")
        print(f"Attached: {DEFAULT_RESUME_PDF}")
        print("\nPlain Text Content:")
        print(text)
        print("-" * 70)

def test_send_to_self(cfg):
    """Sends a single test email with resume attachment to the user's own email."""
    sender_email = cfg["sender_email"]
    app_password = cfg["app_password"]
    resume_path = cfg["resume_pdf_path"]

    if not app_password or app_password == "YOUR_16_CHAR_GMAIL_APP_PASSWORD":
        print("\n" + "!" * 70)
        print("ERROR: Gmail App Password is not configured.")
        print("Please update 'email_config.json' with your 16-character Gmail App Password.")
        print("!" * 70 + "\n")
        return False

    print(f"\nSending test email to YOUR inbox ({sender_email}) to verify formatting & attachment...")
    subject, html, text = get_cold_email_content("Sample Analytics Company", role_type="Internship")
    msg = create_email_message(sender_email, cfg["sender_name"], sender_email, f"[TEST] {subject}", html, text, resume_path)

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(sender_email, app_password)
            send_single_email(server, sender_email, sender_email, msg)
        print("✅ SUCCESS! Test email was delivered successfully to your inbox.")
        print("Please check your email on your phone or desktop to verify formatting.")
        return True
    except Exception as e:
        print(f"❌ Error sending test email: {e}")
        return False

def run_batch_outreach(cfg, batch_limit=15):
    """Sends emails in safe throttled batches and updates tracking in Excel."""
    sender_email = cfg["sender_email"]
    app_password = cfg["app_password"]
    resume_path = cfg["resume_pdf_path"]

    if not app_password or app_password == "YOUR_16_CHAR_GMAIL_APP_PASSWORD":
        print("\nERROR: Gmail App Password is not configured in 'email_config.json'.")
        return

    # Load dataset
    with open(JSON_FILE, "r", encoding="utf-8") as f:
        records = json.load(f)

    # Filter targets with valid email and not already contacted
    queue = []
    for r in records:
        if r.get("primary_email") and not r.get("outreach_status", "").startswith("Sent"):
            queue.append(r)

    print(f"\nQueue status: {len(queue)} pending companies ready for outreach.")
    to_send = queue[:batch_limit]
    print(f"Selected batch size: {len(to_send)} companies.\n")

    if not to_send:
        print("No pending companies to send emails to.")
        return

    # Connect to SMTP
    try:
        server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
        server.login(sender_email, app_password)
    except Exception as e:
        logging.error(f"Failed to connect/login to SMTP server: {e}")
        return

    sent_count = 0
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    try:
        for idx, comp in enumerate(to_send, 1):
            comp_name = comp.get("name", "Hiring Team")
            target_email = comp["primary_email"]
            logging.info(f"[{idx}/{len(to_send)}] Sending to: {target_email} ({comp_name})...")

            subject, html, text = get_cold_email_content(comp_name, role_type="Internship")
            msg = create_email_message(sender_email, cfg["sender_name"], target_email, subject, html, text, resume_path)

            try:
                try:
                    send_single_email(server, sender_email, target_email, msg)
                except Exception as send_err:
                    logging.warning(f"SMTP connection lost ({send_err}). Reconnecting...")
                    try:
                        server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
                        server.login(sender_email, app_password)
                        send_single_email(server, sender_email, target_email, msg)
                    except Exception as retry_err:
                        raise retry_err

                comp["outreach_status"] = f"Sent on {now_str}"
                comp["sent_timestamp"] = now_str
                sent_count += 1
                logging.info(f"✅ Successfully sent to {comp_name} ({target_email})")
                
                # Incremental save
                with open(JSON_FILE, "w", encoding="utf-8") as f:
                    json.dump(records, f, indent=2, ensure_ascii=False)
                update_excel_tracker(records)
            except Exception as e:
                logging.error(f"❌ Failed to send to {comp_name} ({target_email}): {e}")
                comp["outreach_status"] = f"Failed: {str(e)[:30]}"

            # Throttling delay between sends (unless it's the last one)
            if idx < len(to_send):
                delay = random.randint(cfg.get("min_delay_seconds", 45), cfg.get("max_delay_seconds", 75))
                logging.info(f"⏳ Throttling for {delay} seconds to protect sender reputation...")
                time.sleep(delay)

    finally:
        try:
            server.quit()
        except Exception:
            pass

    # Final save of CSV
    pd.DataFrame(records).to_csv("Data_Analyst_Companies_Ahmedabad.csv", index=False)
    update_excel_tracker(records)

    print("\n" + "=" * 70)
    print(f"OUTREACH COMPLETE! Successfully sent: {sent_count} emails. All trackers updated.")
    print("=" * 70 + "\n")

def update_excel_tracker(records):
    """Adds or updates Outreach Status and Sent Timestamp in the Excel file."""
    if not os.path.exists(EXCEL_FILE):
        return
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["Companies Directory"]
        
        # Add headers if not already there
        headers_map = {ws.cell(3, c).value: c for c in range(1, ws.max_column + 1)}
        status_col = headers_map.get("Outreach Status", ws.max_column + 1)
        
        if "Outreach Status" not in headers_map:
            c = ws.cell(3, status_col, value="Outreach Status")
            c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            c.fill = PatternFill(start_color="334E68", end_color="334E68", fill_type="solid")
            c.alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions[openpyxl.utils.get_column_letter(status_col)].width = 24

        rec_dict = {r["name"]: r for r in records}
        for r_idx in range(4, ws.max_row + 1):
            comp_name = ws.cell(r_idx, 2).value
            if comp_name in rec_dict:
                status = rec_dict[comp_name].get("outreach_status", "Pending")
                cell = ws.cell(r_idx, status_col, value=status)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if "Sent" in status:
                    cell.fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")

        wb.save(EXCEL_FILE)
        logging.info("Excel tracker successfully updated.")
    except Exception as e:
        logging.warning(f"Could not update Excel status: {e}")

def main():
    parser = argparse.ArgumentParser(description="Cold Email Automation Engine for Data Analyst Jobs")
    parser.add_argument("--preview", action="store_true", help="Preview email template on sample companies")
    parser.add_argument("--test", action="store_true", help="Send 1 test email with resume to your own email")
    parser.add_argument("--send", action="store_true", help="Start sending emails to companies")
    parser.add_argument("--limit", type=int, default=15, help="Number of emails to send in this batch (default: 15)")
    args = parser.parse_args()

    cfg = load_or_create_config()

    if args.preview:
        preview_mode(limit=3)
    elif args.test:
        test_send_to_self(cfg)
    elif args.send:
        run_batch_outreach(cfg, batch_limit=args.limit)
    else:
        parser.print_help()

if __name__ == "__main__":
    main()
