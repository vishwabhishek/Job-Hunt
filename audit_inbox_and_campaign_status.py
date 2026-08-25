import imaplib
import email
from email.header import decode_header
import json
import os
import re
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

CONFIG_FILE = "email_config.json"
EXCEL_FILE = "Ahmedabad_500_Tech_Companies.xlsx"
STATE_FILE = "campaign_500_state.json"

def clean_subject(subj):
    if not subj:
        return ""
    decoded_list = decode_header(subj)
    result = ""
    for decoded_string, charset in decoded_list:
        if isinstance(decoded_string, bytes):
            result += decoded_string.decode(charset or 'utf-8', errors='ignore')
        else:
            result += str(decoded_string)
    return result

def audit_inbox_and_bounces():
    if not os.path.exists(CONFIG_FILE):
        print("Config file not found.")
        return

    with open(CONFIG_FILE) as f:
        cfg = json.load(f)

    email_user = cfg["sender_email"]
    app_pwd = cfg["app_password"].replace(" ", "")

    print("Connecting to Gmail IMAP...")
    mail = imaplib.IMAP4_SSL("imap.gmail.com")
    mail.login(email_user, app_pwd)

    # 1. Scan Inbox for Bounces and Recruiter Replies
    mail.select("inbox")
    status, messages = mail.search(None, "ALL")
    email_ids = messages[0].split()

    print(f"Total Inbox Messages: {len(email_ids)}")

    bounces = []
    replies = []

    # Read last 150 inbox messages
    recent_ids = email_ids[-150:] if len(email_ids) > 150 else email_ids

    for eid in reversed(recent_ids):
        status, msg_data = mail.fetch(eid, "(RFC822)")
        for response_part in msg_data:
            if isinstance(response_part, tuple):
                msg = email.message_from_bytes(response_part[1])
                subj = clean_subject(msg.get("Subject", ""))
                from_addr = msg.get("From", "")
                date_str = msg.get("Date", "")

                body_text = ""
                if msg.is_multipart():
                    for part in msg.walk():
                        if part.get_content_type() == "text/plain":
                            body_text = part.get_payload(decode=True).decode("utf-8", errors="ignore")
                            break
                else:
                    body_text = msg.get_payload(decode=True).decode("utf-8", errors="ignore")

                # Detect Bounce / DSN
                is_bounce = False
                if any(k in from_addr.lower() for k in ["mailer-daemon", "postmaster", "mail-noreply@google.com"]):
                    is_bounce = True
                elif any(k in subj.lower() for k in ["delivery status notification", "failure", "undeliverable", "address not found", "could not be delivered"]):
                    is_bounce = True

                if is_bounce:
                    # Extract target bounced email
                    target_match = re.search(r'([a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+)', body_text)
                    bounced_to = target_match.group(1) if target_match else "Unknown Target"
                    
                    # Extract failure reason
                    reason = "Mailbox Not Found / Disabled"
                    if "550" in body_text:
                        reason = "550 Recipient Rejected / User Unknown"
                    elif "554" in body_text:
                        reason = "554 Delivery Failed"
                    elif "does not exist" in body_text.lower():
                        reason = "Address does not exist"

                    bounces.append({
                        "id": eid.decode(),
                        "from": from_addr,
                        "subject": subj,
                        "date": date_str,
                        "bounced_to": bounced_to,
                        "reason": reason,
                        "snippet": body_text[:200].replace('\n', ' ')
                    })
                else:
                    # Potential Recruiter reply or auto-responder
                    if "application" in subj.lower() or "abhishek" in subj.lower() or "intern" in subj.lower() or "resume" in subj.lower() or "career" in from_addr.lower() or "hr" in from_addr.lower():
                        replies.append({
                            "id": eid.decode(),
                            "from": from_addr,
                            "subject": subj,
                            "date": date_str,
                            "snippet": body_text[:250].replace('\n', ' ')
                        })

    mail.logout()

    print("\n" + "=" * 75)
    print(f"GMAIL INBOX SCAN COMPLETE!")
    print(f"Total Recruiter Replies / Reverts: {len(replies)}")
    print(f"Total Bounces / Delivery Failures: {len(bounces)}")
    print("=" * 75)

    if replies:
        print("\n📬 RECENT RECRUITER REPLIES & CONFIRMATIONS:")
        for idx, r in enumerate(replies[:10], 1):
            print(f"{idx:2d}. From: {r['from']}")
            print(f"    Subject: {r['subject']}")
            print(f"    Date: {r['date']}")
            print(f"    Snippet: {r['snippet'][:120]}...\n")

    if bounces:
        print(f"\n⚠️ BOUNCED / INACTIVE MAILBOXES DETECTED ({len(bounces)} total):")
        for idx, b in enumerate(bounces[:10], 1):
            print(f"{idx:2d}. Bounced Address: {b['bounced_to']}")
            print(f"    Reason: {b['reason']}")
            print(f"    Subject: {b['subject']}")
            print(f"    Date: {b['date']}\n")

    # 2. Audit Ahmedabad 500 Excel Tracker
    if os.path.exists(EXCEL_FILE):
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["All Ahmedabad Tech (500+)"]

        bounced_emails = {b["bounced_to"].strip().lower() for b in bounces if b["bounced_to"] != "Unknown Target"}

        red_fill = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
        green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
        blue_fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
        thin_border = Border(
            left=Side(style='thin', color='D9E2EC'), right=Side(style='thin', color='D9E2EC'),
            top=Side(style='thin', color='D9E2EC'), bottom=Side(style='thin', color='D9E2EC')
        )

        # Add Column O for Live Revert / Bounce Status if not present
        if ws.cell(3, 15).value != "Live Inbox Status":
            ws.cell(3, 15, value="Live Inbox Status").font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            ws.cell(3, 15).fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            ws.cell(3, 15).alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions["O"].width = 28

        category_counts = {
            "Delivered (Active)": 0,
            "Bounced (Inactive Mailbox)": 0,
            "Skipped (No Active MX)": 0,
            "Queued for Reset (Daily Limit)": 0,
            "Unsent / Pending": 0
        }

        for r in range(4, ws.max_row + 1):
            email_val = str(ws.cell(r, 8).value or "").strip().lower()
            outreach_stat = str(ws.cell(r, 12).value or "")

            if email_val in bounced_emails:
                ws.cell(r, 15, value="Bounced (Inactive Mailbox)").fill = red_fill
                category_counts["Bounced (Inactive Mailbox)"] += 1
            elif "Sent" in outreach_stat:
                ws.cell(r, 15, value="Delivered (Active)").fill = green_fill
                category_counts["Delivered (Active)"] += 1
            elif "Skipped" in outreach_stat:
                ws.cell(r, 15, value="Skipped (No Active MX)").fill = yellow_fill
                category_counts["Skipped (No Active MX)"] += 1
            elif "550" in outreach_stat or "Daily" in outreach_stat:
                ws.cell(r, 15, value="Queued (Daily Limit Reached)").fill = blue_fill
                category_counts["Queued for Reset (Daily Limit)"] += 1
            else:
                ws.cell(r, 15, value="Unsent / Pending")
                category_counts["Unsent / Pending"] += 1

            ws.cell(r, 15).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(r, 15).border = thin_border

        wb.save(EXCEL_FILE)
        print("\n" + "=" * 75)
        print(f"MASTER TRACKER AUDIT BREAKDOWN ({ws.max_row - 3} Companies):")
        print("=" * 75)
        for cat, cnt in category_counts.items():
            print(f"  • {cat:<32}: {cnt} ({(cnt/(ws.max_row-3))*100:.1f}%)")
        print("=" * 75 + "\n")

if __name__ == "__main__":
    audit_inbox_and_bounces()
