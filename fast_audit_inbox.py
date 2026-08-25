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

def run_fast_audit():
    if not os.path.exists(CONFIG_FILE):
        print("Config file not found.")
        return

    with open(CONFIG_FILE) as f:
        cfg = json.load(f)

    email_user = cfg["sender_email"]
    app_pwd = cfg["app_password"].replace(" ", "")

    print("Connecting to Gmail IMAP (SSL)...")
    mail = imaplib.IMAP4_SSL("imap.gmail.com")
    mail.login(email_user, app_pwd)
    mail.select("inbox")

    # 1. Search directly for bounces
    print("Searching for Mailer-Daemon & Delivery Failure messages...")
    status, bounce_ids = mail.search(None, '(OR FROM "mailer-daemon" FROM "postmaster")')
    b_list = bounce_ids[0].split()
    print(f"Total Bounce/DSN Messages in Inbox: {len(b_list)}")

    bounced_addresses = []
    # Read last 30 bounces
    for bid in b_list[-30:]:
        status, data = mail.fetch(bid, '(BODY.PEEK[HEADER.FIELDS (SUBJECT FROM DATE)] BODY.PEEK[TEXT]<0.1000>)')
        header_text = ""
        body_chunk = ""
        for part in data:
            if isinstance(part, tuple):
                content = part[1].decode('utf-8', errors='ignore')
                if "Subject:" in content or "From:" in content:
                    header_text += content
                else:
                    body_chunk += content

        subj_m = re.search(r'Subject:\s*(.*)', header_text, re.I)
        subj = clean_subject(subj_m.group(1).strip()) if subj_m else "Delivery Failure"
        
        target_m = re.search(r'([a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+)', body_chunk + " " + subj)
        target_email = target_m.group(1) if target_m else "Unknown"

        bounced_addresses.append({
            "target": target_email.lower(),
            "subject": subj,
            "snippet": body_chunk[:150].replace('\n', ' ')
        })

    # 2. Search for candidate / recruiter replies (unread or recent with keywords)
    print("Searching for recruiter replies and confirmations...")
    status, reply_ids = mail.search(None, '(OR SUBJECT "Application" SUBJECT "Resume")')
    r_list = reply_ids[0].split()
    print(f"Total Application Related Messages in Inbox: {len(r_list)}")

    recruiter_notes = []
    for rid in r_list[-15:]:
        status, data = mail.fetch(rid, '(BODY.PEEK[HEADER.FIELDS (SUBJECT FROM DATE)])')
        for part in data:
            if isinstance(part, tuple):
                header = part[1].decode('utf-8', errors='ignore')
                from_m = re.search(r'From:\s*(.*)', header, re.I)
                subj_m = re.search(r'Subject:\s*(.*)', header, re.I)
                date_m = re.search(r'Date:\s*(.*)', header, re.I)
                
                from_val = from_m.group(1).strip() if from_m else "-"
                subj_val = clean_subject(subj_m.group(1).strip()) if subj_m else "-"
                date_val = date_m.group(1).strip() if date_m else "-"

                if "mailer-daemon" not in from_val.lower():
                    recruiter_notes.append({
                        "from": from_val,
                        "subject": subj_val,
                        "date": date_val
                    })

    mail.logout()

    print("\n" + "=" * 75)
    print(f"GMAIL LIVE INBOX AUDIT COMPLETE!")
    print(f"Active Recruiter Replies / Acknowledgements: {len(recruiter_notes)}")
    print(f"Recent Bounces / Delivery Failures Audited:   {len(bounced_addresses)}")
    print("=" * 75)

    if recruiter_notes:
        print("\n📬 RECRUITER REPLIES & CONFIRMATIONS:")
        for idx, r in enumerate(recruiter_notes[:8], 1):
            print(f"{idx:2d}. From: {r['from']}")
            print(f"    Subject: {r['subject']}")
            print(f"    Date: {r['date']}\n")

    if bounced_addresses:
        print(f"\n⚠️ BOUNCED / INACTIVE MAILBOXES:")
        for idx, b in enumerate(bounced_addresses[:8], 1):
            print(f"{idx:2d}. Target: {b['target']}")
            print(f"    Subject: {b['subject']}\n")

    # 3. Sync to Excel
    if os.path.exists(EXCEL_FILE):
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["All Ahmedabad Tech (500+)"]

        b_set = {b["target"].strip().lower() for b in bounced_addresses if b["target"] != "Unknown"}

        red_fill = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
        green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
        blue_fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
        thin_border = Border(
            left=Side(style='thin', color='D9E2EC'), right=Side(style='thin', color='D9E2EC'),
            top=Side(style='thin', color='D9E2EC'), bottom=Side(style='thin', color='D9E2EC')
        )

        if ws.cell(3, 15).value != "Live Inbox Status":
            ws.cell(3, 15, value="Live Inbox Status").font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            ws.cell(3, 15).fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            ws.cell(3, 15).alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions["O"].width = 28

        category_counts = {
            "Delivered (Active)": 0,
            "Bounced (Inactive Mailbox)": 0,
            "Skipped (No Active MX)": 0,
            "Queued for Reset (Daily Limit)": 0
        }

        for r in range(4, ws.max_row + 1):
            email_val = str(ws.cell(r, 8).value or "").strip().lower()
            outreach_stat = str(ws.cell(r, 12).value or "")

            if email_val in b_set:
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
                ws.cell(r, 15, value="Pending")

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
    run_fast_audit()
