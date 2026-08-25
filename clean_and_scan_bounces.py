import imaplib
import email
import json
import logging
import os
import re
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s'
)

CONFIG_FILE = "email_config.json"
BLACKLIST_FILE = "bounced_emails_blacklist.json"
REPLIES_FILE = "recruiter_positive_replies.json"

EXCEL_FILES = [
    "Ahmedabad_500_Tech_Companies.xlsx",
    "Ahmedabad_Industry_Analyst_Companies_400.xlsx",
    "Ahmedabad_Remote_Active_Coding_Internships_Jobs.xlsx",
    "PharmaTech_Expo_Ahmedabad_2026_Directory.xlsx"
]

def load_config():
    with open(CONFIG_FILE, 'r') as f:
        return json.load(f)

def fast_scan_imap():
    config = load_config()
    logging.info("Connecting to Gmail IMAP...")
    
    mail = imaplib.IMAP4_SSL('imap.gmail.com')
    mail.login(config['sender_email'], config['app_password'])
    mail.select('inbox')
    
    # 1. Search bounce notifications
    status, messages = mail.search(None, '(FROM "mailer-daemon@googlemail.com")')
    bounce_msg_ids = messages[0].split()
    logging.info(f"Total Bounce Messages Found: {len(bounce_msg_ids)}")
    
    bounced_emails = {}
    
    # Process in batch chunks of 50
    chunk_size = 50
    for i in range(0, len(bounce_msg_ids), chunk_size):
        chunk = bounce_msg_ids[i:i + chunk_size]
        msg_set = b','.join(chunk).decode('ascii')
        res, data = mail.fetch(msg_set, '(BODY.PEEK[TEXT])')
        
        for item in data:
            if isinstance(item, tuple):
                body = item[1].decode('utf-8', errors='ignore')
                
                # Extract target
                failed_match = re.search(r'wasn\'t delivered to\s+([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})', body, re.I)
                if not failed_match:
                    failed_match = re.search(r'<([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})>:\s+(.*)', body)
                if not failed_match:
                    emails_in_body = re.findall(r'([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})', body)
                    for em in emails_in_body:
                        em_clean = em.lower()
                        if em_clean != config['sender_email'].lower() and not any(skip in em_clean for skip in ['google.com', 'googlemail.com', 'gmail.com']):
                            failed_match = em_clean
                            break
                            
                target_email = failed_match.group(1).lower() if hasattr(failed_match, 'group') else (failed_match if isinstance(failed_match, str) else None)
                
                if target_email and '@' in target_email:
                    reason = "Address Not Found / User Unknown"
                    if "550" in body or "user unknown" in body.lower() or "recipient address rejected" in body.lower():
                        reason = "550 User Unknown / Rejected by Remote Server"
                    elif "domain not found" in body.lower() or "does not exist" in body.lower():
                        reason = "Domain / DNS Mail Server Inactive"
                    elif "quota" in body.lower() or "full" in body.lower():
                        reason = "Recipient Mailbox Full"
                        
                    bounced_emails[target_email] = {
                        "failed_email": target_email,
                        "reason": reason,
                        "action": "Permanently Blacklisted"
                    }
                    
    with open(BLACKLIST_FILE, 'w') as f:
        json.dump(bounced_emails, f, indent=2)
        
    logging.info(f"✅ Extracted {len(bounced_emails)} Unique Bounced Addresses to {BLACKLIST_FILE}")
    
    # 2. Check recruiter human replies (last 50 messages)
    status, human_msgs = mail.search(None, 'ALL')
    all_ids = human_msgs[0].split()
    recruiter_replies = []
    
    if all_ids:
        recent_ids = b','.join(all_ids[-50:]).decode('ascii')
        res, data = mail.fetch(recent_ids, '(BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE)])')
        for item in data:
            if isinstance(item, tuple):
                hdr_text = item[1].decode('utf-8', errors='ignore')
                from_m = re.search(r'From:\s*(.*)', hdr_text, re.I)
                subj_m = re.search(r'Subject:\s*(.*)', hdr_text, re.I)
                date_m = re.search(r'Date:\s*(.*)', hdr_text, re.I)
                
                from_str = from_m.group(1).strip() if from_m else ''
                subj_str = subj_m.group(1).strip() if subj_m else ''
                date_str = date_m.group(1).strip() if date_m else ''
                
                if from_str and not any(skip in from_str.lower() for skip in ['mailer-daemon', 'google', 'security', 'noreply', 'notifications', 'internshala', 'unstop']):
                    recruiter_replies.append({
                        "from": from_str,
                        "subject": subj_str,
                        "date": date_str
                    })
                    
    with open(REPLIES_FILE, 'w') as f:
        json.dump(recruiter_replies, f, indent=2)
        
    mail.logout()
    return bounced_emails, recruiter_replies

def update_excel_sheets(bounced_emails):
    bounced_set = set(bounced_emails.keys())
    red_fill = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
    red_font = Font(color="721C24", bold=True)
    
    for xf in EXCEL_FILES:
        if not os.path.exists(xf):
            continue
        logging.info(f"Syncing bounce markers in {xf}...")
        wb = openpyxl.load_workbook(xf)
        modified = False
        
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            email_col = None
            status_col = None
            
            for col in range(1, ws.max_column + 1):
                h = str(ws.cell(row=1, column=col).value or '').lower()
                if 'email' in h or 'mailbox' in h:
                    email_col = col
                if 'status' in h:
                    status_col = col
                    
            if not email_col or not status_col:
                continue
                
            for r in range(2, ws.max_row + 1):
                em = str(ws.cell(row=r, column=email_col).value or '').strip().lower()
                if em in bounced_set:
                    reason = bounced_emails[em]["reason"]
                    cell = ws.cell(row=r, column=status_col, value=f"Bounced: {reason}")
                    cell.fill = red_fill
                    cell.font = red_font
                    modified = True
                    
        if modified:
            wb.save(xf)
            logging.info(f"  💾 Updated {xf}")

if __name__ == '__main__':
    bounced, replies = fast_scan_imap()
    update_excel_sheets(bounced)
    print("\n" + "="*70)
    print(f"🎉 BOUNCE & RECRUITER AUDIT REPORT:")
    print(f"• Total Bounced Addresses Blacklisted: {len(bounced)}")
    print(f"• Total Recruiter Human Replies / Active Threads: {len(replies)}")
    print("="*70)
