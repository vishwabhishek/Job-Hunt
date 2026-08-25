import os
import re
import imaplib
import email
from email.header import decode_header
import json
import logging
from datetime import datetime

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s'
)

CONFIG_FILE = "email_config.json"

def decode_mime_words(s):
    if not s:
        return ""
    decoded_fragments = decode_header(s)
    result = []
    for fragment, encoding in decoded_fragments:
        if isinstance(fragment, bytes):
            try:
                result.append(fragment.decode(encoding or 'utf-8', errors='replace'))
            except Exception:
                result.append(fragment.decode('latin-1', errors='replace'))
        else:
            result.append(str(fragment))
    return "".join(result)

def extract_body_from_email(msg):
    body = ""
    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            cdispo = str(part.get('Content-Disposition'))
            if ctype in ['text/plain', 'text/html', 'message/delivery-status', 'text/rfc822-headers'] and 'attachment' not in cdispo:
                try:
                    payload = part.get_payload(decode=True)
                    if payload:
                        body += payload.decode('utf-8', errors='replace') + "\n"
                except Exception:
                    pass
    else:
        payload = msg.get_payload(decode=True)
        if payload:
            body = payload.decode('utf-8', errors='replace')
    return body

def parse_bounce_reason(body_text, subject):
    """Identifies the root cause and recipient of the bounce."""
    body_lower = body_text.lower()
    
    # Extract recipient email from bounce notice
    # Patterns like: "failed permanently to: user@domain.com" or "The following address(es) failed: user@domain.com" or "to: user@domain.com"
    email_matches = re.findall(r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+', body_text)
    
    # Filter out Google internal / daemon / sender addresses
    target_recipients = []
    for e in email_matches:
        el = e.lower()
        if not any(x in el for x in ['mailer-daemon', 'googlemail.com', 'google.com', 'vishwakarma', 'bounce', 'postmaster', 'rfc822', 'notifications@']):
            target_recipients.append(e)
            
    recipient = target_recipients[0] if target_recipients else "Unknown Address"

    category = "General Delivery Failure"
    reason = "Message undelivered."

    if "550 5.1.1" in body_text or "does not exist" in body_lower or "user unknown" in body_lower or "no such user" in body_lower or "address not found" in body_lower or "recipient not found" in body_lower or "550-5.1.1" in body_text or "invalid mailbox" in body_lower or "user not found" in body_lower:
        category = "Mailbox Non-Existent (Inactive/Resigned Employee)"
        reason = "The email account does not exist on the company server. The employee or recruiter likely left the organization, or the alias was discontinued."
    elif "domain not found" in body_lower or "dns" in body_lower or "host not found" in body_lower or "550 5.1.2" in body_lower or "554 5.4.4" in body_lower or "name or service not known" in body_lower:
        category = "Domain Expired / No MX Records"
        reason = "The company domain has expired, changed names, or no longer has active mail exchanger (MX) records configured."
    elif "blocked" in body_lower or "spam" in body_lower or "policy" in body_lower or "rejected" in body_lower or "550 5.7.1" in body_lower or "550 5.7.26" in body_lower or "dmarc" in body_lower:
        category = "Security Firewall / Anti-Spam Policy"
        reason = "The recipient company's corporate gateway rejected the incoming email due to internal security/DMARC policy filters."
    elif "quota" in body_lower or "mailbox full" in body_lower or "exceeded" in body_lower or "552 5.2.2" in body_lower or "storage" in body_lower:
        category = "Mailbox Storage Full"
        reason = "The recipient's mailbox is completely full and cannot receive any new messages."
    elif "relay" in body_lower or "access denied" in body_lower:
        category = "Relay Access Denied"
        reason = "The recipient server rejected relay access for foreign domains."

    # Extract diagnostic snippet
    diag_match = re.search(r'(?:Diagnostic-Code|Remote-MTA|status|error:)\s*[:;]?\s*([^\n\r]+)', body_text, re.I)
    diag_snippet = diag_match.group(1).strip() if diag_match else ""

    return {
        "recipient": recipient,
        "category": category,
        "reason": reason,
        "diagnostic_snippet": diag_snippet[:150]
    }

def main():
    with open(CONFIG_FILE, "r") as f:
        cfg = json.load(f)

    user_email = cfg["sender_email"]
    app_pwd = cfg["app_password"]

    logging.info(f"Connecting to IMAP inbox for {user_email}...")
    mail = imaplib.IMAP4_SSL("imap.gmail.com")
    mail.login(user_email, app_pwd)
    mail.select("INBOX")

    # Search for Mailer-Daemon bounce notices
    logging.info("Searching for bounce notices from Mailer-Daemon...")
    res, data = mail.search(None, '(FROM "mailer-daemon")')
    ids = data[0].split() if data and data[0] else []
    
    # Also search for subject "Delivery Status Notification"
    res2, data2 = mail.search(None, '(SUBJECT "Delivery Status Notification")')
    ids2 = data2[0].split() if data2 and data2[0] else []
    
    all_bounce_ids = list(set(ids + ids2))
    logging.info(f"Found {len(all_bounce_ids)} total bounce messages in inbox.")

    # Sort by ID and take recent ones (e.g. up to 50)
    all_bounce_ids.sort(key=lambda x: int(x))
    recent_bounce_ids = all_bounce_ids[-50:] if len(all_bounce_ids) > 50 else all_bounce_ids

    bounces = []
    seen_recipients = set()

    for msg_id in reversed(recent_bounce_ids):
        res, msg_data = mail.fetch(msg_id, "(RFC822)")
        if res != "OK" or not msg_data or not msg_data[0]:
            continue

        raw_email = msg_data[0][1]
        msg = email.message_from_bytes(raw_email)

        sender = decode_mime_words(msg.get("From", ""))
        subject = decode_mime_words(msg.get("Subject", ""))
        date_str = decode_mime_words(msg.get("Date", ""))
        body = extract_body_from_email(msg)

        info = parse_bounce_reason(body, subject)
        recip = info["recipient"].lower()
        if recip in seen_recipients:
            continue
        seen_recipients.add(recip)

        info["date"] = date_str
        info["subject"] = subject
        bounces.append(info)

    # Search for potential positive replies from recruiters
    logging.info("Checking for any incoming recruiter replies...")
    res_all, data_all = mail.search(None, 'ALL')
    all_ids = data_all[0].split() if data_all and data_all[0] else []
    recent_all = all_ids[-30:] if len(all_ids) > 30 else all_ids

    replies = []
    for msg_id in reversed(recent_all):
        if msg_id in all_bounce_ids:
            continue
        res, msg_data = mail.fetch(msg_id, "(RFC822)")
        if res != "OK" or not msg_data or not msg_data[0]:
            continue

        raw_email = msg_data[0][1]
        msg = email.message_from_bytes(raw_email)
        sender = decode_mime_words(msg.get("From", ""))
        subject = decode_mime_words(msg.get("Subject", ""))
        date_str = decode_mime_words(msg.get("Date", ""))
        
        # Skip google / notification emails
        if any(x in sender.lower() for x in ['google.com', 'googlecommunityteam', 'security', 'no-reply', 'noreply']):
            continue

        body = extract_body_from_email(msg)
        replies.append({
            "from": sender,
            "subject": subject,
            "date": date_str,
            "preview": re.sub(r'\s+', ' ', body)[:200]
        })

    mail.logout()

    # Save to report
    out = {
        "total_bounces_analyzed": len(bounces),
        "bounces": bounces,
        "recruiter_replies": replies
    }
    with open("bounce_diagnostics.json", "w", encoding="utf-8") as f:
        json.dump(out, f, indent=2)

    print("\n" + "=" * 80)
    print("📬 GMAIL INBOX & BOUNCE DIAGNOSTICS REPORT")
    print("=" * 80)
    print(f"Total Bounced Addresses Analyzed: {len(bounces)}")
    
    # Category tally
    categories = {}
    for b in bounces:
        cat = b["category"]
        categories[cat] = categories.get(cat, 0) + 1
    
    print("\n📊 BOUNCE REASONS SUMMARY:")
    for cat, count in categories.items():
        print(f"  • {cat}: {count} emails")

    print("\n" + "-" * 80)
    print("🔍 LIST OF BOUNCED EMAIL ADDRESSES & SPECIFIC ROOT CAUSES:")
    print("-" * 80)
    for idx, b in enumerate(bounces, 1):
        print(f"[{idx:2d}] {b['recipient']}")
        print(f"     Category: {b['category']}")
        print(f"     Why:      {b['reason']}")
        if b['diagnostic_snippet']:
            print(f"     Details:  {b['diagnostic_snippet']}")
        print()

    if replies:
        print("\n" + "=" * 80)
        print(f"📩 RECENT NON-BOUNCE INBOX EMAILS / RECRUITER RESPONSES ({len(replies)})")
        print("=" * 80)
        for idx, r in enumerate(replies, 1):
            print(f"[{idx}] From:    {r['from']}")
            print(f"    Subject: {r['subject']}")
            print(f"    Date:    {r['date']}")
            print(f"    Preview: {r['preview']}...\n")

if __name__ == "__main__":
    main()
