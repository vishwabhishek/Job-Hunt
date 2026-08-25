import os
import sys
import json
import time
import random
import socket
import smtplib
import logging
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

from email_templates import clean_company_name_for_email
from batch_campaign_runner_500 import generate_custom_email, update_excel_record

socket.setdefaulttimeout(15)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("recovered_outreach.log", mode="a", encoding="utf-8")
    ]
)

RECOVERED_JSON = "Recovered_Lagged_Companies.json"
CONFIG_FILE = "email_config.json"
EXCEL_FILE = "Ahmedabad_500_Tech_Companies.xlsx"
STATE_FILE = "recovered_state.json"

def run_recovered_dispatch(batch_size=15, max_batches=None):
    if not os.path.exists(RECOVERED_JSON) or not os.path.exists(CONFIG_FILE):
        logging.error("Required files not found.")
        return

    with open(CONFIG_FILE) as f:
        cfg = json.load(f)

    with open(RECOVERED_JSON) as f:
        companies = json.load(f)

    sender_email = cfg["sender_email"]
    app_password = cfg["app_password"].replace(" ", "")

    # Load State
    state = {"sent_indices": [], "total_sent": 0}
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE) as sf:
                state = json.load(sf)
        except Exception:
            pass

    sent_indices = set(state.get("sent_indices", []))
    remaining = [i for i, c in enumerate(companies) if i not in sent_indices]

    logging.info(f"Loaded Recovered Queue: {len(sent_indices)} already processed, {len(remaining)} remaining.")

    if not remaining:
        logging.info("All 101 recovered companies have already been processed!")
        return

    batches_run = 0
    batch_num = (len(sent_indices) // batch_size) + 1

    while remaining:
        if max_batches and batches_run >= max_batches:
            logging.info(f"Reached specified max batches limit ({max_batches}). Stopping.")
            break

        current_batch_indices = remaining[:batch_size]
        remaining = remaining[batch_size:]
        batches_run += 1

        logging.info("\n" + "=" * 70)
        logging.info(f"🚀 EXECUTING RECOVERED BATCH #{batch_num} ({len(current_batch_indices)} Targets)")
        logging.info("=" * 70)

        batch_success = 0

        for seq_idx, comp_idx in enumerate(current_batch_indices, 1):
            comp = companies[comp_idx]
            cname = comp["company_name"]
            track = comp["role_track"]
            email = comp["target_email"]

            logging.info(f"[{seq_idx}/{len(current_batch_indices)}] Dispatching to: {cname} ({track}) -> {email}...")

            subject, html_body, text_body, resume_pdf = generate_custom_email(cname, track)

            # Build MIME Message
            msg = MIMEMultipart("mixed")
            msg["From"] = f"Full Stack / Python Developer <{sender_email}>"
            msg["To"] = email
            msg["Subject"] = subject

            alt = MIMEMultipart("alternative")
            alt.attach(MIMEText(text_body, "plain", "utf-8"))
            alt.attach(MIMEText(html_body, "html", "utf-8"))
            msg.attach(alt)

            if resume_pdf and os.path.exists(resume_pdf):
                with open(resume_pdf, "rb") as f:
                    pdf_part = MIMEApplication(f.read(), _subtype="pdf")
                    pdf_part.add_header("Content-Disposition", f"attachment; filename={os.path.basename(resume_pdf)}")
                    msg.attach(pdf_part)

            try:
                with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=12) as server:
                    server.login(sender_email, app_password)
                    server.sendmail(sender_email, email, msg.as_string())

                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                logging.info(f"  ✅ Sent successfully to {cname} ({email}) with {resume_pdf}!")
                update_excel_record(cname, "Sent (Delivered)", now_str, resume_pdf)
                batch_success += 1
                sent_indices.add(comp_idx)
            except Exception as e:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                err_msg = str(e)
                if "550" in err_msg or "Daily user sending limit" in err_msg:
                    logging.warning(f"  ⏳ Gmail 500-quota ceiling reached on {cname}. Pausing dispatch.")
                    update_excel_record(cname, "Queued (Waiting for 24h Rollover)", now_str, resume_pdf)
                    # Don't mark sent_indices so it retries on next run
                    break
                else:
                    logging.error(f"  ❌ Send error on {cname}: {err_msg[:60]}")
                    update_excel_record(cname, f"Failed ({err_msg[:25]})", now_str, resume_pdf)
                    sent_indices.add(comp_idx)

            # Update State
            state["sent_indices"] = list(sent_indices)
            state["total_sent"] = state.get("total_sent", 0) + (1 if batch_success else 0)
            with open(STATE_FILE, "w") as sf:
                json.dump(state, sf, indent=2)

            if seq_idx < len(current_batch_indices):
                time.sleep(random.uniform(4.5, 7.5))

        logging.info(f"\n📊 BATCH #{batch_num} COMPLETE: {batch_success} Sent | Total Recovered Processed: {len(sent_indices)} / {len(companies)}")
        batch_num += 1

        if remaining and (not max_batches or batches_run < max_batches):
            logging.info("Pausing 10 seconds before next batch chunk...\n")
            time.sleep(10)

    print("\n" + "=" * 70)
    print(f"RECOVERED CAMPAIGN RUN COMPLETE!")
    print(f"Total Processed: {len(sent_indices)} / {len(companies)}")
    print(f"Excel Tracker Updated: {EXCEL_FILE}")
    print("=" * 70 + "\n")

if __name__ == "__main__":
    b_sz = int(sys.argv[1]) if len(sys.argv) > 1 else 15
    m_b = int(sys.argv[2]) if len(sys.argv) > 2 else None
    run_recovered_dispatch(batch_size=b_sz, max_batches=m_b)
