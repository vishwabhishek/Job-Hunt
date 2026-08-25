import os
import sys
import time
import json
import smtplib
import logging
from datetime import datetime

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("auto_resume_daemon.log", mode="a", encoding="utf-8")
    ]
)

CONFIG_FILE = "email_config.json"
RECOVERED_SCRIPT = "send_recovered_queue.py"

def test_smtp_quota():
    if not os.path.exists(CONFIG_FILE):
        return False
    with open(CONFIG_FILE) as f:
        cfg = json.load(f)

    sender = cfg["sender_email"]
    pwd = cfg["app_password"].replace(" ", "")

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=12) as server:
            server.login(sender, pwd)
            test_msg = f"Subject: Quota Reset Verification\nFrom: {sender}\nTo: {sender}\n\nTesting daily quota reset."
            server.sendmail(sender, sender, test_msg)
            logging.info("🎉 Google daily quota has RESET! Ready to send outbound campaign.")
            return True
    except Exception as e:
        err = str(e)
        if "550" in err or "Daily user sending limit" in err:
            logging.info("⏳ Gmail daily 500-email quota is still active. Waiting for rolling 24h reset...")
            return False
        else:
            logging.warning(f"SMTP Check: {err[:60]}")
            return False

def wait_and_auto_dispatch(check_interval_minutes=30):
    logging.info("================================================================")
    logging.info("🚀 AUTO-RESUME DAEMON STARTED (101 Recovered Companies Queued)")
    logging.info("☕ Running with 'awake' sleep inhibition active")
    logging.info(f"⏱️ Quota verification interval: Every {check_interval_minutes} minutes")
    logging.info("================================================================")

    while True:
        logging.info(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] Checking Gmail SMTP sending quota...")
        if test_smtp_quota():
            logging.info("🚀 Launching batch campaign for 101 recovered companies in chunks of 15...")
            os.system(f"python3 {RECOVERED_SCRIPT} 15")
            logging.info("🏁 Campaign dispatch complete!")
            break
        
        logging.info(f"Sleeping for {check_interval_minutes} minutes before next quota check...\n")
        time.sleep(check_interval_minutes * 60)

if __name__ == "__main__":
    interval = int(sys.argv[1]) if len(sys.argv) > 1 else 30
    wait_and_auto_dispatch(check_interval_minutes=interval)
