import subprocess
import time
import json
import logging

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('auto_paid_campaign.log'),
        logging.StreamHandler()
    ]
)

STATE_FILE = "campaign_paid_coding_state.json"
DATA_FILE = "Ahmedabad_Remote_Paid_Coding_Jobs.json"

with open(DATA_FILE, 'r') as f:
    total_jobs = len(json.load(f))

logging.info(f"🚀 Starting Auto-Batch Runner for {total_jobs} Paid Developer Roles...")

while True:
    try:
        with open(STATE_FILE, 'r') as f:
            state = json.load(f)
            sent = len(state.get("sent_indices", []))
    except Exception:
        sent = 0
        
    logging.info(f"📊 Current Progress: {sent} / {total_jobs} delivered.")
    
    if sent >= total_jobs:
        logging.info("🎉 100% COMPLETE! All paid developer roles have been processed.")
        break
        
    logging.info("▶️ Executing next batch of 15 under awake...")
    res = subprocess.run(["python3", "batch_campaign_runner_paid_coding.py"], capture_output=True, text=True)
    logging.info(f"Batch completed. Output tail:\n{res.stdout[-300:]}")
    
    time.sleep(5)

