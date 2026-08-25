import json
import logging
import os
import random
import time
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from verified_safe_dispatcher import send_verified_application

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('batch_verified_campaign.log'),
        logging.StreamHandler()
    ]
)

STATE_FILE = "campaign_verified_master_state.json"
MASTER_JSON = "Master_100_Percent_Verified_Companies.json"
MASTER_EXCEL = "Master_100_Percent_Verified_Companies.xlsx"
BATCH_SIZE = 15

def load_state():
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, 'r') as f:
                return json.load(f)
        except Exception:
            pass
    return {"sent_indices": [], "total_sent": 0, "last_updated": ""}

def save_state(state):
    with open(STATE_FILE, 'w') as f:
        json.dump(state, f, indent=2)

def run_verified_batch(batch_limit=BATCH_SIZE):
    state = load_state()
    sent_indices = set(state.get("sent_indices", []))
    
    if not os.path.exists(MASTER_JSON):
        logging.error(f"File {MASTER_JSON} not found!")
        return
        
    with open(MASTER_JSON, 'r') as f:
        companies = json.load(f)
        
    pending = [c for i, c in enumerate(companies, 1) if i not in sent_indices]
    
    logging.info(f"=== STARTING 100% VERIFIED ZERO-BOUNCE CAMPAIGN BATCH (Size: {batch_limit}) ===")
    logging.info(f"Total Sent So Far: {len(sent_indices)} / {len(companies)} | Pending: {len(pending)}")
    
    if not pending:
        logging.info("🎉 All verified companies in master list have been contacted! No pending emails.")
        return
        
    batch_to_send = pending[:batch_limit]
    
    wb = openpyxl.load_workbook(MASTER_EXCEL) if os.path.exists(MASTER_EXCEL) else None
    ws = wb.active if wb else None
    
    sent_count = 0
    
    for c in batch_to_send:
        # Find index in full master list
        idx = companies.index(c) + 1
        comp_name = c["Company Name"]
        email_addr = c["Verified Published Email"]
        track = c.get("Sector & Track", "Python Backend & Data Engineering")
        
        logging.info(f"[{idx}/{len(companies)}] Sending verified application to {comp_name} ({email_addr})...")
        
        success, reason = send_verified_application(
            recipient_email=email_addr,
            company_name=comp_name,
            job_title=f"Python Backend / Software Developer Trainee",
            custom_pitch="",
            excel_path=MASTER_EXCEL,
            row_idx=idx + 1,
            col_idx=12
        )
        
        if success:
            sent_indices.add(idx)
            sent_count += 1
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M")
            
            # Update Excel
            if ws:
                green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
                green_font = Font(color="155724", bold=True)
                cell = ws.cell(row=idx + 1, column=12, value=f"Sent ({timestamp})")
                cell.fill = green_fill
                cell.font = green_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                wb.save(MASTER_EXCEL)
                
            state["sent_indices"] = list(sent_indices)
            state["total_sent"] = len(sent_indices)
            state["last_updated"] = timestamp
            save_state(state)
            
            # Natural anti-spam jitter delay (15-25 seconds)
            sleep_time = random.uniform(15.0, 24.0)
            logging.info(f"  ✅ Sent successfully! Logged to Excel row {idx + 1}")
            logging.info(f"  Sleeping {sleep_time:.1f}s...\n")
            time.sleep(sleep_time)
        else:
            logging.error(f"  ❌ Skipped sending to {email_addr}: {reason}")
            
    logging.info(f"=== BATCH COMPLETE: {sent_count}/{len(batch_to_send)} Applications Dispatched ===")

if __name__ == '__main__':
    run_verified_batch()
