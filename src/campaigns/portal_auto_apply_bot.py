import asyncio
import json
import logging
import os
import random
import re
import time
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill
from playwright.async_api import async_playwright

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('portal_auto_apply.log'),
        logging.StreamHandler()
    ]
)

USER_DATA_DIR = os.path.abspath("./portal_browser_session")
EXCEL_PATH = "Ahmedabad_Remote_Active_Coding_Internships_Jobs.xlsx"
DATA_FILE = "Ahmedabad_Remote_Paid_Coding_Jobs.json"
STATE_FILE = "portal_applied_state.json"

COVER_LETTER_TEMPLATE = """Dear Hiring Team,

I am writing to apply for this role. I am a final-year Computer Science Engineering student based in Ahmedabad with hands-on development experience in Python, Django REST Framework, database architecture (PostgreSQL/SQL), and data processing (Pandas, NumPy, Scikit-learn).

Key Highlights of My Experience:
• Backend & APIs: Developed modular RESTful APIs using Django REST Framework with token/session authentication, PostgreSQL relational schemas, and Docker containerization.
• Machine Learning & Data Processing: Built an NLP spam classifier using Scikit-Learn (TF-IDF vectorization) and deployed an interactive Streamlit UI for real-time model inference.
• Data Extraction & Systems: Engineered asynchronous Python scrapers and automated ETL ingestion pipelines with rate-limiting and data normalization.

I am an immediate joiner, passionate about writing clean, maintainable code, and eager to contribute to your engineering team from day one.

Best regards,
Full Stack / Python Developer
Phone: +91 9876543210 | Email: your_email@example.com
GitHub: https://github.com/your-github-profile | LinkedIn: https://www.linkedin.com/in/your-profile/"""

AVAILABILITY_ANSWER = "Yes, I am available to start immediately and can commit full-time / part-time as required."

def load_state():
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE, 'r') as f:
            return json.load(f)
    return {"applied_urls": [], "total_applied": 0, "last_updated": None}

def save_state(state):
    with open(STATE_FILE, 'w') as f:
        json.dump(state, f, indent=2)

async def apply_internshala(page, job_url):
    logging.info(f"Navigating to Internshala URL: {job_url}")
    await page.goto(job_url, wait_until='domcontentloaded', timeout=30000)
    await page.wait_for_timeout(2000)
    
    # Check if already applied
    page_text = await page.content()
    if "already applied" in page_text.lower():
        logging.info("  ℹ️ Already applied to this opening.")
        return "Already Applied"
        
    # Find Apply button
    apply_btn = page.locator("button:has-text('Apply now')").first
    if not await apply_btn.is_visible():
        apply_btn = page.locator("#apply_now_button").first
        
    if not await apply_btn.is_visible():
        # Check if expired or not active
        if "internship is no longer active" in page_text.lower():
            logging.warning("  ⚠️ Listing is no longer active.")
            return "Expired"
        logging.warning("  ⚠️ 'Apply now' button not found.")
        return "Button Not Found"
        
    await apply_btn.click()
    await page.wait_for_timeout(2000)
    
    # Check for cover letter / text area
    cover_letter_box = page.locator("textarea#cover_letter, textarea[name='cover_letter'], #cover_letter_holder textarea").first
    if await cover_letter_box.is_visible():
        current_val = await cover_letter_box.input_value()
        if not current_val or len(current_val) < 20:
            await cover_letter_box.fill(COVER_LETTER_TEMPLATE)
            logging.info("  ✍️ Filled customized cover letter.")
            
    # Check for additional question textareas
    textareas = await page.locator("textarea").all()
    for ta in textareas:
        if await ta.is_visible():
            val = await ta.input_value()
            if not val:
                await ta.fill(AVAILABILITY_ANSWER)
                logging.info("  ✍️ Filled question response.")
                
    # Check for radio buttons (e.g. Yes for availability)
    yes_radios = await page.locator("input[type='radio'][value='yes'], input[type='radio'][value='1']").all()
    for r in yes_radios:
        if await r.is_visible():
            try:
                await r.check()
            except:
                pass
                
    await page.wait_for_timeout(1000)
    
    # Submit application
    submit_btn = page.locator("input#submit, button#submit, input[value='Submit application'], button:has-text('Submit')").first
    if await submit_btn.is_visible():
        await submit_btn.click()
        await page.wait_for_timeout(3000)
        logging.info("  🎉 Successfully submitted application!")
        return "Applied"
        
    return "Submit Button Missing"

async def main():
    state = load_state()
    applied_urls = set(state.get("applied_urls", []))
    
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb['All Paid Developer Openings']
    
    with open(DATA_FILE, 'r') as f:
        jobs = json.load(f)
        
    pending_jobs = [j for j in jobs if j.get('apply_link') not in applied_urls and 'internshala.com' in j.get('apply_link', '')]
    
    logging.info(f"=== LAUNCHING PORTAL AUTO-APPLY ENGINE ===")
    logging.info(f"Total Jobs: {len(jobs)} | Already Applied: {len(applied_urls)} | Pending: {len(pending_jobs)}")
    
    if not pending_jobs:
        logging.info("🎉 All portal jobs are already applied to!")
        return
        
    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--no-sandbox", "--disable-blink-features=AutomationControlled"]
        )
        context = await browser.new_context(
            storage_state="portal_auth_state.json",
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
        )
        page = await context.new_page()
        
        success_count = 0
        for job in pending_jobs:
            idx = jobs.index(job) + 1
            url = job.get('apply_link')
            title = job.get('title')
            comp = job.get('company_name')
            
            logging.info(f"\n[{idx}/{len(jobs)}] Processing: '{title}' at {comp}...")
            
            try:
                res_status = await apply_internshala(page, url)
                applied_urls.add(url)
                state["applied_urls"] = list(applied_urls)
                state["total_applied"] = len(applied_urls)
                state["last_updated"] = datetime.now().strftime("%Y-%m-%d %H:%M")
                save_state(state)
                
                # Update Excel
                row_idx = idx + 1
                cell = ws.cell(row=row_idx, column=12, value=f"Portal: {res_status} ({datetime.now().strftime('%d %b %H:%M')})")
                if res_status in ["Applied", "Already Applied"]:
                    cell.fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
                    cell.font = Font(color="155724", bold=True)
                    success_count += 1
                wb.save(EXCEL_PATH)
                
                # Human delay
                delay = random.uniform(8, 16)
                logging.info(f"  Sleeping {delay:.1f}s before next application...")
                await asyncio.sleep(delay)
                
            except Exception as e:
                logging.error(f"  ❌ Error applying to {url}: {e}")
                
        await context.close()
        logging.info(f"=== COMPLETED: {success_count} Applications Processed on Portal ===")

if __name__ == "__main__":
    asyncio.run(main())
