import asyncio
import json
import logging
import os
import random
import re
import time
from datetime import datetime
from playwright.async_api import async_playwright
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('linkedin_auto_apply.log'),
        logging.StreamHandler()
    ]
)

AUTH_STATE_FILE = "linkedin_auth_state.json"
USER_DATA_DIR = "linkedin_browser_session"
JOBS_JSON = "outputs/json_datasets/LinkedIn_Freshers_Ahmedabad_Remote_Jobs.json"
EXCEL_FILE = "outputs/excel_directories/LinkedIn_Freshers_Ahmedabad_Remote_Jobs.xlsx"
APPLIED_STATE_FILE = "outputs/reports_and_states/linkedin_applied_state.json"

RESUMES_DIR = "outputs/resumes"

CANDIDATE = {
    "name": "Full Stack / Python Developer",
    "phone": "9876543210",
    "country_code": "+91",
    "email": "your_email@example.com",
    "city": "Ahmedabad",
    "state": "Gujarat",
    "pincode": "382421",
    "location": "Ahmedabad, Gujarat, India",
    "education": "B.Tech in Computer Science & Engineering",
    "degree": "Bachelor's Degree",
    "university": "Rai University, Ahmedabad",
    "cgpa": "7.42",
    "percentage": "74.2",
    "grad_year": "2027",
    "experience_years": "1",
    "fresher_exp": "0",
    "notice_period_days": "0",
    "notice_period_text": "Immediate",
    "current_ctc": "0",
    "expected_ctc": "350000",
    "expected_ctc_lpa": "3.5",
    "github": "https://github.com/your-github-profile",
    "linkedin": "https://www.linkedin.com/in/your-profile/",
    "resumes": {
        "python": "Developer_Python_Backend_Resume.pdf",
        "data": "Developer_Data_Analyst_Resume.pdf",
        "ai": "Developer_AI_ML_Resume.pdf",
        "devops": "Developer_DevOps_Cloud_Resume.pdf"
    },
    "default_resume": "Developer_Python_Backend_Resume.pdf"
}

def load_applied_state():
    if os.path.exists(APPLIED_STATE_FILE):
        try:
            with open(APPLIED_STATE_FILE, 'r') as f:
                return json.load(f)
        except Exception:
            pass
    return {"applied_indices": [], "total_applied": 0, "external_count": 0, "last_updated": ""}

def save_applied_state(state):
    os.makedirs(os.path.dirname(APPLIED_STATE_FILE), exist_ok=True)
    with open(APPLIED_STATE_FILE, 'w') as f:
        json.dump(state, f, indent=2)

def resolve_resume_path(target_resume_name):
    # Search in outputs/resumes or root
    p1 = os.path.abspath(os.path.join(RESUMES_DIR, target_resume_name))
    if os.path.exists(p1):
        return p1
    p2 = os.path.abspath(target_resume_name)
    if os.path.exists(p2):
        return p2
    # fallback to python backend resume
    fallback = os.path.abspath(os.path.join(RESUMES_DIR, CANDIDATE["default_resume"]))
    return fallback if os.path.exists(fallback) else None

async def answer_recruiter_questions(page, target_resume_name):
    """
    Intelligently answers all recruiter questions, uploads the exact matched resume,
    fills dropdowns, numeric fields, radios, and textareas.
    """
    try:
        # 1. ATTACH / SELECT ATS RESUME
        file_inputs = page.locator('input[type="file"]')
        if await file_inputs.count() > 0:
            resume_path = resolve_resume_path(target_resume_name)
            if resume_path and os.path.exists(resume_path):
                try:
                    await file_inputs.first.set_input_files(resume_path)
                    logging.info(f"    📄 Attached Exact Tailored Resume: {os.path.basename(resume_path)}")
                except Exception as e:
                    logging.warning(f"    ⚠️ Resume attach notice: {e}")

        # 2. FILL PHONE NUMBERS
        phone_inputs = page.locator('input[id*="phoneNumber"], input[name*="phoneNumber"], input[type="tel"]')
        count_p = await phone_inputs.count()
        for idx in range(count_p):
            inp = phone_inputs.nth(idx)
            val = await inp.input_value()
            if not val or len(val.strip()) < 5:
                await inp.fill(CANDIDATE["phone"])

        # 3. TEXT & NUMERIC INPUTS & TEXTAREAS
        all_text_inputs = page.locator('input[type="text"], input[type="number"], textarea')
        count_t = await all_text_inputs.count()
        for idx in range(count_t):
            inp = all_text_inputs.nth(idx)
            val = await inp.input_value()
            if val and len(val.strip()) > 0:
                continue  # already filled
                
            # Get surrounding label / question text
            q_text = await inp.evaluate("""el => {
                let text = el.getAttribute('aria-label') || el.name || el.id || el.placeholder || '';
                let label = el.closest('label') || document.querySelector(`label[for="${el.id}"]`);
                if (label) text += ' ' + label.innerText;
                let parentBlock = el.closest('.fb-dash-form-element, .jobs-easy-apply-form-section__grouping');
                if (parentBlock) text += ' ' + parentBlock.innerText;
                return text.toLowerCase();
            }""")

            # Answering heuristics based on question keywords:
            if any(k in q_text for k in ['gpa', 'cgpa', 'percentage', 'marks', 'score']):
                if 'cgpa' in q_text or 'gpa' in q_text:
                    await inp.fill(CANDIDATE["cgpa"])
                else:
                    await inp.fill(CANDIDATE["percentage"])
            elif any(k in q_text for k in ['notice', 'joining', 'join in', 'how soon', 'days']):
                if 'day' in q_text:
                    await inp.fill(CANDIDATE["notice_period_days"])
                else:
                    await inp.fill(CANDIDATE["notice_period_text"])
            elif any(k in q_text for k in ['current ctc', 'current salary', 'present ctc', 'present salary']):
                await inp.fill(CANDIDATE["current_ctc"])
            elif any(k in q_text for k in ['expected ctc', 'expected salary', 'desired salary', 'salary expectation', 'compensation']):
                if 'lakh' in q_text or 'lpa' in q_text:
                    await inp.fill(CANDIDATE["expected_ctc_lpa"])
                else:
                    await inp.fill(CANDIDATE["expected_ctc"])
            elif any(k in q_text for k in ['experience', 'years of', 'how many years', 'total experience']):
                # If specific technology mentioned, provide 1 year of project experience
                await inp.fill(CANDIDATE["experience_years"])
            elif any(k in q_text for k in ['city', 'current location', 'residence']):
                await inp.fill(CANDIDATE["city"])
            elif any(k in q_text for k in ['state', 'province']):
                await inp.fill(CANDIDATE["state"])
            elif any(k in q_text for k in ['postal', 'zip', 'pincode', 'pin code']):
                await inp.fill(CANDIDATE["pincode"])
            elif any(k in q_text for k in ['github', 'portfolio', 'project url', 'repo']):
                await inp.fill(CANDIDATE["github"])
            elif any(k in q_text for k in ['linkedin', 'profile url']):
                await inp.fill(CANDIDATE["linkedin"])
            elif any(k in q_text for k in ['university', 'college', 'institute', 'school']):
                await inp.fill(CANDIDATE["university"])
            elif any(k in q_text for k in ['degree', 'qualification', 'major', 'discipline']):
                await inp.fill(CANDIDATE["education"])
            elif any(k in q_text for k in ['graduation year', 'passing year', 'year of graduation']):
                await inp.fill(CANDIDATE["grad_year"])
            else:
                # Default safe answer for unknown numeric fields
                inp_type = await inp.evaluate("el => el.type || ''")
                if inp_type == "number":
                    await inp.fill("1")
                else:
                    await inp.fill("Yes")

        # 4. DROPDOWNS & SELECT ELEMENTS
        selects = page.locator('select')
        count_s = await selects.count()
        for idx in range(count_s):
            sel = selects.nth(idx)
            q_text = await sel.evaluate("""el => {
                let text = el.getAttribute('aria-label') || el.name || el.id || '';
                let label = el.closest('label') || document.querySelector(`label[for="${el.id}"]`);
                if (label) text += ' ' + label.innerText;
                let parentBlock = el.closest('.fb-dash-form-element, .jobs-easy-apply-form-section__grouping');
                if (parentBlock) text += ' ' + parentBlock.innerText;
                return text.toLowerCase();
            }""")
            
            options = await sel.locator('option').all_inner_texts()
            options_clean = [o.strip().lower() for o in options if o.strip()]
            
            if any(k in q_text for k in ['english', 'proficiency', 'language']):
                for opt in ['fluent', 'professional', 'native', 'advanced', 'conversational']:
                    match = next((o for o in options if opt in o.lower()), None)
                    if match:
                        await sel.select_option(label=match)
                        break
            elif any(k in q_text for k in ['sponsorship', 'visa']):
                match = next((o for o in options if 'no' in o.lower()), None)
                if match:
                    await sel.select_option(label=match)
            elif any(k in q_text for k in ['authorized', 'work permit', 'legally authorized', 'commute', 'relocate', 'notice', 'immediate', 'degree']):
                for opt in ['yes', 'immediate', "bachelor", "b.tech", "graduate"]:
                    match = next((o for o in options if opt in o.lower()), None)
                    if match:
                        await sel.select_option(label=match)
                        break
            else:
                # Select first valid positive option
                if len(options) > 1:
                    await sel.select_option(index=1)

        # 5. RADIO BUTTONS
        fieldsets = page.locator('fieldset')
        count_fs = await fieldsets.count()
        for idx in range(count_fs):
            fs = fieldsets.nth(idx)
            fs_text = (await fs.inner_text()).lower()
            radios = fs.locator('input[type="radio"]')
            r_count = await radios.count()
            if r_count > 0:
                if any(k in fs_text for k in ['sponsor', 'visa required', 'require sponsorship', 'need sponsorship']):
                    # Check "No"
                    no_radio = fs.locator('label:has-text("No"), input[value*="No"], input[value*="no"]').first
                    if await no_radio.count() > 0:
                        await no_radio.click(force=True)
                else:
                    # Check "Yes"
                    yes_radio = fs.locator('label:has-text("Yes"), input[value*="Yes"], input[value*="yes"]').first
                    if await yes_radio.count() > 0:
                        await yes_radio.click(force=True)
                    else:
                        await radios.first.check(force=True)

        # 6. CHECKBOXES (Consent / Terms)
        checkboxes = page.locator('input[type="checkbox"]')
        count_cb = await checkboxes.count()
        for idx in range(count_cb):
            cb = checkboxes.nth(idx)
            is_checked = await cb.is_checked()
            if not is_checked:
                try:
                    await cb.check(force=True)
                except Exception:
                    pass

    except Exception as e:
        logging.warning(f"    ⚠️ Exception during question answering: {e}")

async def apply_to_job(page, job_url, target_resume_name):
    logging.info(f"🌐 Navigating to job: {job_url}...")
    try:
        await page.goto(job_url, wait_until="domcontentloaded", timeout=18000)
        await page.wait_for_timeout(1500)
    except Exception as e:
        return False, f"Navigation Timeout: {e}"

    # Check for Easy Apply button
    easy_apply_locator = page.locator('button.jobs-apply-button, button:has-text("Easy Apply"), button[aria-label*="Easy Apply"]').first
    if await easy_apply_locator.count() == 0:
        applied_locator = page.locator('.jobs-s-apply__application-link, .artdeco-inline-feedback--success, span:has-text("Applied")')
        if await applied_locator.count() > 0:
            return True, "Already Applied on LinkedIn"
        return False, "External Portal Application (Not Easy Apply)"

    btn_text = await easy_apply_locator.inner_text()
    if "easy apply" not in btn_text.lower():
        return False, "External Portal Application"

    logging.info("  ⚡ Easy Apply button detected! Clicking to open modal...")
    try:
        await easy_apply_locator.click(force=True, timeout=5000)
    except Exception:
        await page.evaluate("() => { const b = document.querySelector('button.jobs-apply-button'); if(b) b.click(); }")
        
    await page.wait_for_timeout(1500)

    # Step through multi-page modal (up to 8 steps)
    for step in range(1, 9):
        # Intelligently answer all recruiter questions and attach exact resume
        await answer_recruiter_questions(page, target_resume_name)
        
        # Check for Submit button
        submit_btn = page.locator('button[aria-label="Submit application"], button:has-text("Submit application")').first
        if await submit_btn.count() > 0:
            logging.info("  🚀 Final Submit button found! Submitting application...")
            await submit_btn.click(force=True)
            await page.wait_for_timeout(2500)
            
            # Dismiss confirmation modal
            dismiss_btn = page.locator('button[aria-label="Dismiss"], button:has-text("Done")').first
            if await dismiss_btn.count() > 0:
                await dismiss_btn.click(force=True)
            return True, "Submitted via LinkedIn Easy Apply"

        # Check for Review button
        review_btn = page.locator('button[aria-label="Review your application"], button:has-text("Review")').first
        if await review_btn.count() > 0:
            logging.info("  🔍 Reviewing application details...")
            await review_btn.click(force=True)
            await page.wait_for_timeout(1200)
            continue

        # Check for Next button
        next_btn = page.locator('button[aria-label="Continue to next step"], button:has-text("Next")').first
        if await next_btn.count() > 0:
            logging.info(f"  ➡️ Advancing step {step} -> Next...")
            await next_btn.click(force=True)
            await page.wait_for_timeout(1200)
        else:
            # Re-check for Submit button after small wait
            await page.wait_for_timeout(800)
            submit_btn = page.locator('button[aria-label="Submit application"], button:has-text("Submit application")').first
            if await submit_btn.count() > 0:
                await submit_btn.click(force=True)
                await page.wait_for_timeout(2000)
                return True, "Submitted via LinkedIn Easy Apply"
            break

    # If form has mandatory unfillable custom question, safely dismiss
    cancel_btn = page.locator('button[aria-label="Dismiss"], button.artdeco-modal__dismiss').first
    if await cancel_btn.count() > 0:
        await cancel_btn.click(force=True)
        await page.wait_for_timeout(800)
        discard_btn = page.locator('button[data-control-name="discard_application_confirm_btn"], button:has-text("Discard")').first
        if await discard_btn.count() > 0:
            await discard_btn.click(force=True)

    return False, "Easy Apply Required Complex Unfillable Form"

async def run_linkedin_auto_apply(batch_limit=15):
    state = load_applied_state()
    applied_indices = set(state.get("applied_indices", []))

    if not os.path.exists(JOBS_JSON):
        logging.error(f"Jobs file {JOBS_JSON} not found!")
        return

    with open(JOBS_JSON, 'r') as f:
        jobs = json.load(f)

    logging.info(f"=== STARTING INTELLIGENT LINKEDIN AUTO-APPLY BOT (Batch Size: {batch_limit}) ===")
    logging.info(f"Total Jobs: {len(jobs)} | Previously Applied: {len(applied_indices)}")

    wb = openpyxl.load_workbook(EXCEL_FILE) if os.path.exists(EXCEL_FILE) else None
    ws = wb.active if wb else None

    async with async_playwright() as p:
        browser_context = await p.chromium.launch_persistent_context(
            user_data_dir=USER_DATA_DIR,
            headless=False,
            args=["--no-sandbox", "--disable-blink-features=AutomationControlled"],
            viewport={"width": 1280, "height": 800}
        )
        
        page = browser_context.pages[0] if browser_context.pages else await browser_context.new_page()
        
        await page.goto("https://www.linkedin.com/feed", wait_until="domcontentloaded", timeout=20000)
        await page.wait_for_timeout(2000)
        
        if "login" in page.url:
            logging.error("❌ LinkedIn session expired! Run 'python3 linkedin_login_helper.py' to re-authenticate.")
            await browser_context.close()
            return

        applied_in_batch = 0
        
        for idx, job in enumerate(jobs, 1):
            if idx in applied_indices:
                continue
            if applied_in_batch >= batch_limit:
                break

            title = job["Role / Job Title"]
            comp = job["Hiring Company"]
            url = job["Direct 1-Click LinkedIn Apply Link"]
            resume = job.get("Target ATS Resume Attached", CANDIDATE["default_resume"])

            logging.info(f"\n[{idx}/{len(jobs)}] Evaluating: {title} at {comp} (Target Resume: {resume})...")
            
            success, reason = await apply_to_job(page, url, resume)
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M")

            if success:
                applied_indices.add(idx)
                applied_in_batch += 1
                logging.info(f"  🎉 SUCCESS: {reason} for {comp} ({title})")
                
                if ws:
                    green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
                    green_font = Font(color="155724", bold=True)
                    cell = ws.cell(row=idx + 1, column=12, value=f"Applied via LinkedIn ({timestamp})")
                    cell.fill = green_fill
                    cell.font = green_font
                    wb.save(EXCEL_FILE)

                state["applied_indices"] = list(applied_indices)
                state["total_applied"] = len(applied_indices)
                state["last_updated"] = timestamp
                save_applied_state(state)

                sleep_s = random.uniform(20.0, 35.0)
                logging.info(f"  Sleeping {sleep_s:.1f}s to maintain safe browsing pattern...\n")
                await asyncio.sleep(sleep_s)
            else:
                logging.info(f"  ℹ️ Status: {reason}")
                if "External" in reason and ws:
                    ws.cell(row=idx + 1, column=12, value="External Company Portal")
                    wb.save(EXCEL_FILE)

        await browser_context.close()
        logging.info(f"\n=== BATCH COMPLETE: Successfully Applied to {applied_in_batch} Jobs in this Run ===")

if __name__ == "__main__":
    asyncio.run(run_linkedin_auto_apply())
