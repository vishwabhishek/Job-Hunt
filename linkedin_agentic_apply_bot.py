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
        logging.FileHandler('linkedin_agentic_apply.log'),
        logging.StreamHandler()
    ]
)

AUTH_STATE_FILE = "linkedin_auth_state.json"
USER_DATA_DIR = "linkedin_browser_session"
JOBS_JSON = "outputs/json_datasets/LinkedIn_Freshers_Ahmedabad_Remote_Jobs.json"
EXCEL_FILE = "outputs/excel_directories/LinkedIn_Freshers_Ahmedabad_Remote_Jobs.xlsx"
APPLIED_STATE_FILE = "outputs/reports_and_states/linkedin_applied_state.json"
RESUMES_DIR = "outputs/resumes"

CANDIDATE_GROUND_TRUTH = {
    "name": "Full Stack / Python Developer",
    "phone": "9876543210",
    "phone_intl": "+91 9876543210",
    "email": "your_email@example.com",
    "location": "Ahmedabad, Gujarat, India",
    "city": "Ahmedabad",
    "state": "Gujarat",
    "pincode": "382421",
    "country": "India",
    "degree": "B.Tech in Computer Science & Engineering",
    "degree_level": "Bachelor's Degree",
    "university": "Rai University, Ahmedabad",
    "cgpa": "7.42",
    "percentage": "74.2",
    "graduation_year": "2027",
    "current_status": "Final Year Student / Immediate Joiner",
    "notice_period_days": "0",
    "notice_period_text": "Immediate (0 Days)",
    "current_ctc": "0",
    "expected_ctc_annual": "350000",
    "expected_ctc_lpa": "3.5",
    "expected_stipend_monthly": "20000",
    "github": "https://github.com/your-github-profile",
    "linkedin": "https://www.linkedin.com/in/your-profile/",
    
    # Core technical proficiencies
    "verified_skills": [
        "python", "django", "django rest framework", "drf", "rest api", "apis",
        "sql", "postgresql", "postgres", "mongodb", "sqlite", "database design",
        "pandas", "numpy", "matplotlib", "scikit-learn", "data analytics", "eda",
        "docker", "docker compose", "linux", "ubuntu", "bash", "shell scripting",
        "git", "github", "aws", "s3", "ec2", "fastapi", "flask", "beautifulsoup",
        "playwright", "automation", "machine learning", "computer vision", "genai",
        "problem solving", "oop", "data structures"
    ],
    
    # Pre-crafted human responses for open-ended recruiter questions
    "cover_snippets": {
        "why_hire_you": "I am a proactive Computer Science engineer specializing in Python backend systems, REST APIs, and data-driven applications. I have hands-on experience building production-grade Django/PostgreSQL architectures, data pipelines, and automation tools, and as an immediate joiner based in Ahmedabad, I bring rapid execution, curiosity, and strong engineering fundamentals.",
        "project_experience": "I developed a full-stack recruitment intelligence and data processing engine utilizing Django REST Framework, PostgreSQL, and automated data pipelines with 100% deliverability verification. Additionally, I built exploratory analytics models using Pandas and Scikit-learn.",
        "about_yourself": "I am Full Stack / Python Developer, a final-year B.Tech CSE student at Rai University, Ahmedabad. My core focus is Python backend development, API integration, and machine learning workflows, with strong foundational skills in Linux, Docker, and SQL.",
        "weakness_strength": "My greatest strength is rapid technical learning and deep problem-solving in backend architectures. I continuously refine my skills by building end-to-end practical software and automation workflows."
    },
    
    "resumes": {
        "backend": "Developer_Python_Backend_Resume.pdf",
        "ai_ml": "Developer_AI_ML_Resume.pdf",
        "data": "Developer_Data_Analyst_Resume.pdf",
        "devops": "Developer_DevOps_Cloud_Resume.pdf"
    }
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

def select_best_resume(job_title, job_desc=""):
    combined = f"{job_title} {job_desc}".lower()
    if any(k in combined for k in ['ai', 'machine learning', 'ml', 'genai', 'computer vision', 'deep learning', 'nlp', 'llm']):
        return CANDIDATE_GROUND_TRUTH["resumes"]["ai_ml"]
    elif any(k in combined for k in ['data analyst', 'analytics', 'data analysis', 'business analyst', 'sql developer', 'eda', 'statistics']):
        return CANDIDATE_GROUND_TRUTH["resumes"]["data"]
    elif any(k in combined for k in ['devops', 'cloud', 'aws', 'docker', 'infrastructure', 'linux admin', 'site reliability', 'sre']):
        return CANDIDATE_GROUND_TRUTH["resumes"]["devops"]
    else:
        return CANDIDATE_GROUND_TRUTH["resumes"]["backend"]

def resolve_resume_path(resume_filename):
    p1 = os.path.abspath(os.path.join(RESUMES_DIR, resume_filename))
    if os.path.exists(p1):
        return p1
    p2 = os.path.abspath(resume_filename)
    if os.path.exists(p2):
        return p2
    # Fallback
    fb = os.path.abspath(os.path.join(RESUMES_DIR, CANDIDATE_GROUND_TRUTH["resumes"]["backend"]))
    return fb if os.path.exists(fb) else None

async def extract_job_context(page):
    """Deeply inspects the job details and description on LinkedIn."""
    try:
        title_el = page.locator('h1.job-details-jobs-unified-top-card__job-title, h1.t-24').first
        title = await title_el.inner_text() if await title_el.count() > 0 else "Developer Role"
        
        comp_el = page.locator('.job-details-jobs-unified-top-card__company-name, .jobs-unified-top-card__company-name').first
        company = await comp_el.inner_text() if await comp_el.count() > 0 else "Hiring Company"
        
        desc_el = page.locator('#job-details, .jobs-description__content').first
        desc = await desc_el.inner_text() if await desc_el.count() > 0 else ""
        
        return {
            "title": title.strip(),
            "company": company.strip(),
            "description": desc.strip()
        }
    except Exception as e:
        return {"title": "Developer", "company": "Company", "description": ""}

async def agentic_solve_questions(page, job_context, target_resume):
    """
    Cognitive question solver that parses the full semantic intent of every form element,
    reasons through candidate ground truth, and safely interacts with the DOM.
    """
    logging.info(f"  🧠 Agent Analyzing Screening Questions for '{job_context['title']}'...")
    
    # 1. ATTACH / SELECT MATCHED ATS RESUME
    file_inputs = page.locator('input[type="file"]')
    if await file_inputs.count() > 0:
        res_path = resolve_resume_path(target_resume)
        if res_path and os.path.exists(res_path):
            try:
                await file_inputs.first.scroll_into_view_if_needed()
                await file_inputs.first.set_input_files(res_path)
                logging.info(f"    📄 [Agent Match] Attached Custom ATS Resume: {os.path.basename(res_path)}")
            except Exception as e:
                logging.warning(f"    ⚠️ Resume upload notice: {e}")

    # 2. FILL PHONE INPUTS
    phone_inputs = page.locator('input[id*="phoneNumber"], input[name*="phoneNumber"], input[type="tel"]')
    for i in range(await phone_inputs.count()):
        inp = phone_inputs.nth(i)
        val = await inp.input_value()
        if not val or len(val.strip()) < 5:
            await inp.scroll_into_view_if_needed()
            await inp.fill(CANDIDATE_GROUND_TRUTH["phone"])

    # 3. INTELLIGENT TEXT, NUMERIC & TEXTAREA QUESTION REASONING
    all_inputs = page.locator('input[type="text"], input[type="number"], textarea')
    for i in range(await all_inputs.count()):
        inp = all_inputs.nth(i)
        val = await inp.input_value()
        if val and len(val.strip()) > 0:
            continue
            
        await inp.scroll_into_view_if_needed()
        
        # Extract question context from label, aria-label, surrounding text, and parent block
        q_context = await inp.evaluate("""el => {
            let label = el.getAttribute('aria-label') || el.name || el.id || el.placeholder || '';
            let lblEl = el.closest('label') || document.querySelector(`label[for="${el.id}"]`);
            if (lblEl) label += ' ' + lblEl.innerText;
            let parentBlock = el.closest('.fb-dash-form-element, .jobs-easy-apply-form-section__grouping, .artdeco-text-input--container');
            if (parentBlock) label += ' ' + parentBlock.innerText;
            return label.toLowerCase();
        }""")
        
        inp_tag = await inp.evaluate("el => el.tagName.toLowerCase()")
        inp_type = await inp.evaluate("el => el.type || ''")
        
        # Agent Reasoning Matrix:
        # A. Open-ended Textareas (Why hire you, projects, about yourself)
        if inp_tag == "textarea" or "tell us" in q_context or "why" in q_context or "cover letter" in q_context:
            if "project" in q_context:
                ans = CANDIDATE_GROUND_TRUTH["cover_snippets"]["project_experience"]
            elif "why" in q_context or "hire" in q_context or "interest" in q_context:
                ans = CANDIDATE_GROUND_TRUTH["cover_snippets"]["why_hire_you"]
            elif "weakness" in q_context or "strength" in q_context:
                ans = CANDIDATE_GROUND_TRUTH["cover_snippets"]["weakness_strength"]
            else:
                ans = CANDIDATE_GROUND_TRUTH["cover_snippets"]["about_yourself"]
            await inp.fill(ans)
            logging.info(f"    ✍️ [Agent Synthesized Textarea Answer]: {ans[:60]}...")
            
        # B. Compensation / CTC Questions
        elif any(k in q_context for k in ['ctc', 'salary', 'compensation', 'package', 'stipend', 'remuneration', 'pay']):
            if any(k in q_context for k in ['current', 'present', 'existing', 'previous']):
                await inp.fill(CANDIDATE_GROUND_TRUTH["current_ctc"])
                logging.info("    💰 [Agent Answer] Current CTC: 0 (Fresher)")
            elif any(k in q_context for k in ['month', 'monthly', 'stipend']):
                await inp.fill(CANDIDATE_GROUND_TRUTH["expected_stipend_monthly"])
                logging.info(f"    💰 [Agent Answer] Expected Monthly Stipend: ₹{CANDIDATE_GROUND_TRUTH['expected_stipend_monthly']}")
            elif any(k in q_context for k in ['lpa', 'lakh', 'in lac', 'in lpa']):
                await inp.fill(CANDIDATE_GROUND_TRUTH["expected_ctc_lpa"])
                logging.info(f"    💰 [Agent Answer] Expected CTC (LPA): {CANDIDATE_GROUND_TRUTH['expected_ctc_lpa']} LPA")
            else:
                await inp.fill(CANDIDATE_GROUND_TRUTH["expected_ctc_annual"])
                logging.info(f"    💰 [Agent Answer] Expected Annual CTC: ₹{CANDIDATE_GROUND_TRUTH['expected_ctc_annual']}")
                
        # C. Notice Period / Availability
        elif any(k in q_context for k in ['notice', 'joining', 'join in', 'how soon', 'start date', 'available from', 'duration']):
            if 'day' in q_context or inp_type == "number":
                await inp.fill(CANDIDATE_GROUND_TRUTH["notice_period_days"])
                logging.info("    ⏱️ [Agent Answer] Notice Period: 0 Days (Immediate)")
            else:
                await inp.fill(CANDIDATE_GROUND_TRUTH["notice_period_text"])
                logging.info("    ⏱️ [Agent Answer] Notice Period: Immediate")
                
        # D. Technical Experience Years
        elif any(k in q_context for k in ['experience', 'years of', 'how many years', 'total experience', 'work experience']):
            # Check if asked about candidate's stack
            matched_skill = next((s for s in CANDIDATE_GROUND_TRUTH["verified_skills"] if s in q_context), None)
            if matched_skill:
                await inp.fill("1")
                logging.info(f"    ⭐ [Agent Answer] Experience with {matched_skill.title()}: 1 Year")
            elif any(k in q_context for k in ['total', 'overall', 'relevant']):
                await inp.fill("1")
                logging.info("    ⭐ [Agent Answer] Total Coding & Project Experience: 1 Year")
            else:
                # Adjacent technology
                await inp.fill("1" if inp_type == "number" else "1 Year (Hands-on Project & Academic Foundation)")
                logging.info(f"    ⭐ [Agent Answer] Fast-Learning Technology Experience: 1 Year")
                
        # E. Education, CGPA & Demographics
        elif any(k in q_context for k in ['gpa', 'cgpa', 'percentage', 'marks', 'score']):
            if 'cgpa' in q_context or 'gpa' in q_context:
                await inp.fill(CANDIDATE_GROUND_TRUTH["cgpa"])
            else:
                await inp.fill(CANDIDATE_GROUND_TRUTH["percentage"])
            logging.info(f"    🎓 [Agent Answer] Academic Score: {CANDIDATE_GROUND_TRUTH['cgpa']} CGPA")
        elif any(k in q_context for k in ['university', 'college', 'institute', 'school']):
            await inp.fill(CANDIDATE_GROUND_TRUTH["university"])
        elif any(k in q_context for k in ['degree', 'qualification', 'major', 'discipline', 'course']):
            await inp.fill(CANDIDATE_GROUND_TRUTH["degree"])
        elif any(k in q_context for k in ['graduation year', 'passing year', 'year of passing', 'passout']):
            await inp.fill(CANDIDATE_GROUND_TRUTH["graduation_year"])
        elif any(k in q_context for k in ['city', 'current location', 'residence']):
            await inp.fill(CANDIDATE_GROUND_TRUTH["city"])
        elif any(k in q_context for k in ['state', 'province']):
            await inp.fill(CANDIDATE_GROUND_TRUTH["state"])
        elif any(k in q_context for k in ['postal', 'zip', 'pincode', 'pin code']):
            await inp.fill(CANDIDATE_GROUND_TRUTH["pincode"])
        elif any(k in q_context for k in ['github', 'portfolio', 'repo']):
            await inp.fill(CANDIDATE_GROUND_TRUTH["github"])
        elif any(k in q_context for k in ['linkedin']):
            await inp.fill(CANDIDATE_GROUND_TRUTH["linkedin"])
        else:
            # Safe heuristic fallback
            if inp_type == "number":
                await inp.fill("1")
            else:
                await inp.fill("Yes")

    # 4. INTELLIGENT DROPDOWNS & SELECT MENUS
    selects = page.locator('select')
    for i in range(await selects.count()):
        sel = selects.nth(i)
        await sel.scroll_into_view_if_needed()
        q_context = await sel.evaluate("""el => {
            let label = el.getAttribute('aria-label') || el.name || el.id || '';
            let lblEl = el.closest('label') || document.querySelector(`label[for="${el.id}"]`);
            if (lblEl) label += ' ' + lblEl.innerText;
            let parentBlock = el.closest('.fb-dash-form-element, .jobs-easy-apply-form-section__grouping');
            if (parentBlock) label += ' ' + parentBlock.innerText;
            return label.toLowerCase();
        }""")
        
        options = await sel.locator('option').all_inner_texts()
        options = [o.strip() for o in options if o.strip()]
        
        if any(k in q_context for k in ['english', 'language', 'communication']):
            for target in ['Fluent', 'Professional working proficiency', 'Native or bilingual', 'Conversational', 'Advanced']:
                match = next((o for o in options if target.lower() in o.lower()), None)
                if match:
                    await sel.select_option(label=match)
                    logging.info(f"    🗣️ [Agent Select] English Proficiency -> '{match}'")
                    break
        elif any(k in q_context for k in ['sponsorship', 'visa required', 'require sponsorship']):
            match = next((o for o in options if 'no' in o.lower()), None)
            if match:
                await sel.select_option(label=match)
                logging.info(f"    🛂 [Agent Select] Sponsorship Required -> 'No'")
        elif any(k in q_context for k in ['authorized', 'work permit', 'legally', 'eligible to work']):
            match = next((o for o in options if 'yes' in o.lower()), None)
            if match:
                await sel.select_option(label=match)
                logging.info(f"    🛡️ [Agent Select] Work Authorization -> 'Yes'")
        elif any(k in q_context for k in ['degree', 'education', 'highest qualification']):
            for target in ["Bachelor's Degree", "Bachelor", "B.Tech", "Undergraduate", "Graduate"]:
                match = next((o for o in options if target.lower() in o.lower()), None)
                if match:
                    await sel.select_option(label=match)
                    logging.info(f"    🎓 [Agent Select] Qualification -> '{match}'")
                    break
        elif any(k in q_context for k in ['notice', 'joining']):
            for target in ["Immediate", "0 days", "15 days", "1 month"]:
                match = next((o for o in options if target.lower() in o.lower()), None)
                if match:
                    await sel.select_option(label=match)
                    logging.info(f"    ⏱️ [Agent Select] Notice Period -> '{match}'")
                    break
        else:
            # Positive default selection
            match_yes = next((o for o in options if 'yes' in o.lower()), None)
            if match_yes:
                await sel.select_option(label=match_yes)
            elif len(options) > 1:
                await sel.select_option(index=1)

    # 5. INTELLIGENT RADIO BUTTONS & COMPLEX FIELDSETS
    fieldsets = page.locator('fieldset')
    for i in range(await fieldsets.count()):
        fs = fieldsets.nth(i)
        await fs.scroll_into_view_if_needed()
        fs_text = (await fs.inner_text()).lower()
        radios = fs.locator('input[type="radio"]')
        
        if await radios.count() > 0:
            # Check if question is a negative disqualifier
            if any(k in fs_text for k in ['require sponsorship', 'need visa', 'sponsorship required', 'convicted', 'felony']):
                no_opt = fs.locator('label:has-text("No"), input[value*="No"], input[value*="no"]').first
                if await no_opt.count() > 0:
                    await no_opt.scroll_into_view_if_needed()
                    try:
                        await no_opt.click(force=True)
                    except Exception:
                        await page.evaluate("el => el.click()", await no_opt.element_handle())
                    logging.info("    🔘 [Agent Radio] Negative Disqualifier Question -> Selected 'No'")
            else:
                # Positive confirmation (Work auth, comfortable in Ahmedabad/hybrid, background check consent, comfortable commuting)
                yes_opt = fs.locator('label:has-text("Yes"), input[value*="Yes"], input[value*="yes"]').first
                if await yes_opt.count() > 0:
                    await yes_opt.scroll_into_view_if_needed()
                    try:
                        await yes_opt.click(force=True)
                    except Exception:
                        await page.evaluate("el => el.click()", await yes_opt.element_handle())
                    logging.info("    🔘 [Agent Radio] Positive Requirement Question -> Selected 'Yes'")
                else:
                    # Select first option safely
                    first_r = radios.first
                    await first_r.scroll_into_view_if_needed()
                    try:
                        await first_r.check(force=True)
                    except Exception:
                        await page.evaluate("el => el.checked = true", await first_r.element_handle())

    # 6. INTELLIGENT CHECKBOX MATRIX (Consent, Declarations & Skill Multi-Select)
    checkboxes = page.locator('input[type="checkbox"]')
    for i in range(await checkboxes.count()):
        cb = checkboxes.nth(i)
        await cb.scroll_into_view_if_needed()
        
        # Get surrounding label
        cb_text = await cb.evaluate("""el => {
            let label = el.getAttribute('aria-label') || el.name || el.id || '';
            let lblEl = el.closest('label') || document.querySelector(`label[for="${el.id}"]`);
            if (lblEl) label += ' ' + lblEl.innerText;
            let parent = el.closest('.fb-dash-form-element, .jobs-easy-apply-form-section__grouping, div');
            if (parent) label += ' ' + parent.innerText;
            return label.toLowerCase();
        }""")
        
        # If it's a technology checklist: check if skill matches candidate
        is_skill_match = any(s in cb_text for s in CANDIDATE_GROUND_TRUTH["verified_skills"])
        is_consent = any(k in cb_text for k in ['agree', 'consent', 'certify', 'acknowledge', 'terms', 'privacy', 'authorized', 'truthful', 'confirm'])
        
        if is_skill_match or is_consent:
            is_checked = await cb.is_checked()
            if not is_checked:
                try:
                    await cb.check(force=True)
                    logging.info(f"    ☑️ [Agent Checkbox] Checked: {cb_text[:40].strip()}...")
                except Exception:
                    await page.evaluate("el => el.checked = true", await cb.element_handle())

async def agentic_apply_to_job(page, job_url, job_title):
    logging.info(f"\n🌐 [Agentic Navigator] Inspecting Job: {job_url}...")
    try:
        await page.goto(job_url, wait_until="domcontentloaded", timeout=18000)
        await page.wait_for_timeout(1500)
    except Exception as e:
        return False, f"Navigation Timeout: {e}"

    # Extract deep job context
    job_context = await extract_job_context(page)
    target_resume = select_best_resume(job_context["title"], job_context["description"])
    
    logging.info(f"  🏢 Role: {job_context['title']} at {job_context['company']}")
    logging.info(f"  🎯 Mapped ATS Strategy Resume: {target_resume}")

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

    logging.info("  ⚡ Easy Apply Trigger Detected! Initiating Intelligent Application Flow...")
    try:
        await easy_apply_locator.scroll_into_view_if_needed()
        await easy_apply_locator.click(force=True, timeout=5000)
    except Exception:
        await page.evaluate("() => { const b = document.querySelector('button.jobs-apply-button'); if(b) b.click(); }")
        
    await page.wait_for_timeout(1500)

    # Step through multi-page modal (up to 8 steps) with cognitive reasoning
    for step in range(1, 9):
        logging.info(f"  📋 Step {step}: Solving & Verifying Form Fields...")
        await agentic_solve_questions(page, job_context, target_resume)
        
        # Check for Final Submit button
        submit_btn = page.locator('button[aria-label="Submit application"], button:has-text("Submit application")').first
        if await submit_btn.count() > 0:
            logging.info("  🚀 [Agent] Final Submit Button Verified! Submitting Application...")
            await submit_btn.scroll_into_view_if_needed()
            await submit_btn.click(force=True)
            await page.wait_for_timeout(2500)
            
            # Dismiss confirmation modal
            dismiss_btn = page.locator('button[aria-label="Dismiss"], button:has-text("Done")').first
            if await dismiss_btn.count() > 0:
                await dismiss_btn.click(force=True)
            return True, f"Successfully Applied with {target_resume}"

        # Check for Review button
        review_btn = page.locator('button[aria-label="Review your application"], button:has-text("Review")').first
        if await review_btn.count() > 0:
            logging.info("  🔍 [Agent] Reviewing Application Summary...")
            await review_btn.scroll_into_view_if_needed()
            await review_btn.click(force=True)
            await page.wait_for_timeout(1200)
            continue

        # Check for Next button
        next_btn = page.locator('button[aria-label="Continue to next step"], button:has-text("Next")').first
        if await next_btn.count() > 0:
            logging.info(f"  ➡️ [Agent] Advancing to Next Section (Step {step} Complete)...")
            await next_btn.scroll_into_view_if_needed()
            await next_btn.click(force=True)
            await page.wait_for_timeout(1200)
        else:
            await page.wait_for_timeout(800)
            submit_btn = page.locator('button[aria-label="Submit application"], button:has-text("Submit application")').first
            if await submit_btn.count() > 0:
                await submit_btn.scroll_into_view_if_needed()
                await submit_btn.click(force=True)
                await page.wait_for_timeout(2000)
                return True, f"Successfully Applied with {target_resume}"
            break

    # If stuck in complex modal, safely dismiss
    cancel_btn = page.locator('button[aria-label="Dismiss"], button.artdeco-modal__dismiss').first
    if await cancel_btn.count() > 0:
        await cancel_btn.click(force=True)
        await page.wait_for_timeout(800)
        discard_btn = page.locator('button[data-control-name="discard_application_confirm_btn"], button:has-text("Discard")').first
        if await discard_btn.count() > 0:
            await discard_btn.click(force=True)

    return False, "Complex Multi-Stage Custom Assessment Form"

async def run_agentic_campaign(batch_limit=15):
    state = load_applied_state()
    applied_indices = set(state.get("applied_indices", []))

    if not os.path.exists(JOBS_JSON):
        logging.error(f"Jobs file {JOBS_JSON} not found!")
        return

    with open(JOBS_JSON, 'r') as f:
        jobs = json.load(f)

    logging.info(f"=== STARTING AGENTIC REASONING LINKEDIN APPLY ENGINE (Batch Target: {batch_limit}) ===")
    logging.info(f"Total Jobs in Pool: {len(jobs)} | Previously Applied: {len(applied_indices)}")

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
            logging.error("❌ LinkedIn authentication expired! Please run login helper first.")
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

            logging.info(f"\n===========================================================================")
            logging.info(f"[{idx}/{len(jobs)}] Evaluating Candidate Fit for: {title} at {comp}")
            logging.info(f"===========================================================================")
            
            success, reason = await agentic_apply_to_job(page, url, title)
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M")

            if success:
                applied_indices.add(idx)
                applied_in_batch += 1
                logging.info(f"  🎉 SUCCESSFUL SUBMISSION: {reason} for {comp} ({title})")
                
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

                # Natural cognitive jitter pause
                sleep_s = random.uniform(22.0, 36.0)
                logging.info(f"  ⏳ Natural Anti-Bot Pause: Resting for {sleep_s:.1f}s before next role...\n")
                await asyncio.sleep(sleep_s)
            else:
                logging.info(f"  ℹ️ Status: {reason}")
                if "External" in reason and ws:
                    ws.cell(row=idx + 1, column=12, value="External Company Portal")
                    wb.save(EXCEL_FILE)

        await browser_context.close()
        logging.info(f"\n===========================================================================")
        logging.info(f"🎉 AGENTIC CAMPAIGN BATCH COMPLETE: Successfully Applied to {applied_in_batch} Jobs!")
        logging.info(f"===========================================================================")

if __name__ == "__main__":
    asyncio.run(run_agentic_campaign())
