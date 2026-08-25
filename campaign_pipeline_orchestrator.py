import os
import re
import sys
import time
import json
import random
import logging
from datetime import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

import cold_email_engine
from email_templates import clean_company_name_for_email

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("pipeline_orchestrator.log", mode="a", encoding="utf-8")
    ]
)

EXCEL_FILE = "Master_HR_Intelligence_Directory.xlsx"
JSON_FILE = "Master_HR_Intelligence_Directory.json"
RESUME_PDF = "Developer_Data_Analyst_Resume.pdf"

KNOWN_BOUNCES = {
    'info@byteprophecy.com', 'info@brainybeam.com', 'contact@hexylon.com', 
    'contact@intency.in', 'info@royaltechnosoft.com', 'contact@riveredgeanalytics.com',
    'info@www.vnurture.in', 'info@dataflexanalytics.com', 'info@maxgentechnologies.com',
    'info@waytocode.com', 'manav@circleback.ai', 'noreply@ubicrm.co.in', 
    'info@eccentricbusiness.com', 'ramshigarram2@gmail.forexample', 'no-reply@amazon.in'
}

DATA_ROLE_KEYWORDS = [
    'data analyst', 'business analyst', 'data scientist', 'data science',
    'data engineer', 'machine learning', 'ai intern', 'analytics intern',
    'generative ai', 'python developer', 'mis analyst', 'bi analyst', 'analytics',
    'nlp', 'power bi', 'sql developer', 'gen ai'
]

def generate_email_by_phase(phase, company, person, designation, location):
    clean_comp = clean_company_name_for_email(company)
    
    if person and person.lower() not in ['hiring team', 'hr', 'recruiter', 'hr team', 'nan', '']:
        first_name = person.split()[0].title()
        greeting = f"Hi {first_name},"
    else:
        greeting = f"Hi Team {clean_comp},"

    title_lower = (designation or "").lower()

    if phase == "A": # Dedicated Data Analyst & AI Openings
        if "intern" in title_lower or "trainee" in title_lower:
            role_label = "Data Analyst / AI Intern (Immediate Trainee / Full-Time)"
        elif "ai" in title_lower or "machine learning" in title_lower:
            role_label = "Data & AI Analyst (Immediate Joiner / Full-Time)"
        else:
            role_label = "Data Analyst / Business Analyst (Immediate Joiner / Trainee)"
        loc_str = f" | {location}" if location and location != "Pan-India / Other" else ""
        subject = f"Application: {role_label} | Full Stack / Python Developer{loc_str}"

    elif phase == "B": # Remote & Work From Home Roles
        subject = f"Application: Remote Data Analyst / Business Analyst Intern | Full Stack / Python Developer"

    else: # Phase C: Executive HR Leadership
        subject = f"Data Analyst & Business Intelligence Trainee | Full Stack / Python Developer (Immediate Joiner)"

    html_content = f"""\
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <style>
    body {{ font-family: 'Segoe UI', Arial, sans-serif; line-height: 1.6; color: #222222; margin: 0; padding: 0; }}
    .container {{ max-width: 650px; margin: 0 auto; padding: 20px; background-color: #ffffff; }}
    .highlight-card {{ background-color: #f0f7ff; border-left: 4px solid #0052cc; padding: 14px 18px; margin: 16px 0; border-radius: 0 6px 6px 0; }}
    .highlight-card p {{ margin: 4px 0; font-size: 14px; }}
    .key-points {{ background-color: #fafbfc; border: 1px solid #e1e4e8; border-radius: 6px; padding: 14px 18px; margin: 16px 0; }}
    .key-points ul {{ margin: 8px 0; padding-left: 20px; }}
    .key-points li {{ margin-bottom: 6px; font-size: 14px; }}
    a {{ color: #0052cc; text-decoration: none; font-weight: 500; }}
    a:hover {{ text-decoration: underline; }}
  </style>
</head>
<body>
  <div class="container">
    <p>{greeting}</p>

    <p>I hope this email finds you well. I am writing to express my strong interest in <strong>Data Analyst, Business Intelligence, or AI/ML opportunities</strong> with the team at <strong>{clean_comp}</strong>.</p>

    <div class="highlight-card">
      <p><strong>Candidate:</strong> Full Stack / Python Developer</p>
      <p><strong>Education:</strong> B.Tech in Computer Science &amp; Engineering, Rai University</p>
      <p><strong>Target Roles:</strong> Data Analyst | Business Analyst | Data Science / AI Intern</p>
      <p><strong>Availability:</strong> Immediate Joiner (Open for 6-Month Internship / Trainee leading to Full-Time)</p>
    </div>

    <p>Throughout my academic training and hands-on projects, I have developed strong practical capabilities across the full analytics lifecycle:</p>

    <div class="key-points">
      <ul>
        <li><strong>Analytics &amp; Modeling Stack:</strong> Python (Pandas, NumPy, Scikit-Learn, Matplotlib, Seaborn), Advanced SQL, Power BI, Tableau, Advanced Excel.</li>
        <li><strong>Data Engineering &amp; Scraping:</strong> Built automated ETL pipelines, large-scale web scraping systems, and data validation scripts.</li>
        <li><strong>Actionable Problem Solving:</strong> Experienced in exploratory data analysis (EDA), KPI metric tracking, statistical analysis, and creating executive dashboards.</li>
      </ul>
    </div>

    <p>I have attached my single-page ATS-compliant resume for your review. You can also explore my technical background and projects below:</p>

    <p style="margin: 12px 0 16px 0;">
      🔗 <strong>LinkedIn:</strong> <a href="https://www.linkedin.com/in/your-profile/">linkedin.com/in/abhishek-vishwakarma</a><br>
      💻 <strong>GitHub:</strong> <a href="https://github.com/your-github-profile">github.com/vishwabhishek</a>
    </p>

    <p>I would welcome the opportunity to discuss how my analytical skills and dedication can support your team at <strong>{clean_comp}</strong>. Thank you for your time and consideration.</p>

    <p>Best regards,<br>
    <strong>Full Stack / Python Developer</strong><br>
    📞 +91 9876543210<br>
    📧 <a href="mailto:your_email@example.com">your_email@example.com</a>
    </p>
  </div>
</body>
</html>
"""

    text_content = f"""\
{greeting}

I hope this email finds you well. I am reaching out to express my strong interest in Data Analyst, Business Intelligence, or AI/ML opportunities with {clean_comp}.

Candidate Profile:
- Name: Full Stack / Python Developer
- Education: B.Tech in Computer Science & Engineering, Rai University
- Roles: Data Analyst | Business Analyst | Data Science / AI Intern
- Availability: Immediate Joiner (Open for 6-Month Internship / Trainee leading to Full-Time)

Technical Skills:
- Analytics Stack: Python (Pandas, NumPy, Scikit-Learn), Advanced SQL, Power BI, Tableau, Advanced Excel
- Data Engineering: Automated ETL workflows, large-scale web scraping, data cleaning & normalization
- Business Problem Solving: Exploratory Data Analysis (EDA), KPI metrics tracking, and dashboard creation

Attached is my ATS-compliant resume. You can also review my work:
LinkedIn: https://www.linkedin.com/in/your-profile/
GitHub: https://github.com/your-github-profile

I would appreciate the chance to discuss how my analytical background can contribute to {clean_comp}.

Best regards,
Full Stack / Python Developer
Phone: +91 9876543210
Email: your_email@example.com
"""

    return subject, html_content, text_content

def update_excel_tracker(target_email, status_text):
    if not os.path.exists(EXCEL_FILE):
        return
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
        target_lower = target_email.strip().lower()

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for r in range(4, ws.max_row + 1):
                cell_val = ws.cell(r, 4).value
                if cell_val and str(cell_val).strip().lower() == target_lower:
                    badge_cell = ws.cell(r, 10, value=status_text)
                    badge_cell.fill = green_fill
                    break
        wb.save(EXCEL_FILE)
    except Exception as e:
        logging.warning(f"Excel sync warning: {e}")

def run_pipeline(batch_per_phase=25):
    cfg = cold_email_engine.load_or_create_config()
    sender_email = cfg["sender_email"]
    app_password = cfg["app_password"]

    if not app_password:
        print("ERROR: App password not set.")
        return

    with open(JSON_FILE, "r", encoding="utf-8") as f:
        master = json.load(f)

    # Gather queue per phase
    sent_emails = {r["Email Address"].lower() for r in master if r.get("Outreach_Status", "").startswith("Sent")}
    sent_emails.update(KNOWN_BOUNCES)

    # Phase A: Data Analyst & AI Hiring Leads
    queue_a = [
        r for r in master 
        if r["Email Address"].lower() not in sent_emails and (
            r.get("Category / Focus") == "Data Analyst & AI Hiring" or 
            any(k in r.get("Designation / Title", "").lower() for k in DATA_ROLE_KEYWORDS)
        )
    ]

    # Phase B: Remote & WFH Tech Roles
    queue_b = [
        r for r in master 
        if r["Email Address"].lower() not in sent_emails and r not in queue_a and 
        any(w in r.get("Location / City", "").lower() for w in ['remote', 'work from home', 'wfh'])
    ]

    # Phase C: Executive HR Leadership (VPs, Directors, CHROs, Heads of HR)
    queue_c = [
        r for r in master 
        if r["Email Address"].lower() not in sent_emails and r not in queue_a and r not in queue_b and 
        any(k in r.get("Designation / Title", "").lower() for k in ['director', 'vp', 'head of hr', 'chief people', 'head hr', 'head of talent', 'chro'])
    ]

    print("\n" + "=" * 75)
    print("🚀 SEQUENTIAL MULTI-PHASE OUTREACH PIPELINE INITIALIZED (A -> B -> C)")
    print("=" * 75)
    print(f"Phase A Queue (Data Analyst & AI Roles):  {len(queue_a)} pending leads")
    print(f"Phase B Queue (Remote & WFH Roles):       {len(queue_b)} pending leads")
    print(f"Phase C Queue (Executive HR Leaders):     {len(queue_c)} pending leads")
    print("=" * 75 + "\n")

    # Connect SMTP
    import smtplib
    server = None
    try:
        server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
        server.login(sender_email, app_password)
        logging.info(f"Connected to SMTP as {sender_email}")
    except Exception as e:
        logging.error(f"SMTP Connection failed: {e}")
        return

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    total_sent = 0

    phases = [
        ("A", "Data Analyst & AI Roles", queue_a[:batch_per_phase]),
        ("B", "Remote & Work-From-Home Roles", queue_b[:batch_per_phase]),
        ("C", "Executive HR Leadership", queue_c[:batch_per_phase])
    ]

    try:
        for phase_code, phase_name, batch_queue in phases:
            if not batch_queue:
                logging.info(f"Phase {phase_code} ({phase_name}) has no pending leads in this batch. Moving to next.")
                continue

            print(f"\n▶ STARTING PHASE {phase_code}: {phase_name.upper()} ({len(batch_queue)} leads)")
            for idx, lead in enumerate(batch_queue, 1):
                comp_name = lead.get("Company Name", "Tech Enterprise")
                person_name = lead.get("Contact Person", "Hiring Team")
                target_email = lead.get("Email Address", "").strip()
                designation = lead.get("Designation / Title", "Data Analyst")
                location = lead.get("Location / City", "Pan-India")

                logging.info(f"[Phase {phase_code} | {idx}/{len(batch_queue)}] Sending to: {person_name} ({target_email}) at {comp_name}...")

                subject, html_body, text_body = generate_email_by_phase(phase_code, comp_name, person_name, designation, location)
                msg = cold_email_engine.create_email_message(sender_email, cfg["sender_name"], target_email, subject, html_body, text_body, RESUME_PDF)

                try:
                    try:
                        cold_email_engine.send_single_email(server, sender_email, target_email, msg)
                    except Exception as send_err:
                        logging.warning(f"SMTP reconnecting ({send_err})...")
                        server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
                        server.login(sender_email, app_password)
                        cold_email_engine.send_single_email(server, sender_email, target_email, msg)

                    status_msg = f"Sent on {now_str}"
                    lead["Outreach_Status"] = status_msg
                    logging.info(f"✅ Successfully delivered to {comp_name} ({target_email})")
                    total_sent += 1

                    with open(JSON_FILE, "w", encoding="utf-8") as f:
                        json.dump(master, f, indent=2, ensure_ascii=False)
                    update_excel_tracker(target_email, status_msg)

                except Exception as err:
                    logging.error(f"❌ Failed: {target_email} - {err}")
                    lead["Outreach_Status"] = f"Failed: {str(err)[:30]}"

                # Throttling
                delay = random.randint(45, 72)
                logging.info(f"⏳ Throttling for {delay}s to protect sender reputation...")
                time.sleep(delay)

    finally:
        if server:
            try:
                server.quit()
            except Exception:
                pass

    print("\n" + "=" * 75)
    print(f"PIPELINE RUN COMPLETE! Successfully delivered: {total_sent} targeted applications.")
    print("=" * 75 + "\n")

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--batch", type=int, default=20, help="Batch limit per phase")
    args = parser.parse_args()

    run_pipeline(batch_per_phase=args.batch)
