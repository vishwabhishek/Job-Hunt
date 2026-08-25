import os
import re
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
        logging.FileHandler("data_ai_outreach.log", mode="a", encoding="utf-8")
    ]
)

EXCEL_FILE = "Master_HR_Intelligence_Directory.xlsx"
JSON_FILE = "Master_HR_Intelligence_Directory.json"
RESUME_PDF = "Developer_Data_Analyst_Resume.pdf"

DATA_ROLE_KEYWORDS = [
    'data analyst', 'business analyst', 'data scientist', 'data science',
    'data engineer', 'machine learning', 'ai intern', 'analytics intern',
    'generative ai', 'python developer', 'mis analyst', 'bi analyst', 'analytics',
    'nlp', 'power bi', 'sql developer', 'gen ai'
]

def generate_personalized_content(company, person, designation, location):
    """Generates an email subject and body tailored to Data Analyst & AI roles."""
    clean_comp = clean_company_name_for_email(company)
    
    # Recipient greeting
    if person and person.lower() not in ['hiring team', 'hr', 'recruiter', 'hr team', 'nan', '']:
        first_name = person.split()[0].title()
        greeting = f"Hi {first_name},"
    else:
        greeting = f"Hi Team {clean_comp},"

    # Role detection for subject line
    title_lower = (designation or "").lower()
    if "intern" in title_lower or "trainee" in title_lower or "fresher" in title_lower:
        role_label = "Data Analyst / AI Intern (Immediate Trainee / Full-Time)"
    elif "ai" in title_lower or "machine learning" in title_lower:
        role_label = "Data & AI Analyst (Immediate Joiner / Full-Time)"
    else:
        role_label = "Data Analyst / Business Analyst (Immediate Joiner / Trainee)"

    loc_str = f" | {location}" if location and location != "Pan-India / Other" else ""
    subject = f"Application: {role_label} | Full Stack / Python Developer{loc_str}"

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
    .footer {{ margin-top: 24px; padding-top: 16px; border-top: 1px solid #eaecef; font-size: 13px; color: #586069; }}
    a {{ color: #0052cc; text-decoration: none; font-weight: 500; }}
    a:hover {{ text-decoration: underline; }}
  </style>
</head>
<body>
  <div class="container">
    <p>{greeting}</p>

    <p>I hope this email finds you well. I am reaching out to express my strong interest in <strong>Data Analyst, Business Analytics, or AI/ML opportunities</strong> at <strong>{clean_comp}</strong>.</p>

    <div class="highlight-card">
      <p><strong>Candidate:</strong> Full Stack / Python Developer</p>
      <p><strong>Education:</strong> B.Tech in Computer Science &amp; Engineering, Rai University</p>
      <p><strong>Target Roles:</strong> Data Analyst | Business Analyst | Data Science / AI Intern</p>
      <p><strong>Availability:</strong> Immediate Joiner (Open for 6-Month Internship / Trainee leading to Full-Time)</p>
    </div>

    <p>During my academic and practical projects, I have developed end-to-end data pipelines, predictive models, and interactive business intelligence dashboards:</p>

    <div class="key-points">
      <ul>
        <li><strong>Core Tech Stack:</strong> Python (Pandas, NumPy, Scikit-Learn, Matplotlib, Seaborn), Advanced SQL, Power BI, Tableau, Advanced Excel.</li>
        <li><strong>Data Engineering &amp; Scraping:</strong> Built automated ETL workflows, large-scale web scraping systems, and data normalization pipelines.</li>
        <li><strong>Business Problem Solving:</strong> Strong experience in exploratory data analysis (EDA), statistical modeling, KPI metrics tracking, and translating raw data into actionable business insights.</li>
      </ul>
    </div>

    <p>I have attached my single-page ATS-formatted resume for your review. You can also explore my live code repositories and background here:</p>

    <p style="margin: 12px 0 16px 0;">
      🔗 <strong>LinkedIn:</strong> <a href="https://www.linkedin.com/in/your-profile/">linkedin.com/in/abhishek-vishwakarma</a><br>
      💻 <strong>GitHub:</strong> <a href="https://github.com/your-github-profile">github.com/vishwabhishek</a>
    </p>

    <p>I would welcome the opportunity to discuss how my analytical skills and technical enthusiasm can contribute to the team at <strong>{clean_comp}</strong>. Thank you for your time and consideration.</p>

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

I hope this email finds you well. I am reaching out to express my strong interest in Data Analyst, Business Analytics, or AI/ML opportunities at {clean_comp}.

Profile Summary:
- Candidate: Full Stack / Python Developer
- Education: B.Tech in Computer Science & Engineering, Rai University
- Target Roles: Data Analyst | Business Analyst | Data Science / AI Intern
- Availability: Immediate Joiner (Open for 6-Month Internship / Trainee leading to Full-Time)

Key Technical Skills:
- Core Tech Stack: Python (Pandas, NumPy, Scikit-Learn), Advanced SQL, Power BI, Tableau, Advanced Excel
- Data Engineering: Automated ETL workflows, large-scale web scraping, data cleaning & normalization
- Business Problem Solving: Exploratory Data Analysis (EDA), KPI tracking, predictive modeling, and executive dashboard creation

I have attached my resume for your review. You can also view my profiles:
LinkedIn: https://www.linkedin.com/in/your-profile/
GitHub: https://github.com/your-github-profile

I would welcome the opportunity to connect and discuss how my analytical skills can add value to {clean_comp}.

Best regards,
Full Stack / Python Developer
Phone: +91 9876543210
Email: your_email@example.com
"""

    return subject, html_content, text_content

def update_excel_tracker(target_email, status_text):
    """Updates the Master Excel Directory across both All Verified and Data Analyst tabs."""
    if not os.path.exists(EXCEL_FILE):
        return

    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")

        target_lower = target_email.strip().lower()

        # Check in All sheets
        for sheet_name in ["All Verified HRs (3,150+)", "Data Analyst & AI Roles", "Ahmedabad & Gujarat", "Remote & WFH Leads"]:
            if sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                for r in range(4, ws.max_row + 1):
                    cell_val = ws.cell(r, 4).value
                    if cell_val and str(cell_val).strip().lower() == target_lower:
                        # Column 10 is Verification Badge / Status
                        badge_cell = ws.cell(r, 10, value=status_text)
                        badge_cell.fill = green_fill
                        break

        wb.save(EXCEL_FILE)
    except Exception as e:
        logging.warning(f"Failed to update Excel tracker for {target_email}: {e}")

def run_data_ai_outreach(batch_limit=None):
    cfg = cold_email_engine.load_or_create_config()
    sender_email = cfg["sender_email"]
    app_password = cfg["app_password"]

    if not app_password:
        print("ERROR: Gmail App Password is not configured.")
        return

    if not os.path.exists(JSON_FILE):
        print(f"ERROR: {JSON_FILE} not found.")
        return

    with open(JSON_FILE, "r", encoding="utf-8") as f:
        master_records = json.load(f)

    # Filter for Data Analyst & AI Roles
    data_ai_leads = [
        r for r in master_records 
        if r.get('Category / Focus') == 'Data Analyst & AI Hiring' 
        or any(k in r.get('Designation / Title', '').lower() for k in DATA_ROLE_KEYWORDS)
    ]

    # Check pending
    pending_queue = [r for r in data_ai_leads if not r.get("Outreach_Status", "").startswith("Sent")]

    total_pending = len(pending_queue)
    batch_size = min(batch_limit, total_pending) if batch_limit else total_pending

    print(f"\nQueue status: {total_pending} pending Data Analyst & AI leads.")
    print(f"Selected batch size: {batch_size} leads.\n")

    if batch_size == 0:
        print("No pending leads in queue.")
        return

    # SMTP Connection
    import smtplib
    server = None
    try:
        server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
        server.login(sender_email, app_password)
        logging.info(f"Connected to SMTP server successfully as {sender_email}")
    except Exception as e:
        logging.error(f"Failed to connect to SMTP: {e}")
        return

    sent_count = 0
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    try:
        for idx in range(batch_size):
            lead = pending_queue[idx]
            comp_name = lead.get("Company Name", "Tech Enterprise")
            person_name = lead.get("Contact Person", "Hiring Team")
            target_email = lead.get("Email Address", "").strip()
            designation = lead.get("Designation / Title", "Data Analyst")
            location = lead.get("Location / City", "Pan-India")

            logging.info(f"[{idx+1}/{batch_size}] Sending to: {person_name} ({target_email}) at {comp_name} [{designation}]...")

            subject, html_body, text_body = generate_personalized_content(comp_name, person_name, designation, location)
            msg = cold_email_engine.create_email_message(sender_email, cfg["sender_name"], target_email, subject, html_body, text_body, RESUME_PDF)

            try:
                try:
                    cold_email_engine.send_single_email(server, sender_email, target_email, msg)
                except Exception as send_err:
                    logging.warning(f"SMTP re-connecting due to: {send_err}")
                    server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
                    server.login(sender_email, app_password)
                    cold_email_engine.send_single_email(server, sender_email, target_email, msg)

                status_msg = f"Sent on {now_str}"
                lead["Outreach_Status"] = status_msg
                logging.info(f"✅ Successfully delivered to {comp_name} ({target_email})")
                sent_count += 1

                # Update JSON & Excel
                with open(JSON_FILE, "w", encoding="utf-8") as f:
                    json.dump(master_records, f, indent=2, ensure_ascii=False)
                update_excel_tracker(target_email, status_msg)

            except Exception as err:
                logging.error(f"❌ Failed to deliver to {target_email}: {err}")
                lead["Outreach_Status"] = f"Failed: {str(err)[:30]}"

            # Throttling between emails
            if idx < batch_size - 1:
                delay = random.randint(45, 72)
                logging.info(f"⏳ Throttling for {delay} seconds to protect sender reputation...")
                time.sleep(delay)

    finally:
        if server:
            try:
                server.quit()
            except Exception:
                pass

    print("\n" + "=" * 70)
    print(f"DATA ANALYST & AI OUTREACH COMPLETE! Successfully delivered: {sent_count}/{batch_size} emails.")
    print("=" * 70 + "\n")

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--batch", type=int, default=None, help="Batch limit")
    args = parser.parse_args()

    run_data_ai_outreach(batch_limit=args.batch)
