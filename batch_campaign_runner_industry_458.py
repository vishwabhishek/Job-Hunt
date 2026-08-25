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

socket.setdefaulttimeout(15)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("industry_campaign_458.log", mode="a", encoding="utf-8")
    ]
)

DATA_JSON = "Ahmedabad_Industry_Analyst_Companies_400.json"
EXCEL_FILE = "Ahmedabad_Industry_Analyst_Companies_400.xlsx"
CONFIG_FILE = "email_config.json"
STATE_FILE = "campaign_industry_458_state.json"

def generate_industry_custom_email(company_name, industry, role_track):
    clean_name = clean_company_name_for_email(company_name)
    resume_pdf = "Developer_Data_Analyst_Resume.pdf"
    
    # Customize focus and subject by industry
    if "Pharma" in industry:
        subject = f"Application: Data Analyst Intern / Trainee (Pharma & Clinical Analytics) | Full Stack / Python Developer - {clean_name}"
        industry_hook = "pharmaceutical, clinical data, and healthcare operations analytics"
        skills_summary = "SQL, Python (Pandas, NumPy), Exploratory Data Analysis (EDA), Power BI dashboards, and statistical reporting"
    elif "FinTech" in industry:
        subject = f"Application: Data Analyst / Python Developer (FinTech & Financial Data) | Full Stack / Python Developer - {clean_name}"
        industry_hook = "financial technology, transaction data, and quantitative analytics"
        skills_summary = "SQL queries, Python scripting, PostgreSQL/MySQL, data pipeline modeling, and Power BI financial reporting"
    elif "Logistics" in industry or "Supply Chain" in industry:
        subject = f"Application: Data & Supply Chain Analyst Intern | Full Stack / Python Developer - {clean_name}"
        industry_hook = "supply chain metrics, logistics tracking, and inventory forecasting"
        skills_summary = "SQL data extraction, Python data cleaning, KPI tracking, and interactive Power BI operational dashboards"
    elif "Energy" in industry or "Infrastructure" in industry:
        subject = f"Application: Operations Data Analyst Intern | Full Stack / Python Developer - {clean_name}"
        industry_hook = "energy metrics, industrial telemetry, and operational performance analytics"
        skills_summary = "Power BI visualization, SQL database management, Python automation, and statistical analysis"
    elif "FMCG" in industry or "Retail" in industry:
        subject = f"Application: Data Analyst Intern (Retail & Consumer Analytics) | Full Stack / Python Developer - {clean_name}"
        industry_hook = "consumer analytics, retail sales trends, and inventory data modeling"
        skills_summary = "Exploratory Data Analysis (EDA), Python (Pandas, NumPy), SQL, and executive Power BI dashboards"
    else:
        subject = f"Application: Data Analyst / Business Intelligence Intern | Full Stack / Python Developer - {clean_name}"
        industry_hook = "business intelligence, operations data, and predictive analytics"
        skills_summary = "SQL, Python, Power BI, data cleaning, and actionable reporting"

    html_body = f"""\
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <style>
    body {{ font-family: 'Segoe UI', Helvetica, Arial, sans-serif; line-height: 1.6; color: #222222; }}
    .container {{ max-width: 650px; margin: 0 auto; padding: 18px; }}
    .header {{ border-bottom: 2px solid #0052cc; padding-bottom: 10px; margin-bottom: 15px; }}
    .highlight {{ background-color: #f4f8fc; border-left: 4px solid #0052cc; padding: 12px 16px; margin: 15px 0; border-radius: 0 6px 6px 0; }}
    .highlight ul {{ margin: 5px 0; padding-left: 20px; }}
    .highlight li {{ margin-bottom: 4px; }}
    .badge {{ display: inline-block; background: #e3f2fd; color: #0d47a1; font-weight: bold; padding: 3px 8px; border-radius: 4px; font-size: 12px; }}
    a {{ color: #0052cc; text-decoration: none; font-weight: 500; }}
    .footer {{ margin-top: 25px; padding-top: 15px; border-top: 1px solid #e0e0e0; font-size: 13px; color: #555555; }}
  </style>
</head>
<body>
  <div class="container">
    <div class="header">
      <h3 style="margin:0; color:#0052cc;">Application: Data Analyst / Trainee Position</h3>
      <span class="badge">{clean_name}</span> &nbsp;|&nbsp; <span style="font-size:12px; color:#666;">Ahmedabad, Gujarat</span>
    </div>

    <p>Dear Hiring Team at <strong>{clean_name}</strong>,</p>

    <p>I hope this email finds you well. I am writing to express my strong interest in joining the analytics and data team at <strong>{clean_name}</strong> in Ahmedabad for <strong>Data Analyst Intern / Trainee or Junior Analyst</strong> opportunities (available immediately for 6-Month Internship / Trainee or Full-Time entry-level roles).</p>

    <div class="highlight">
      <p style="margin-top:0;"><strong>Candidate Profile:</strong></p>
      <ul>
        <li><strong>Name:</strong> Full Stack / Python Developer</li>
        <li><strong>Location:</strong> Ahmedabad, Gujarat (Local Resident – Immediate Joiner)</li>
        <li><strong>Education:</strong> B.Tech in Computer Science & Engineering, Rai University, Ahmedabad</li>
        <li><strong>Target Focus:</strong> {role_track}</li>
        <li><strong>Core Tech Stack:</strong> {skills_summary}</li>
      </ul>
    </div>

    <p>I have built strong hands-on experience in data modeling and business analytics through project execution:</p>
    <ul>
      <li><strong>Data Wrangling & Insights:</strong> Proficient in Python (Pandas, NumPy), complex SQL queries, and cleaning large messy datasets to identify actionable trends in {industry_hook}.</li>
      <li><strong>BI Dashboards & Visualization:</strong> Built interactive Power BI and statistical dashboards to track KPIs and business performance.</li>
      <li><strong>Technical Discipline:</strong> Strong command of Linux environments, Git/GitHub version control, database design, and rapid platform adaptability.</li>
    </ul>

    <p>I have attached my tailored ATS-compliant single-page resume (<code>{resume_pdf}</code>) for your review. You can also explore my live analytics repositories and professional profile here:</p>
    <p>
      🔗 <a href="https://www.linkedin.com/in/your-profile/">LinkedIn Profile</a> &nbsp;|&nbsp; 
      🔗 <a href="https://github.com/your-github-profile">GitHub Projects</a>
    </p>

    <p>Since I am based locally in Ahmedabad, I am available for an in-person interview or a brief call at your convenience.</p>

    <div class="footer">
      <p>Warm regards,<br>
      <strong>Full Stack / Python Developer</strong><br>
      📞 +91 9876543210<br>
      📧 <a href="mailto:your_email@example.com">your_email@example.com</a><br>
      📍 Ahmedabad, Gujarat, India</p>
    </div>
  </div>
</body>
</html>
"""

    text_body = f"""\
Dear Hiring Team at {clean_name},

I hope this email finds you well. I am writing to express my strong interest in joining the analytics and data team at {clean_name} in Ahmedabad for Data Analyst Intern / Trainee or Junior Analyst positions (available immediately for 6-Month Internship / Trainee or Full-Time entry-level roles).

Candidate Profile:
- Name: Full Stack / Python Developer
- Location: Ahmedabad, Gujarat (Local Resident – Immediate Joiner)
- Education: B.Tech in Computer Science & Engineering, Rai University, Ahmedabad
- Target Focus: {role_track}
- Core Tech Stack: {skills_summary}

Hands-on Strengths:
1. Data Wrangling & Insights: Proficient in Python (Pandas, NumPy), complex SQL queries, and cleaning large datasets in {industry_hook}.
2. BI Dashboards & Visualization: Built interactive Power BI and statistical dashboards to track KPIs and business performance.
3. Technical Discipline: Strong command of Linux environments, Git/GitHub, database management, and rapid platform adaptability.

I have attached my tailored ATS-compliant resume ({resume_pdf}) for your review.
LinkedIn: https://www.linkedin.com/in/your-profile/
GitHub: https://github.com/your-github-profile

Since I am based locally in Ahmedabad, I am available for an in-person interview or a brief call at your convenience.

Warm regards,
Full Stack / Python Developer
Phone: +91 9876543210
Email: your_email@example.com
Location: Ahmedabad, Gujarat, India
"""

    return subject, html_body, text_body, resume_pdf

def update_excel_status(company_name, status, timestamp, resume_name):
    if not os.path.exists(EXCEL_FILE):
        return
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
        red_fill = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")

        # Update Master Sheet
        for ws in wb.worksheets:
            for r in range(1, ws.max_row + 1):
                if str(ws.cell(r, 2).value or "").strip().lower() == company_name.strip().lower():
                    # Set Application Status (Col 12)
                    c = ws.cell(r, 12, value=status)
                    if "Sent" in status or "Delivered" in status:
                        c.fill = green_fill
                    elif "Failed" in status or "Bounced" in status:
                        c.fill = red_fill
        wb.save(EXCEL_FILE)
    except Exception as e:
        logging.error(f"Failed to update Excel: {e}")

def run_industry_campaign(batch_size=15, max_batches=None):
    if not os.path.exists(DATA_JSON) or not os.path.exists(CONFIG_FILE):
        logging.error("Required JSON or config files missing.")
        return

    with open(CONFIG_FILE) as f:
        cfg = json.load(f)

    with open(DATA_JSON) as f:
        companies = json.load(f)

    sender_email = cfg["sender_email"]
    app_password = cfg["app_password"].replace(" ", "")

    state = {"sent_indices": [], "total_sent": 0}
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE) as sf:
                state = json.load(sf)
        except Exception:
            pass

    sent_indices = set(state.get("sent_indices", []))
    remaining = [i for i, c in enumerate(companies) if i not in sent_indices]

    logging.info(f"Loaded Multi-Industry Directory: {len(sent_indices)} already processed, {len(remaining)} remaining.")

    if not remaining:
        logging.info("All 458 multi-industry companies have already been processed!")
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
        logging.info(f"🚀 EXECUTING INDUSTRY BATCH #{batch_num} ({len(current_batch_indices)} Companies)")
        logging.info("=" * 70)

        batch_success = 0

        for seq_idx, comp_idx in enumerate(current_batch_indices, 1):
            comp = companies[comp_idx]
            cname = comp["company_name"]
            ind = comp["industry"]
            track = comp["role_track"]
            email = comp["verified_email"]

            logging.info(f"[{seq_idx}/{len(current_batch_indices)}] Sending to: {cname} ({ind}) -> {email}...")

            subject, html_body, text_body, resume_pdf = generate_industry_custom_email(cname, ind, track)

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
                update_excel_status(cname, f"Sent ({now_str})", now_str, resume_pdf)
                batch_success += 1
                sent_indices.add(comp_idx)
            except Exception as e:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                err_msg = str(e)
                if "550" in err_msg or "Daily user sending limit" in err_msg:
                    logging.warning(f"  ⏳ Gmail 500-quota ceiling reached on {cname}. Pausing dispatch.")
                    update_excel_status(cname, "Queued (Waiting for 24h Reset)", now_str, resume_pdf)
                    break
                else:
                    logging.error(f"  ❌ Send error on {cname}: {err_msg[:60]}")
                    update_excel_status(cname, f"Failed ({err_msg[:25]})", now_str, resume_pdf)
                    sent_indices.add(comp_idx)

            state["sent_indices"] = list(sent_indices)
            state["total_sent"] = state.get("total_sent", 0) + (1 if batch_success else 0)
            with open(STATE_FILE, "w") as sf:
                json.dump(state, sf, indent=2)

            if seq_idx < len(current_batch_indices):
                time.sleep(random.uniform(4.5, 7.5))

        logging.info(f"\n📊 BATCH #{batch_num} COMPLETE: {batch_success} Sent | Total Processed: {len(sent_indices)} / {len(companies)}")
        batch_num += 1

        if remaining and (not max_batches or batches_run < max_batches):
            logging.info("Pausing 10 seconds before next batch chunk...\n")
            time.sleep(10)

    print("\n" + "=" * 70)
    print(f"MULTI-INDUSTRY CAMPAIGN RUN COMPLETE!")
    print(f"Total Processed: {len(sent_indices)} / {len(companies)}")
    print(f"Master Excel Updated: {EXCEL_FILE}")
    print("=" * 70 + "\n")

if __name__ == "__main__":
    b_sz = int(sys.argv[1]) if len(sys.argv) > 1 else 15
    m_b = int(sys.argv[2]) if len(sys.argv) > 2 else None
    run_industry_campaign(batch_size=b_sz, max_batches=m_b)
