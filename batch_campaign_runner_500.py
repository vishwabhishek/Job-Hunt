import os
import re
import sys
import time
import json
import random
import socket
import smtplib
import logging
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
import dns.resolver
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

from email_templates import clean_company_name_for_email

socket.setdefaulttimeout(15)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("batch_campaign_500.log", mode="a", encoding="utf-8")
    ]
)

EXCEL_FILE = "Ahmedabad_500_Tech_Companies.xlsx"
JSON_FILE = "Ahmedabad_500_Tech_Companies.json"
CONFIG_FILE = "email_config.json"
STATE_FILE = "campaign_500_state.json"

ROLE_CONFIGS = {
    "Data Analyst & BI": {
        "resume_pdf": "Developer_Data_Analyst_Resume.pdf",
        "subject_prefix": "Application: Data Analyst / BI Trainee (Immediate Joiner / Full-Time)",
        "role_name": "Data Analytics & Business Intelligence",
        "tech_summary": "Python (Pandas, NumPy, Scikit-Learn), Advanced SQL, Power BI, Tableau, Advanced Excel, Web Scraping & EDA."
    },
    "Software & Web Development": {
        "resume_pdf": "Developer_Python_Backend_Resume.pdf",
        "subject_prefix": "Application: Python & Backend Developer Intern (Immediate Joiner / Full-Time)",
        "role_name": "Python & Software / Backend Engineering",
        "tech_summary": "Python, Django, Django REST Framework, PostgreSQL/MySQL, Docker, Nginx, Linux Server Administration & REST APIs."
    },
    "Python & Backend Developer": {
        "resume_pdf": "Developer_Python_Backend_Resume.pdf",
        "subject_prefix": "Application: Python & Backend Developer Intern (Immediate Joiner / Full-Time)",
        "role_name": "Python & Backend Engineering",
        "tech_summary": "Python, Django, Django REST Framework, PostgreSQL/MySQL, Docker, Nginx, Linux Server Administration & REST APIs."
    },
    "DevOps & Cloud Engineer": {
        "resume_pdf": "Developer_DevOps_Cloud_Resume.pdf",
        "subject_prefix": "Application: DevOps & Cloud Infrastructure Intern (Immediate Joiner / Full-Time)",
        "role_name": "DevOps & Cloud Infrastructure",
        "tech_summary": "Linux (Ubuntu Administration), Docker, Docker Compose, AWS Fundamentals (EC2, S3, IAM), Bash Scripting & Nginx."
    },
    "AI / ML & GenAI": {
        "resume_pdf": "Developer_AI_ML_Resume.pdf",
        "subject_prefix": "Application: AI / ML & Generative AI Intern (Immediate Joiner / Full-Time)",
        "role_name": "AI / Machine Learning & Generative AI",
        "tech_summary": "Scikit-Learn, NLP (NLTK, TF-IDF), RAG Architecture, LLM Workflows, Google Gemini API, Knowledge Graphs & Streamlit."
    }
}

MX_CACHE = {}

def check_mx_validity(domain):
    if domain in MX_CACHE:
        return MX_CACHE[domain]
    try:
        resolver = dns.resolver.Resolver()
        resolver.timeout = 2.5
        resolver.lifetime = 2.5
        answers = resolver.resolve(domain, 'MX')
        if answers:
            MX_CACHE[domain] = True
            return True
    except Exception:
        pass
    MX_CACHE[domain] = False
    return False

def generate_custom_email(company_name, role_track):
    cfg_role = ROLE_CONFIGS.get(role_track, ROLE_CONFIGS["Software & Web Development"])
    clean_comp = clean_company_name_for_email(company_name)
    
    subject = f"{cfg_role['subject_prefix']} | Full Stack / Python Developer – Ahmedabad"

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
    <p>Hi Team {clean_comp},</p>

    <p>I hope this email finds you well. I am writing to express my strong interest in joining the engineering team at <strong>{clean_comp}</strong> in Ahmedabad for <strong>{cfg_role['role_name']}</strong> positions (available immediately for 6-Month Internship / Trainee or Full-Time entry-level roles).</p>

    <div class="highlight-card">
      <p><strong>Candidate:</strong> Full Stack / Python Developer</p>
      <p><strong>Location:</strong> Ahmedabad, Gujarat (Local Resident)</p>
      <p><strong>Education:</strong> B.Tech in Computer Science &amp; Engineering, Rai University</p>
      <p><strong>Target Role:</strong> {cfg_role['role_name']} Trainee / Junior Engineer</p>
      <p><strong>Availability:</strong> Immediate Joiner (Full-time / In-office / Hybrid in Ahmedabad)</p>
    </div>

    <p>I have built practical, hands-on experience through project execution:</p>

    <div class="key-points">
      <ul>
        <li><strong>Core Tech Stack:</strong> {cfg_role['tech_summary']}</li>
        <li><strong>Agile Team Fit:</strong> Quick learner, comfortable taking ownership of tasks, and excited to build real-world software products.</li>
        <li><strong>Engineering Discipline:</strong> Strong command of Linux terminal, Git/GitHub version control, Dockerized environments, and clean modular code.</li>
      </ul>
    </div>

    <p>I have attached my tailored ATS-compliant single-page resume (<strong>{cfg_role['resume_pdf']}</strong>) for your review. You can also explore my portfolio and code repositories here:</p>

    <p style="margin: 12px 0 16px 0;">
      🔗 <strong>LinkedIn:</strong> <a href="https://www.linkedin.com/in/your-profile/">linkedin.com/in/abhishek-vishwakarma</a><br>
      💻 <strong>GitHub:</strong> <a href="https://github.com/your-github-profile">github.com/vishwabhishek</a>
    </p>

    <p>I would welcome the opportunity for a brief conversation to discuss how my technical skills can contribute to your team at <strong>{clean_comp}</strong>.</p>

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
Hi Team {clean_comp},

I hope this email finds you well. I am reaching out to express my strong interest in joining your team in Ahmedabad for {cfg_role['role_name']} opportunities (open for 6-Month Internship / Trainee or Full-Time entry-level roles).

Candidate Details:
- Name: Full Stack / Python Developer (Ahmedabad Resident)
- Education: B.Tech in CSE, Rai University
- Target Role: {cfg_role['role_name']} Trainee
- Availability: Immediate Joiner (Onsite / Hybrid in Ahmedabad)

Technical Strengths:
- Domain Stack: {cfg_role['tech_summary']}
- Engineering: Linux Administration, Docker, Git Workflows, Clean Modular Coding

Attached is my ATS resume ({cfg_role['resume_pdf']}).
LinkedIn: https://www.linkedin.com/in/your-profile/
GitHub: https://github.com/your-github-profile

I look forward to the possibility of discussing how I can add value to {clean_comp}.

Best regards,
Full Stack / Python Developer
Phone: +91 9876543210
Email: your_email@example.com
"""

    return subject, html_content, text_content, cfg_role["resume_pdf"]

def send_smtp_email_standalone(sender_email, app_password, recipient_email, subject, html_content, text_content, resume_pdf):
    msg = MIMEMultipart("mixed")
    msg["From"] = f"Full Stack / Python Developer <{sender_email}>"
    msg["To"] = recipient_email
    msg["Subject"] = subject

    alt_part = MIMEMultipart("alternative")
    alt_part.attach(MIMEText(text_content, "plain", "utf-8"))
    alt_part.attach(MIMEText(html_content, "html", "utf-8"))
    msg.attach(alt_part)

    if resume_pdf and os.path.exists(resume_pdf):
        with open(resume_pdf, "rb") as f:
            pdf_part = MIMEApplication(f.read(), _subtype="pdf")
            pdf_part.add_header("Content-Disposition", f"attachment; filename={os.path.basename(resume_pdf)}")
            msg.attach(pdf_part)

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=12) as server:
        server.login(sender_email, app_password)
        server.sendmail(sender_email, recipient_email, msg.as_string())
    return True

def update_excel_record(company_name, status_text, sent_time, resume_used):
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
        thin_border = Border(
            left=Side(style='thin', color='D9E2EC'), right=Side(style='thin', color='D9E2EC'),
            top=Side(style='thin', color='D9E2EC'), bottom=Side(style='thin', color='D9E2EC')
        )

        ws_all = wb["All Ahmedabad Tech (500+)"]
        
        # Ensure log headers exist
        if ws_all.cell(3, 12).value != "Outreach Status":
            ws_all.cell(3, 12, value="Outreach Status").font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            ws_all.cell(3, 12).fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            ws_all.cell(3, 12).alignment = Alignment(horizontal="center", vertical="center")
            ws_all.column_dimensions["L"].width = 24

            ws_all.cell(3, 13, value="Sent Timestamp").font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            ws_all.cell(3, 13).fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            ws_all.cell(3, 13).alignment = Alignment(horizontal="center", vertical="center")
            ws_all.column_dimensions["M"].width = 24

            ws_all.cell(3, 14, value="Attached Resume").font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            ws_all.cell(3, 14).fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            ws_all.cell(3, 14).alignment = Alignment(horizontal="center", vertical="center")
            ws_all.column_dimensions["N"].width = 36

        for r in range(4, ws_all.max_row + 1):
            cname = ws_all.cell(r, 2).value
            if cname and str(cname).strip().lower() == company_name.strip().lower():
                c_stat = ws_all.cell(r, 12, value=status_text)
                c_stat.fill = green_fill if "Sent" in status_text else yellow_fill
                c_stat.alignment = Alignment(horizontal="center", vertical="center")
                
                c_time = ws_all.cell(r, 13, value=sent_time)
                c_time.alignment = Alignment(horizontal="center", vertical="center")

                c_res = ws_all.cell(r, 14, value=resume_used)
                c_res.alignment = Alignment(horizontal="left", vertical="center")

                for col in range(12, 15):
                    ws_all.cell(r, col).border = thin_border
                break

        wb.save(EXCEL_FILE)
    except Exception as e:
        logging.warning(f"Error updating Excel record for {company_name}: {e}")

def run_campaign_batches(batch_size=15, max_batches=None):
    if not os.path.exists(JSON_FILE) or not os.path.exists(CONFIG_FILE):
        logging.error(f"Cannot find {JSON_FILE} or {CONFIG_FILE}")
        return

    with open(CONFIG_FILE, "r") as f:
        cfg = json.load(f)

    with open(JSON_FILE, "r", encoding="utf-8") as f:
        companies = json.load(f)

    sender_email = cfg["sender_email"]
    app_password = cfg["app_password"].replace(" ", "")

    # Load Campaign State
    state = {"sent_indices": [], "last_batch": 0, "total_sent": 0}
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as sf:
                state = json.load(sf)
        except Exception:
            pass

    sent_indices = set(state.get("sent_indices", []))
    remaining = [i for i, c in enumerate(companies) if i not in sent_indices]

    logging.info(f"Loaded campaign state: {len(sent_indices)} processed so far, {len(remaining)} remaining.")

    if not remaining:
        logging.info("All companies have already been processed!")
        return

    batch_num = state.get("last_batch", 0) + 1
    batches_run = 0

    while remaining:
        if max_batches and batches_run >= max_batches:
            logging.info(f"Reached specified max batches limit ({max_batches}). Stopping.")
            break

        current_batch_indices = remaining[:batch_size]
        remaining = remaining[batch_size:]
        batches_run += 1

        logging.info(f"\n" + "=" * 70)
        logging.info(f"🚀 EXECUTING BATCH #{batch_num} ({len(current_batch_indices)} Targets)")
        logging.info("=" * 70)

        batch_success = 0
        batch_skipped = 0

        for seq_idx, comp_idx in enumerate(current_batch_indices, 1):
            comp = companies[comp_idx]
            cname = comp["company_name"]
            track = comp["role_track"]
            email = comp["target_email"]
            domain = comp.get("domain", email.split('@')[-1])

            logging.info(f"[{seq_idx}/{len(current_batch_indices)}] Preparing outreach for: {cname} ({track}) -> {email}...")

            # Domain MX Pre-Validation with strict 2.5s timeout
            if not check_mx_validity(domain):
                logging.warning(f"  ⚠️ Domain '{domain}' has no valid MX records. Skipping to preserve sender score.")
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                update_excel_record(cname, "Skipped (No Active MX)", now_str, "-")
                sent_indices.add(comp_idx)
                batch_skipped += 1
                continue

            # Generate role-matched email & resume
            subject, html_body, text_body, resume_pdf = generate_custom_email(cname, track)

            # Send Email with standalone connection & strict 12s socket timeout
            try:
                send_smtp_email_standalone(
                    sender_email=sender_email,
                    app_password=app_password,
                    recipient_email=email,
                    subject=subject,
                    html_content=html_body,
                    text_content=text_body,
                    resume_pdf=resume_pdf
                )
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                logging.info(f"  ✅ Sent successfully to {cname} ({email}) with {resume_pdf}!")
                update_excel_record(cname, "Sent (Delivered)", now_str, resume_pdf)
                batch_success += 1
            except Exception as e:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                err_msg = str(e)
                logging.error(f"  ❌ Failed to send to {cname}: {err_msg}")
                update_excel_record(cname, f"Failed ({err_msg[:30]})", now_str, resume_pdf)

            sent_indices.add(comp_idx)

            # Update State in real time
            state["sent_indices"] = list(sent_indices)
            state["last_batch"] = batch_num
            state["total_sent"] = state.get("total_sent", 0) + (1 if batch_success else 0)
            with open(STATE_FILE, "w", encoding="utf-8") as sf:
                json.dump(state, sf, indent=2)

            # Jitter delay between emails (4 to 7 seconds)
            if seq_idx < len(current_batch_indices):
                delay = random.uniform(4.0, 7.0)
                time.sleep(delay)

        logging.info(f"\n📊 BATCH #{batch_num} COMPLETE: {batch_success} Sent | {batch_skipped} Skipped | Total Processed: {len(sent_indices)} / {len(companies)}")
        batch_num += 1

        # Pause between batches (10 seconds)
        if remaining and (not max_batches or batches_run < max_batches):
            logging.info("Pausing 10 seconds before launching next batch chunk...\n")
            time.sleep(10)

    print("\n" + "=" * 70)
    print(f"CAMPAIGN RUN COMPLETE!")
    print(f"Total Processed Across Run: {len(sent_indices)} / {len(companies)}")
    print(f"Master Excel Updated: {EXCEL_FILE}")
    print("=" * 70 + "\n")

if __name__ == "__main__":
    batch_sz = int(sys.argv[1]) if len(sys.argv) > 1 else 15
    max_b = int(sys.argv[2]) if len(sys.argv) > 2 else None
    run_campaign_batches(batch_size=batch_sz, max_batches=max_b)
