import json
import logging
import os
import random
import re
import smtplib
import ssl
import time
from datetime import datetime
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email import encoders
import openpyxl
from openpyxl.styles import Font, PatternFill

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('pharma_expo_outreach.log'),
        logging.StreamHandler()
    ]
)

DATA_FILE = "PharmaTech_Expo_Ahmedabad_2026_Directory.json"
EXCEL_PATH = "PharmaTech_Expo_Ahmedabad_2026_Directory.xlsx"
STATE_FILE = "campaign_pharma_expo_state.json"
CONFIG_FILE = "email_config.json"
RESUME_PDF = "Developer_Python_Backend_Resume.pdf"

def load_config():
    with open(CONFIG_FILE, 'r') as f:
        return json.load(f)

def load_state():
    if os.path.exists(STATE_FILE):
        with open(STATE_FILE, 'r') as f:
            return json.load(f)
    return {"sent_indices": [], "total_sent": 0, "last_updated": None}

def save_state(state):
    with open(STATE_FILE, 'w') as f:
        json.dump(state, f, indent=2)

def generate_pharma_email(company_name, sector, tech_use_case):
    subject = f"Application: Software / Python Developer Trainee & Data Analytics – Full Stack / Python Developer ({company_name})"
    
    html_body = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body {{ font-family: 'Helvetica Neue', Helvetica, Arial, sans-serif; font-size: 14.5px; line-height: 1.6; color: #222222; background-color: #ffffff; margin: 0; padding: 0; }}
  .container {{ max-width: 650px; margin: 0 auto; padding: 20px; }}
  .highlight {{ color: #0b3c5d; font-weight: 600; }}
  .section-box {{ background-color: #f8fafc; border-left: 3.5px solid #0b3c5d; padding: 12px 16px; margin: 15px 0; border-radius: 0 4px 4px 0; }}
  ul {{ margin: 6px 0; padding-left: 20px; }}
  li {{ margin-bottom: 5px; }}
  .footer {{ margin-top: 25px; border-top: 1px solid #e2e8f0; padding-top: 15px; font-size: 13.5px; color: #475569; }}
  .footer a {{ color: #0b3c5d; text-decoration: none; font-weight: 500; }}
</style>
</head>
<body>
<div class="container">
  <p>Dear Hiring Team at <strong>{company_name}</strong>,</p>

  <p>I am writing to express my strong interest in entry-level <strong>Software Engineering, Python Developer Trainee, or Data Analytics</strong> opportunities at <strong>{company_name}</strong>. Having followed your specialized focus in <em>{sector}</em> (featured at PharmaTech Expo 2026), I am enthusiastic about how modern software and automated data pipelines can support your engineering, manufacturing, and quality workflows.</p>

  <div class="section-box">
    <strong>Domain Fit &amp; Technical Capabilities for {company_name}:</strong>
    <ul>
      <li><span class="highlight">Relevant Technical Application:</span> {tech_use_case}</li>
      <li><span class="highlight">Backend Engineering:</span> Python, Django REST Framework, RESTful API Design, PostgreSQL, SQL Query Optimization, Database Migrations.</li>
      <li><span class="highlight">Data &amp; Analytics:</span> Pandas, NumPy, Scikit-learn, Exploratory Data Analysis (EDA), Data Preprocessing, Statistical Modeling, Streamlit.</li>
      <li><span class="highlight">Infrastructure &amp; Systems:</span> Ubuntu Linux, Docker, Docker Compose, Git/GitHub, AWS Fundamentals.</li>
    </ul>
  </div>

  <p><strong>About Me &amp; Mindset:</strong></p>
  <ul>
    <li><strong>Fast Learner &amp; Highly Adaptable:</strong> I pick up new domain architectures, industrial protocols, and internal tooling rapidly through structured documentation and disciplined practice.</li>
    <li><strong>Eager to Build in Pharma Tech:</strong> Extremely keen to understand pharma automation, digital batch records, LIMS data validation, and sensor telemetry systems from day one.</li>
    <li><strong>Immediate Joiner:</strong> Based locally in Ahmedabad, available to join immediately for on-site, hybrid, or full-time trainee roles.</li>
  </ul>

  <p>My verified <strong>Python Backend &amp; Software Developer Resume</strong> is attached for your review. I would welcome the opportunity for a brief conversation to discuss how my programming foundation and passion for technical problem-solving can benefit {company_name}.</p>

  <div class="footer">
    <p style="margin-bottom: 4px;"><strong>Best regards,</strong></p>
    <p style="font-size: 15px; font-weight: bold; color: #0b3c5d; margin: 0 0 4px 0;">Full Stack / Python Developer</p>
    <p style="margin: 0 0 2px 0;">B.Tech in Computer Science &amp; Engineering | Rai University, Ahmedabad</p>
    <p style="margin: 0 0 2px 0;">📞 <strong>Phone:</strong> +91 9876543210 &nbsp;|&nbsp; ✉️ <strong>Email:</strong> <a href="mailto:your_email@example.com">your_email@example.com</a></p>
    <p style="margin: 0;">🔗 <a href="https://www.linkedin.com/in/your-profile/">LinkedIn Profile</a> &nbsp;|&nbsp; 💻 <a href="https://github.com/your-github-profile">GitHub Portfolio</a></p>
  </div>
</div>
</body>
</html>"""

    plain_body = f"""Dear Hiring Team at {company_name},

I am writing to express my strong interest in entry-level Software Engineering, Python Developer Trainee, or Data Analytics opportunities at {company_name}. Having followed your specialized focus in {sector} (featured at PharmaTech Expo 2026), I am enthusiastic about how modern software and automated data pipelines can support your engineering, manufacturing, and quality workflows.

Domain Fit & Technical Capabilities:
• Relevant Technical Application: {tech_use_case}
• Backend Engineering: Python, Django REST Framework, RESTful API Design, PostgreSQL, SQL Query Optimization, Database Migrations.
• Data & Analytics: Pandas, NumPy, Scikit-learn, EDA, Data Preprocessing, Statistical Modeling, Streamlit.
• Infrastructure & Systems: Ubuntu Linux, Docker, Docker Compose, Git/GitHub, AWS Fundamentals.

About Me:
• Fast Learner & Highly Adaptable: I pick up new domain architectures and tooling rapidly with structured discipline.
• Eager to Build in Pharma Tech: Extremely keen to understand pharma automation, digital batch records, and telemetry systems.
• Immediate Joiner: Based locally in Ahmedabad, available to join immediately.

My verified Python Backend & Software Developer Resume is attached.

Best regards,
Full Stack / Python Developer
B.Tech in Computer Science & Engineering | Rai University, Ahmedabad
Phone: +91 9876543210 | Email: your_email@example.com
LinkedIn: https://www.linkedin.com/in/your-profile/
GitHub: https://github.com/your-github-profile
"""
    return subject, html_body, plain_body

def send_email_with_resume(sender_email, app_password, recipient_email, subject, html_body, plain_body, resume_path):
    msg = MIMEMultipart("mixed")
    msg["From"] = f"Full Stack / Python Developer <{sender_email}>"
    msg["To"] = recipient_email
    msg["Subject"] = subject
    msg["Reply-To"] = sender_email

    msg_alt = MIMEMultipart("alternative")
    msg_alt.attach(MIMEText(plain_body, "plain", "utf-8"))
    msg_alt.attach(MIMEText(html_body, "html", "utf-8"))
    msg.attach(msg_alt)

    if os.path.exists(resume_path):
        with open(resume_path, "rb") as f:
            part = MIMEBase("application", "pdf")
            part.set_payload(f.read())
            encoders.encode_base64(part)
            part.add_header(
                "Content-Disposition",
                f"attachment; filename=\"Developer_Python_Backend_Resume.pdf\"",
            )
            msg.attach(part)
    else:
        raise FileNotFoundError(f"Resume PDF not found: {resume_path}")

    context = ssl.create_default_context()
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context, timeout=30) as server:
        server.login(sender_email, app_password)
        server.sendmail(sender_email, recipient_email, msg.as_string())

def run_pharma_batch(batch_size=15):
    config = load_config()
    state = load_state()
    
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb.active
    
    with open(DATA_FILE, 'r') as f:
        companies = json.load(f)
        
    sent_indices = set(state.get("sent_indices", []))
    candidates = [c for c in companies if c["Index"] not in sent_indices]
    
    logging.info(f"=== STARTING PHARMATECH EXPO BATCH (Batch Size: {batch_size}) ===")
    logging.info(f"Total Sent So Far: {len(sent_indices)} / {len(companies)} | Pending: {len(candidates)}")
    
    if not candidates:
        logging.info("🎉 All PharmaTech Expo companies have received applications!")
        return True
        
    current_batch = candidates[:batch_size]
    batch_success = 0
    
    for item in current_batch:
        idx = item["Index"]
        comp_name = item["Company"]
        sector = item["Sector"]
        tech_use_case = item["Technical Use Case & Background"]
        email = item["Verified HR Email"]
        
        subject, html_body, plain_body = generate_pharma_email(comp_name, sector, tech_use_case)
        
        logging.info(f"[{idx}/{len(companies)}] Sending application to {comp_name} ({email})...")
        
        try:
            send_email_with_resume(
                sender_email=config['sender_email'],
                app_password=config['app_password'],
                recipient_email=email,
                subject=subject,
                html_body=html_body,
                plain_body=plain_body,
                resume_path=RESUME_PDF
            )
            
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M")
            row_idx = idx + 1
            
            # Update Excel status
            cell = ws.cell(row=row_idx, column=10, value=f"Sent ({timestamp})")
            cell.fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
            cell.font = Font(color="155724", bold=True)
            
            sent_indices.add(idx)
            state["sent_indices"] = list(sent_indices)
            state["total_sent"] = len(sent_indices)
            state["last_updated"] = timestamp
            save_state(state)
            wb.save(EXCEL_PATH)
            
            batch_success += 1
            logging.info(f"  ✅ Sent successfully! Logged to Excel row {row_idx}")
            
            # Human jitter delay
            delay = random.uniform(15, 24)
            logging.info(f"  Sleeping {delay:.1f}s...")
            time.sleep(delay)
            
        except Exception as e:
            logging.error(f"  ❌ Failed sending to {email}: {e}")
            
    logging.info(f"=== BATCH COMPLETE: {batch_success}/{len(current_batch)} Applications Dispatched ===")
    return len(sent_indices) >= len(companies)

if __name__ == '__main__':
    run_pharma_batch(batch_size=15)
