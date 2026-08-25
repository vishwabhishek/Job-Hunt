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
from email_intelligence_engine import EmailIntelligenceEngine, is_valid_syntax

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('safe_dispatcher.log'),
        logging.StreamHandler()
    ]
)

CONFIG_FILE = "email_config.json"
BLACKLIST_FILE = "bounced_emails_blacklist.json"
RESUME_PDF = "Developer_Python_Backend_Resume.pdf"

def load_config():
    with open(CONFIG_FILE, 'r') as f:
        return json.load(f)

def load_blacklist():
    if os.path.exists(BLACKLIST_FILE):
        with open(BLACKLIST_FILE, 'r') as f:
            return set(json.load(f).keys())
    return set()

def send_verified_application(recipient_email, company_name, job_title, custom_pitch, excel_path, row_idx, col_idx):
    config = load_config()
    blacklist = load_blacklist()
    
    clean_target = recipient_email.strip().lower()
    
    # SAFETY GATE 1: Blacklist check
    if clean_target in blacklist:
        logging.warning(f"🚫 BLOCKED: {clean_target} is in Bounced Blacklist. Skipping to protect Gmail quota.")
        return False, "Blocked by Blacklist"
        
    # SAFETY GATE 2: Syntax check
    if not is_valid_syntax(clean_target):
        logging.warning(f"🚫 BLOCKED: {clean_target} has invalid format or dummy pattern.")
        return False, "Invalid Syntax"
        
    engine = EmailIntelligenceEngine()
    ver_res = engine.verify_email(clean_target)
    
    # SAFETY GATE 3: Pre-send Deliverability
    if not ver_res['deliverable']:
        logging.warning(f"🚫 BLOCKED: {clean_target} failed deliverability check: {ver_res['reason']}.")
        return False, ver_res['reason']

    subject = f"Application: {job_title} – Full Stack / Python Developer ({company_name})"
    
    html_body = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body {{ font-family: 'Helvetica Neue', Helvetica, Arial, sans-serif; font-size: 14.5px; line-height: 1.6; color: #222222; margin: 0; padding: 0; }}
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

  <p>I am writing to express my strong interest in entry-level <strong>{job_title}</strong> (or Python Backend / Software Engineering Trainee roles) at <strong>{company_name}</strong>. I am a final-year Computer Science Engineering student based in Ahmedabad with hands-on development experience in Python, Django REST Framework, database architecture (PostgreSQL/SQL), and data processing pipelines.</p>

  <div class="section-box">
    <strong>Technical Foundation &amp; Core Capabilities:</strong>
    <ul>
      <li><span class="highlight">Backend &amp; APIs:</span> Python, Django, Django REST Framework, RESTful API Design, Token &amp; Session Auth, CRUD services.</li>
      <li><span class="highlight">Databases &amp; ORM:</span> PostgreSQL, MySQL, Django ORM, Schema Design, Query Optimization, Database Migrations.</li>
      <li><span class="highlight">Data Processing &amp; ML:</span> Pandas, NumPy, Scikit-learn, Exploratory Data Analysis (EDA), Statistical Modeling, Streamlit.</li>
      <li><span class="highlight">Linux &amp; DevOps:</span> Ubuntu Linux, Docker, Docker Compose, AWS Fundamentals (EC2, S3, IAM), Nginx, Git/GitHub.</li>
    </ul>
  </div>

  <p><strong>About Me:</strong></p>
  <ul>
    <li><strong>Fast Learner &amp; Adaptable:</strong> Pick up company-specific tech stacks, internal tooling, and business logic rapidly with structured discipline.</li>
    <li><strong>Immediate Joiner:</strong> Based locally in Ahmedabad, available for immediate onboarding for on-site, hybrid, or remote developer roles.</li>
  </ul>

  <p>My verified <strong>Python Backend &amp; Software Developer Resume</strong> is attached for your review. I would welcome the opportunity to discuss how my programming foundation can benefit your engineering team at {company_name}.</p>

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

I am writing to express my strong interest in entry-level {job_title} at {company_name}. I am a final-year Computer Science Engineering student based in Ahmedabad with hands-on development experience in Python, Django REST Framework, database architecture (PostgreSQL/SQL), and data processing pipelines.

Core Capabilities:
• Backend & APIs: Python, Django, Django REST Framework, RESTful API Design, Token & Session Auth.
• Databases & ORM: PostgreSQL, MySQL, Django ORM, Schema Design, Query Optimization.
• Data Processing & ML: Pandas, NumPy, Scikit-learn, EDA, Statistical Modeling, Streamlit.
• Linux & DevOps: Ubuntu Linux, Docker, Docker Compose, AWS Fundamentals, Git/GitHub.

About Me:
• Fast Learner & Adaptable: Pick up company-specific tech stacks and business logic rapidly.
• Immediate Joiner: Based locally in Ahmedabad, available for immediate onboarding.

My verified Python Backend Resume is attached.

Best regards,
Full Stack / Python Developer
Phone: +91 9876543210 | Email: your_email@example.com
LinkedIn: https://www.linkedin.com/in/your-profile/
GitHub: https://github.com/your-github-profile
"""

    msg = MIMEMultipart("mixed")
    msg["From"] = f"Full Stack / Python Developer <{config['sender_email']}>"
    msg["To"] = clean_target
    msg["Subject"] = subject
    msg["Reply-To"] = config['sender_email']

    msg_alt = MIMEMultipart("alternative")
    msg_alt.attach(MIMEText(plain_body, "plain", "utf-8"))
    msg_alt.attach(MIMEText(html_body, "html", "utf-8"))
    msg.attach(msg_alt)

    with open(RESUME_PDF, "rb") as f:
        part = MIMEBase("application", "pdf")
        part.set_payload(f.read())
        encoders.encode_base64(part)
        part.add_header(
            "Content-Disposition",
            f"attachment; filename=\"Developer_Python_Backend_Resume.pdf\"",
        )
        msg.attach(part)

    context = ssl.create_default_context()
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context, timeout=30) as server:
        server.login(config['sender_email'], config['app_password'])
        server.sendmail(config['sender_email'], clean_target, msg.as_string())

    logging.info(f"✅ 100% VERIFIED DELIVERY: Sent to {clean_target} at {company_name}")
    return True, f"Delivered ({ver_res['provider']})"
