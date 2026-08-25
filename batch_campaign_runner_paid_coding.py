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
import dns.resolver
import openpyxl
from openpyxl.styles import Font, PatternFill

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('paid_coding_outreach.log'),
        logging.StreamHandler()
    ]
)

EXCEL_PATH = "Ahmedabad_Remote_Active_Coding_Internships_Jobs.xlsx"
STATE_FILE = "campaign_paid_coding_state.json"
CONFIG_FILE = "email_config.json"
RESUME_PDF = "Developer_Python_Backend_Resume.pdf"

RESOLVER = dns.resolver.Resolver()
RESOLVER.timeout = 2.0
RESOLVER.lifetime = 2.0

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

def check_domain_mx(domain):
    if not domain or '.' not in domain:
        return False
    try:
        ans = RESOLVER.resolve(domain, 'MX')
        return len(ans) > 0
    except:
        return False

def resolve_company_email(name, existing_email=""):
    if existing_email and '@' in existing_email and not any(existing_email.endswith(ext) for ext in ['.png', '.jpg']):
        return existing_email, existing_email.split('@')[1]
        
    clean = re.sub(r'[^a-zA-Z0-9\s]', '', name).strip().lower()
    parts = clean.split()
    candidates = []
    if len(parts) == 1:
        candidates.extend([f'{parts[0]}.com', f'{parts[0]}.ai', f'{parts[0]}.io', f'{parts[0]}.in', f'{parts[0]}tech.com'])
    elif len(parts) >= 2:
        candidates.extend([
            f'{parts[0]}{parts[1]}.com',
            f'{parts[0]}-{parts[1]}.com',
            f'{parts[0]}.com',
            f'{parts[0]}{parts[1]}.in',
            f'{parts[0]}{parts[1]}.ai',
            f'{parts[0]}{parts[1]}.io',
            f'{parts[0]}tech.com',
            f'{" ".join(parts)}.com'.replace(' ', '')
        ])
        
    for dom in candidates:
        if check_domain_mx(dom):
            return f'careers@{dom}', dom
            
    return None, None

def generate_developer_email_content(job_title, company_name, track):
    subject = f"Application: {job_title} / Python Backend Developer Intern – Full Stack / Python Developer"
    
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

  <p>I am writing to express my strong interest in the <strong>{job_title}</strong> opening (or Python Backend / Software Engineering Trainee roles) at <strong>{company_name}</strong>. I am a final-year Computer Science Engineering student based in Ahmedabad with hands-on development experience in Python, Django REST Framework, database architecture, and asynchronous data processing pipelines.</p>

  <div class="section-box">
    <strong>Core Technical Capabilities &amp; Developer Stack:</strong>
    <ul>
      <li><span class="highlight">Backend Engineering:</span> Python, Django, Django REST Framework, RESTful API Design, Token &amp; Session Authentication, CRUD services.</li>
      <li><span class="highlight">Databases &amp; ORM:</span> PostgreSQL, MySQL, Django ORM, Schema Design, Query Optimization, Database Migrations.</li>
      <li><span class="highlight">Data Processing &amp; ML:</span> Pandas, NumPy, Scikit-learn, Data Cleaning, Exploratory Data Analysis (EDA), Statistical Modeling, Streamlit.</li>
      <li><span class="highlight">Linux &amp; DevOps:</span> Ubuntu Linux, Docker, Docker Compose, AWS Fundamentals (EC2, S3, IAM), Nginx, Git/GitHub.</li>
    </ul>
  </div>

  <p><strong>Relevant Technical Projects:</strong></p>
  <ul>
    <li><strong>Django Backend REST API &amp; Auth Service:</strong> Engineered modular RESTful APIs with token-based user authentication, role management, PostgreSQL relational schemas, and Docker containerization.</li>
    <li><strong>Spam Detection &amp; NLP Classifier:</strong> Built an end-to-end machine learning classifier using Scikit-Learn (TF-IDF vectorization) and deployed an interactive Streamlit UI for real-time model inference.</li>
    <li><strong>Automated Web Scraping &amp; Data Pipeline:</strong> Designed asynchronous Python data extractors handling dynamic JS pages, rate-limiting delays, and automated database synchronization.</li>
  </ul>

  <p>I am an <strong>immediate joiner</strong> and would welcome the opportunity to discuss how my backend and data processing skills can contribute to your engineering initiatives at {company_name}.</p>

  <p>My verified <strong>Python Backend &amp; Software Developer Resume</strong> is attached for your review.</p>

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

I am writing to express my strong interest in the {job_title} opening (or Python Backend / Software Engineering Trainee roles) at {company_name}. I am a final-year Computer Science Engineering student based in Ahmedabad with hands-on development experience in Python, Django REST Framework, database architecture, and asynchronous data processing pipelines.

Core Technical Stack:
• Backend Engineering: Python, Django, Django REST Framework, RESTful API Design, Token & Session Auth, CRUD services.
• Databases & ORM: PostgreSQL, MySQL, Django ORM, Schema Design, Query Optimization, Database Migrations.
• Data Processing & ML: Pandas, NumPy, Scikit-learn, Data Cleaning, EDA, Statistical Modeling, Streamlit.
• Linux & DevOps: Ubuntu Linux, Docker, Docker Compose, AWS Fundamentals (EC2, S3, IAM), Nginx, Git/GitHub.

Key Technical Projects:
• Django Backend REST API & Auth Service: Modular RESTful APIs with token auth, PostgreSQL relational schemas, and Docker.
• Spam Detection & NLP Classifier: Machine learning classifier with Scikit-learn & TF-IDF, deployed with Streamlit UI.
• Automated Web Scraping & Ingestion Engine: Asynchronous Python data extractors handling dynamic JS pages and database sync.

I am an immediate joiner and would welcome the opportunity to discuss how my backend and data processing skills can contribute to {company_name}.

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

def run_batch(batch_size=15):
    config = load_config()
    state = load_state()
    
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb['All Paid Developer Openings']
    
    with open('Ahmedabad_Remote_Paid_Coding_Jobs.json', 'r') as f:
        jobs = json.load(f)
        
    sent_indices = set(state.get("sent_indices", []))
    candidates = [j for i, j in enumerate(jobs, 1) if i not in sent_indices]
    
    logging.info(f"=== STARTING PAID DEVELOPER CAMPAIGN BATCH (Size: {batch_size}) ===")
    logging.info(f"Total Sent So Far: {len(sent_indices)} / {len(jobs)} | Pending: {len(candidates)}")
    
    if not candidates:
        logging.info("🎉 All paid developer jobs have been applied to / processed!")
        return
        
    current_batch = candidates[:batch_size]
    batch_success = 0
    
    for job in current_batch:
        idx = jobs.index(job) + 1
        comp_name = job.get('company_name', '').strip()
        job_title = job.get('title', 'Python Backend Developer').strip()
        track = job.get('core_track', 'Python & Backend Engineering')
        
        email, domain = resolve_company_email(comp_name, job.get('hr_email', ''))
        
        if not email or '@' not in email:
            logging.warning(f"[{idx}] Could not resolve verified email for {comp_name}. Marking for Direct 1-Click Portal Apply.")
            row_idx = idx + 1
            ws.cell(row=row_idx, column=12, value="Direct Portal 1-Click Link Active")
            sent_indices.add(idx)
            state["sent_indices"] = list(sent_indices)
            save_state(state)
            wb.save(EXCEL_PATH)
            continue
            
        subject, html_body, plain_body = generate_developer_email_content(job_title, comp_name, track)
        
        logging.info(f"[{idx}/{len(jobs)}] Sending application to {comp_name} ({email}) for '{job_title}'...")
        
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
            
            # Update Excel
            ws.cell(row=row_idx, column=10, value=f"https://{domain}" if domain else "Available via Portal")
            ws.cell(row=row_idx, column=11, value=email)
            cell = ws.cell(row=row_idx, column=12, value=f"Sent ({timestamp})")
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
            
            # Jitter delay
            delay = random.uniform(14, 25)
            logging.info(f"  Sleeping {delay:.1f}s...")
            time.sleep(delay)
            
        except Exception as e:
            logging.error(f"  ❌ Failed sending to {email}: {e}")
            
    logging.info(f"=== BATCH FINISHED: {batch_success}/{len(current_batch)} Applications Successfully Dispatched ===")

if __name__ == '__main__':
    run_batch(batch_size=15)
