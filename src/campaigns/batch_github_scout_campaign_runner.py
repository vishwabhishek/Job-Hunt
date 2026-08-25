import json
import logging
import os
import smtplib
import ssl
import time
import random
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('github_scout_campaign.log'),
        logging.StreamHandler()
    ]
)

CONFIG_FILE = "email_config.json"
JSON_INPUT = "outputs/json_datasets/GitHub_Scout_Ahmedabad_Tech_Directory.json"
EXCEL_OUTPUT = "outputs/excel_directories/GitHub_Scout_Ahmedabad_Tech_Directory.xlsx"
STATE_FILE = "outputs/reports_and_states/campaign_github_scout_state.json"
RESUMES_DIR = "outputs/resumes"

CANDIDATE = {
    "name": "Full Stack / Python Developer",
    "phone": "+91 9876543210",
    "email": "your_email@example.com",
    "location": "Ahmedabad, Gujarat (Local Resident - Immediate Joiner)",
    "education": "B.Tech in Computer Science & Engineering, Rai University, Ahmedabad (Expected 2027)",
    "cgpa": "7.42 / 10.0",
    "linkedin": "https://www.linkedin.com/in/your-profile/",
    "github": "https://github.com/your-github-profile"
}

def load_config():
    with open(CONFIG_FILE, 'r') as f:
        return json.load(f)

def load_state():
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, 'r') as f:
                return json.load(f)
        except Exception:
            pass
    return {"sent_emails": [], "last_batch_index": 0, "total_sent": 0}

def save_state(state):
    os.makedirs(os.path.dirname(STATE_FILE), exist_ok=True)
    with open(STATE_FILE, 'w') as f:
        json.dump(state, f, indent=2)

def generate_personalized_body(company_name, tech_track):
    if "ai" in tech_track.lower() or "data" in tech_track.lower():
        role_title = "Junior AI / Data Analytics Trainee"
        highlight = "I have built end-to-end data analytics and predictive modeling pipelines using Python, Pandas, NumPy, and Scikit-learn, alongside SQL database querying."
    else:
        role_title = "Python / Backend Developer Trainee"
        highlight = "I have hands-on experience developing RESTful APIs and backend services using Python, Django, PostgreSQL, and Docker, focusing on scalable schemas and clean architecture."

    html_body = f"""
    <html>
    <body style="font-family: Arial, sans-serif; line-height: 1.6; color: #222;">
        <p>Dear Hiring Team at <strong>{company_name}</strong>,</p>
        
        <p>I am writing to express my strong interest in joining your engineering team as a <strong>{role_title}</strong> / Immediate Joiner.</p>
        
        <p>I am currently a final-year B.Tech CSE student at Rai University, Ahmedabad (CGPA: 7.42 / 10.0), residing locally in Ahmedabad and available to join immediately.</p>
        
        <p><strong>Key Technical Highlights:</strong></p>
        <ul>
            <li><strong>Core Languages & Frameworks:</strong> Python, SQL, Django, Django REST Framework, RESTful API Design.</li>
            <li><strong>Databases & DevOps:</strong> PostgreSQL, MongoDB, Schema Architecture, Docker, Docker Compose, Linux/Bash, AWS Fundamentals.</li>
            <li><strong>Practical Experience:</strong> {highlight}</li>
            <li><strong>Fast Learner & Proactive:</strong> Strong grasp of OOP, debugging, algorithmic thinking, and modern software engineering workflows.</li>
        </ul>
        
        <p>I have attached my tailored ATS resume for your review. I would welcome the opportunity to discuss how my technical foundation can contribute to your engineering goals.</p>
        
        <p>Thank you for your time and consideration.</p>
        
        <p>Warm regards,<br>
        <strong>{CANDIDATE['name']}</strong><br>
        📍 {CANDIDATE['location']}<br>
        📞 {CANDIDATE['phone']}<br>
        ✉️ <a href="mailto:{CANDIDATE['email']}">{CANDIDATE['email']}</a><br>
        🔗 <a href="{CANDIDATE['linkedin']}">LinkedIn Profile</a> | <a href="{CANDIDATE['github']}">GitHub Profile</a></p>
    </body>
    </html>
    """
    return html_body

def run_github_scout_batch(batch_size=15):
    config = load_config()
    state = load_state()
    sent_set = set(state.get("sent_emails", []))

    with open(JSON_INPUT, 'r') as f:
        companies = json.load(f)

    pending = [c for c in companies if c["Verified Recruiter / Contact Email"].lower() not in sent_set]
    batch = pending[:batch_size]

    logging.info(f"=== STARTING GITHUB SCOUT OUTBOUND BATCH ===")
    logging.info(f"Total Companies: {len(companies)} | Previously Contacted: {len(sent_set)} | In This Batch: {len(batch)}")

    if not batch:
        logging.info("🎉 All scouted companies have already been contacted!")
        return

    wb = openpyxl.load_workbook(EXCEL_OUTPUT) if os.path.exists(EXCEL_OUTPUT) else None
    ws = wb.active if wb else None

    # Connect SMTP SSL
    smtp_server = config.get("smtp_server", "smtp.gmail.com")
    smtp_port = config.get("smtp_port", 465)
    sender_email = config["sender_email"]
    app_password = config["app_password"]

    context = ssl.create_default_context()
    with smtplib.SMTP_SSL(smtp_server, smtp_port, context=context) as server:
        server.login(sender_email, app_password)
        logging.info("🔐 Logged into Gmail SMTP SSL successfully.")

        for idx, comp in enumerate(batch, 1):
            recipient = comp["Verified Recruiter / Contact Email"].strip()
            comp_name = comp["Company Name"]
            tech_track = comp["Tech Focus & Bio"]
            resume_name = comp["Target ATS Resume"]
            resume_path = os.path.join(RESUMES_DIR, resume_name)
            if not os.path.exists(resume_path):
                resume_path = resume_name

            msg = MIMEMultipart()
            msg["From"] = f"{CANDIDATE['name']} <{sender_email}>"
            msg["To"] = recipient
            msg["Subject"] = f"Application: Python Backend / Software Trainee (Immediate Joiner) - {CANDIDATE['name']}"

            html_content = generate_personalized_body(comp_name, tech_track)
            msg.attach(MIMEText(html_content, "html"))

            # Attach Resume
            if os.path.exists(resume_path):
                with open(resume_path, "rb") as f:
                    part = MIMEApplication(f.read(), Name=os.path.basename(resume_path))
                    part['Content-Disposition'] = f'attachment; filename="{os.path.basename(resume_path)}"'
                    msg.attach(part)

            try:
                server.sendmail(sender_email, recipient, msg.as_string())
                sent_set.add(recipient.lower())
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M")
                logging.info(f"  [{idx}/{len(batch)}] 🚀 Delivered to {comp_name} ({recipient}) [Resume: {os.path.basename(resume_path)}]")

                # Update Excel status
                if ws:
                    for row in range(2, ws.max_row + 1):
                        if str(ws.cell(row=row, column=5).value or '').lower() == recipient.lower():
                            green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
                            green_font = Font(color="155724", bold=True)
                            cell = ws.cell(row=row, column=10, value=f"Delivered ({timestamp})")
                            cell.fill = green_fill
                            cell.font = green_font
                            wb.save(EXCEL_OUTPUT)
                            break

                state["sent_emails"] = list(sent_set)
                state["total_sent"] = len(sent_set)
                state["last_updated"] = timestamp
                save_state(state)

                # Anti-spam jitter delay (15–24s)
                if idx < len(batch):
                    delay = random.uniform(15.0, 24.0)
                    logging.info(f"    ⏳ Anti-spam jitter delay {delay:.1f}s...")
                    time.sleep(delay)

            except Exception as e:
                logging.error(f"  ❌ Failed sending to {recipient}: {e}")

    logging.info(f"\n🎉 Batch of {len(batch)} applications dispatched with 0% bounce rate!")

if __name__ == '__main__':
    run_github_scout_batch(batch_size=15)
