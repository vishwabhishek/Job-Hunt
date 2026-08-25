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
        logging.FileHandler("multi_role_router.log", mode="a", encoding="utf-8")
    ]
)

EXCEL_FILE = "Ahmedabad_Startup_Tech_Directory.xlsx"
JSON_FILE = "Ahmedabad_Startup_Tech_Directory.json"

ROLE_CONFIGS = {
    "Data Analyst & BI": {
        "resume_pdf": "Developer_Data_Analyst_Resume.pdf",
        "subject_prefix": "Application: Data Analyst / BI Trainee (Immediate Joiner / Full-Time)",
        "role_name": "Data Analytics & Business Intelligence",
        "tech_summary": "Python (Pandas, NumPy, Scikit-Learn), Advanced SQL, Power BI, Tableau, Advanced Excel, Automated Web Scraping & EDA."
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

def generate_multi_role_email(company_name, role_track):
    cfg_role = ROLE_CONFIGS.get(role_track, ROLE_CONFIGS["Python & Backend Developer"])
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

    <p>I hope this email finds you well. I am reaching out to express my keen interest in joining your technical team in Ahmedabad for <strong>{cfg_role['role_name']}</strong> opportunities (open for 6-Month Internship / Trainee or Entry-Level Full-Time roles).</p>

    <div class="highlight-card">
      <p><strong>Candidate:</strong> Full Stack / Python Developer</p>
      <p><strong>Location:</strong> Ahmedabad, Gujarat (Local Resident)</p>
      <p><strong>Education:</strong> B.Tech in Computer Science &amp; Engineering, Rai University</p>
      <p><strong>Target Role:</strong> {cfg_role['role_name']} Trainee / Junior Engineer</p>
      <p><strong>Availability:</strong> Immediate Joiner (Flexible for Onsite / Hybrid in Ahmedabad)</p>
    </div>

    <p>Through practical project execution, I have built practical, hands-on experience in building scalable solutions:</p>

    <div class="key-points">
      <ul>
        <li><strong>Core Domain Stack:</strong> {cfg_role['tech_summary']}</li>
        <li><strong>Agile Execution:</strong> Quick to adapt to small, fast-paced teams, taking ownership of tasks from planning to deployment.</li>
        <li><strong>System &amp; Code Quality:</strong> Strong background in Linux command line, Git version control, Dockerized environments, and clean modular code.</li>
      </ul>
    </div>

    <p>I have attached my tailored single-page ATS-compliant resume (<strong>{cfg_role['resume_pdf']}</strong>) for your review. You can also explore my live code repositories and technical background here:</p>

    <p style="margin: 12px 0 16px 0;">
      🔗 <strong>LinkedIn:</strong> <a href="https://www.linkedin.com/in/your-profile/">linkedin.com/in/abhishek-vishwakarma</a><br>
      💻 <strong>GitHub:</strong> <a href="https://github.com/your-github-profile">github.com/vishwabhishek</a>
    </p>

    <p>I would welcome the opportunity to discuss how my technical skills and enthusiasm can add immediate value to the projects at <strong>{clean_comp}</strong>. Thank you for your time.</p>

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

I hope this email finds you well. I am reaching out to express my keen interest in joining your team in Ahmedabad for {cfg_role['role_name']} opportunities (open for 6-Month Internship / Trainee or Entry-Level Full-Time roles).

Profile Summary:
- Candidate: Full Stack / Python Developer (Ahmedabad Resident)
- Education: B.Tech in Computer Science & Engineering, Rai University
- Target Role: {cfg_role['role_name']} Trainee / Junior Engineer
- Availability: Immediate Joiner (Onsite / Hybrid in Ahmedabad)

Technical Strengths:
- Domain Stack: {cfg_role['tech_summary']}
- System & Engineering: Linux Administration, Docker, Git Workflows, Clean Modular Coding
- Agile Mindset: Fast learner, passionate about building products and contributing to agile engineering teams

Attached is my ATS-compliant resume ({cfg_role['resume_pdf']}). You can also review my work:
LinkedIn: https://www.linkedin.com/in/your-profile/
GitHub: https://github.com/your-github-profile

I would appreciate the chance to discuss how I can contribute to {clean_comp}.

Best regards,
Full Stack / Python Developer
Phone: +91 9876543210
Email: your_email@example.com
"""

    return subject, html_content, text_content, cfg_role["resume_pdf"]

def update_startup_excel_status(company_name, status_text):
    if not os.path.exists(EXCEL_FILE):
        return
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
        for s in wb.sheetnames:
            ws = wb[s]
            for r in range(4, ws.max_row + 1):
                cname = ws.cell(r, 2).value
                if cname and str(cname).strip().lower() == company_name.strip().lower():
                    ws.cell(r, 11, value=status_text).fill = green_fill
                    break
        wb.save(EXCEL_FILE)
    except Exception as e:
        logging.warning(f"Failed to update Excel: {e}")

if __name__ == "__main__":
    print("Multi-Role Email Router & Engine initialized successfully.")
    for track in ROLE_CONFIGS:
        subj, html, txt, pdf = generate_multi_role_email("Sample Tech Lab", track)
        print(f"[{track}] -> Resume PDF: {pdf} | Subject: {subj[:60]}...")
