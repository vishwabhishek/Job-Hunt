import os
import smtplib
import json
import logging
from datetime import datetime
import cold_email_engine
from email_templates import clean_company_name_for_email

logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')

CONFIG_FILE = "email_config.json"
RESUME_PDF = "Developer_Data_Analyst_Resume.pdf"

def send_to_yogesh():
    with open(CONFIG_FILE, "r") as f:
        cfg = json.load(f)

    sender_email = cfg["sender_email"]
    app_password = cfg["app_password"]
    target_email = "yogesh@ustechsolutionsinc.com"
    comp_name = "USTech Solutions"
    recipient_name = "Yogesh"

    subject = "Application: Data Analyst / Business Analyst (Immediate Joiner / Trainee) | Full Stack / Python Developer"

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
    <p>Hi Yogesh,</p>

    <p>I hope this email finds you well. I was directed to forward my application to you regarding <strong>Data Analyst, Business Intelligence, or Analytics opportunities</strong> with the team at <strong>USTech Solutions</strong>.</p>

    <div class="highlight-card">
      <p><strong>Candidate:</strong> Full Stack / Python Developer</p>
      <p><strong>Education:</strong> B.Tech in Computer Science &amp; Engineering, Rai University</p>
      <p><strong>Target Roles:</strong> Data Analyst | Business Analyst | Data Science / AI Intern</p>
      <p><strong>Availability:</strong> Immediate Joiner (Open for 6-Month Internship / Trainee leading to Full-Time)</p>
    </div>

    <p>Throughout my academic training and hands-on projects, I have developed strong practical capabilities across data analysis, SQL querying, and business intelligence:</p>

    <div class="key-points">
      <ul>
        <li><strong>Analytics &amp; Modeling Stack:</strong> Python (Pandas, NumPy, Scikit-Learn, Matplotlib, Seaborn), Advanced SQL, Power BI, Tableau, Advanced Excel.</li>
        <li><strong>Data Engineering &amp; Scraping:</strong> Built automated ETL pipelines, large-scale web scraping systems, and data validation workflows.</li>
        <li><strong>Business Problem Solving:</strong> Experienced in exploratory data analysis (EDA), KPI metrics tracking, statistical modeling, and translating raw data into actionable dashboards.</li>
      </ul>
    </div>

    <p>I have attached my single-page ATS-formatted resume for your review. You can also explore my live code repositories and technical background here:</p>

    <p style="margin: 12px 0 16px 0;">
      🔗 <strong>LinkedIn:</strong> <a href="https://www.linkedin.com/in/your-profile/">linkedin.com/in/abhishek-vishwakarma</a><br>
      💻 <strong>GitHub:</strong> <a href="https://github.com/your-github-profile">github.com/vishwabhishek</a>
    </p>

    <p>I would welcome the opportunity to discuss how my analytical skills and dedication can support the USTech Solutions team. Thank you for your time and consideration.</p>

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
Hi Yogesh,

I hope this email finds you well. I was directed to forward my application to you regarding Data Analyst, Business Intelligence, or Analytics opportunities with the team at USTech Solutions.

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

I would appreciate the chance to discuss how my analytical background can contribute to USTech Solutions.

Best regards,
Full Stack / Python Developer
Phone: +91 9876543210
Email: your_email@example.com
"""

    msg = cold_email_engine.create_email_message(sender_email, cfg["sender_name"], target_email, subject, html_content, text_content, RESUME_PDF)

    server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
    server.login(sender_email, app_password)
    cold_email_engine.send_single_email(server, sender_email, target_email, msg)
    server.quit()

    logging.info(f"✅ Successfully delivered application directly to Yogesh at USTech Solutions ({target_email})!")

if __name__ == "__main__":
    send_to_yogesh()
