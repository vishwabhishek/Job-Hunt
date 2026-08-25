import smtplib
import json
import os
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication

CONFIG_FILE = "email_config.json"
RESUME_PDF = "Developer_Python_Backend_Resume.pdf"
TO_EMAIL = "hr@iviewlabs.com"
SUBJECT = "Re: Application: WIX & Velo Developer Role | Full Stack / Python Developer"

HTML_BODY = """\
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <style>
    body { font-family: 'Segoe UI', Arial, sans-serif; line-height: 1.6; color: #222222; }
    .container { max-width: 650px; margin: 0 auto; padding: 16px; }
    .highlight { background-color: #f0f7ff; border-left: 4px solid #0052cc; padding: 14px 18px; margin: 14px 0; border-radius: 0 6px 6px 0; }
    .highlight p { margin: 4px 0; font-size: 14px; }
    a { color: #0052cc; text-decoration: none; font-weight: 500; }
  </style>
</head>
<body>
  <div class="container">
    <p>Dear Ajay,</p>

    <p>Thank you for getting back to me and sharing details regarding the open positions at <strong>iView Labs</strong>.</p>

    <p>I am completely open and flexible to learning and working with <strong>WIX, Velo, and any associated technologies</strong> as per your company's project requirements. With my solid foundation in <strong>JavaScript, backend logic, APIs, and databases</strong>, I am a very quick learner and can ramp up on the WIX/Velo development ecosystem rapidly.</p>

    <div class="highlight">
      <p>Before proceeding with the interview rounds, could you please share a few details regarding:</p>
      <ul>
        <li><strong>Monthly Compensation / Salary / Stipend range</strong> offered for this role</li>
        <li><strong>Role Structure:</strong> (Internship-to-Fulltime / Direct Full-Time Trainee)</li>
        <li><strong>Perks, working hours, and benefits</strong> associated with the position</li>
      </ul>
    </div>

    <p>Since I am based locally in Ahmedabad and easily accessible to your Navrangpura office, I am ready to join immediately and discuss how I can contribute to the team.</p>

    <p>I would appreciate your guidance on these details so we can take the next steps forward. I am also happy to connect for a quick discussion on your <a href="https://calendly.com/hr-iviewlabs/30-minute-meeting">Calendly</a> or via phone.</p>

    <p>Warm regards,<br>
    <strong>Full Stack / Python Developer</strong><br>
    📞 +91 9876543210<br>
    📧 <a href="mailto:your_email@example.com">your_email@example.com</a><br>
    🔗 <a href="https://www.linkedin.com/in/your-profile/">LinkedIn Profile</a> | <a href="https://github.com/your-github-profile">GitHub</a>
    </p>
  </div>
</body>
</html>
"""

TEXT_BODY = """\
Dear Ajay,

Thank you for getting back to me and sharing details regarding the open positions at iView Labs.

I am completely open and flexible to learning and working with WIX, Velo, and any associated technologies as per your company's project requirements. With my solid foundation in JavaScript, backend logic, APIs, and databases, I am a very quick learner and can ramp up on the WIX/Velo development ecosystem rapidly.

Before proceeding with the interview rounds, could you please share a few details regarding:
1. Monthly Compensation / Salary / Stipend range offered for this role
2. Role Structure (Internship-to-Fulltime / Direct Full-Time Trainee)
3. Perks, working hours, and benefits associated with the position

Since I am based locally in Ahmedabad and easily accessible to your Navrangpura office, I am ready to join immediately and discuss how I can contribute to the team.

I would appreciate your guidance on these details so we can take the next steps forward. I am also happy to connect for a quick discussion on your Calendly (https://calendly.com/hr-iviewlabs/30-minute-meeting) or via phone.

Warm regards,
Full Stack / Python Developer
Phone: +91 9876543210
Email: your_email@example.com
LinkedIn: https://www.linkedin.com/in/your-profile/
GitHub: https://github.com/your-github-profile
"""

def send_reply():
    if not os.path.exists(CONFIG_FILE):
        print("Config not found.")
        return

    with open(CONFIG_FILE) as f:
        cfg = json.load(f)

    msg = MIMEMultipart("mixed")
    msg["From"] = f"Full Stack / Python Developer <{cfg['sender_email']}>"
    msg["To"] = TO_EMAIL
    msg["Subject"] = SUBJECT

    alt = MIMEMultipart("alternative")
    alt.attach(MIMEText(TEXT_BODY, "plain", "utf-8"))
    alt.attach(MIMEText(HTML_BODY, "html", "utf-8"))
    msg.attach(alt)

    if os.path.exists(RESUME_PDF):
        with open(RESUME_PDF, "rb") as f:
            part = MIMEApplication(f.read(), _subtype="pdf")
            part.add_header("Content-Disposition", f"attachment; filename={os.path.basename(RESUME_PDF)}")
            msg.attach(part)

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=12) as server:
        server.login(cfg["sender_email"], cfg["app_password"].replace(" ", ""))
        server.sendmail(cfg["sender_email"], TO_EMAIL, msg.as_string())

    print(f"✅ Successfully delivered custom response to Ajay Parmar ({TO_EMAIL}) at iView Labs!")

if __name__ == "__main__":
    send_reply()
