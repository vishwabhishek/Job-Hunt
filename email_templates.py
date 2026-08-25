import re

def clean_company_name_for_email(name):
    """
    Cleans Google Maps listing titles into natural, human company names.
    Removes corporate suffixes and tagline spam.
    Example:
    'HData Systems - Data Science & Business Intelligence Company' -> 'HData Systems'
    'SolGuruz - AI-Assisted Custom Software Development Company' -> 'SolGuruz'
    'Infusion Analysts A Software Development Company' -> 'Infusion Analysts'
    """
    if not name:
        return "your team"
    
    # 1. Split by dash, pipe, colon, or brackets
    clean = re.split(r'\s*[-|–—:\[{(]\s*', name)[0].strip()
    
    # 2. Remove common corporate suffixes
    clean = re.sub(r'\b(Pvt\.?\s*Ltd\.?|Private\s+Limited|LLP|Inc\.?|L\.L\.C\.?|Ltd\.?)\b', '', clean, flags=re.I).strip()
    
    # 3. Remove generic descriptors at the end
    clean = re.sub(r'\s+(A\s+)?(Software Development|IT Services|Data Entry|Web Development)\s+(Company|Firm|Agency)?', '', clean, flags=re.I).strip()
    
    clean = clean.rstrip(' ,.-')
    return clean if clean else name

def get_cold_email_content(company_name, recipient_name=None, role_type="Internship"):
    """
    Returns a high-impact, recruiter-optimized cold email body and subject line.
    Directly highlights internship availability, location (Ahmedabad), and key technical stack.
    """
    cleaned_name = clean_company_name_for_email(company_name)
    greeting = f"Hi Team {cleaned_name}," if not recipient_name else f"Hi {recipient_name},"

    # Descriptive, high-converting subject line
    subject = f"Application: Data Analyst Intern (6-Month Trainee / Full-Time) | Full Stack / Python Developer – Ahmedabad"
    
    # HTML formatted email body with a clean summary header box
    body_html = f"""
    <html>
    <body style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif; font-size: 14px; color: #222222; line-height: 1.55;">
        <p>{greeting}</p>

        <p>I am actively seeking a <strong>Data Analyst / Business Analyst Internship (or 6-Month Trainee role leading to Full-Time conversion)</strong> at <strong>{cleaned_name}</strong> in Ahmedabad, and I would love to contribute to your analytics and data projects.</p>

        <div style="background-color: #f4f6f8; border-left: 4px solid #102a43; padding: 10px 14px; margin: 14px 0; border-radius: 3px;">
            <p style="margin: 0 0 5px 0; font-size: 13.5px;"><strong>📌 Candidate Profile:</strong> Final Year B.Tech CSE (Rai University, Ahmedabad • CGPA: 7.42)</p>
            <p style="margin: 0 0 5px 0; font-size: 13.5px;"><strong>🛠️ Core Tech Stack:</strong> SQL (PostgreSQL, MySQL), Python (Pandas, NumPy, Scikit-Learn), Power BI, Tableau, Advanced Excel, Web Scraping</p>
            <p style="margin: 0; font-size: 13.5px;"><strong>📍 Location & Availability:</strong> Based in Ahmedabad • Available for Immediate Onboarding</p>
        </div>

        <p>During my academic and project work, I have built practical end-to-end data pipelines and analytics solutions, including:</p>
        <ul style="padding-left: 20px; margin-bottom: 14px;">
            <li><strong>Data Extraction, Cleaning & SQL:</strong> Complex querying, ETL pipelines, and data modeling across relational and NoSQL databases.</li>
            <li><strong>Business Intelligence & Reporting:</strong> Interactive KPI dashboards with dynamic drill-downs and DAX measures in Power BI & Tableau.</li>
            <li><strong>Predictive Analytics:</strong> End-to-end Machine Learning models (Customer Churn Prediction, SMS Spam NLP Classifier) with EDA and statistical evaluation.</li>
        </ul>

        <p>My resume is attached for your review. You can also explore my live code and profiles here:<br/>
        🔗 <strong>LinkedIn:</strong> <a href="https://www.linkedin.com/in/your-profile/" style="color: #0052cc;">linkedin.com/in/abhishek-vishwakarma</a><br/>
        🔗 <strong>GitHub:</strong> <a href="https://github.com/your-github-profile" style="color: #0052cc;">github.com/vishwabhishek</a>
        </p>

        <p>I would appreciate the opportunity for a brief conversation or interview to discuss how I can add immediate value to {cleaned_name}.</p>

        <p style="margin-top: 22px;">
            Best regards,<br/>
            <strong>Full Stack / Python Developer</strong><br/>
            📍 Ahmedabad, India<br/>
            📞 +91 9876543210<br/>
            📧 <a href="mailto:your_email@example.com" style="color: #222222;">your_email@example.com</a>
        </p>
    </body>
    </html>
    """

    # Plain text version for standard email clients
    body_text = f"""{greeting}

I am actively seeking a Data Analyst / Business Analyst Internship (or 6-Month Trainee role leading to Full-Time conversion) at {cleaned_name} in Ahmedabad, and I would love to contribute to your analytics and data projects.

--- CANDIDATE SUMMARY ---
• Profile: Final Year B.Tech CSE (Rai University, Ahmedabad • CGPA: 7.42)
• Core Tech Stack: SQL (PostgreSQL, MySQL), Python (Pandas, NumPy, Scikit-Learn), Power BI, Tableau, Advanced Excel, Web Scraping
• Location & Availability: Based in Ahmedabad • Available for Immediate Onboarding
-------------------------

During my academic and project work, I have built practical end-to-end data pipelines and analytics solutions, including:
- Data Extraction, Cleaning & SQL: Complex querying, ETL pipelines, and data modeling across relational and NoSQL databases.
- Business Intelligence & Reporting: Interactive KPI dashboards with dynamic drill-downs and DAX measures in Power BI & Tableau.
- Predictive Analytics: End-to-end Machine Learning models (Customer Churn Prediction, SMS Spam NLP Classifier) with EDA and statistical evaluation.

My resume is attached for your review. You can also explore my live code and profiles here:
- LinkedIn: https://www.linkedin.com/in/your-profile/
- GitHub: https://github.com/your-github-profile

I would appreciate the opportunity for a brief conversation or interview to discuss how I can add immediate value to {cleaned_name}.

Best regards,
Full Stack / Python Developer
Ahmedabad, India | +91 9876543210 | your_email@example.com
"""

    return subject, body_html, body_text
