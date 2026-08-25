import asyncio
from playwright.async_api import async_playwright
import os

BASE_CSS = """
@page {
    size: A4;
    margin: 12mm 15mm;
}
* {
    box-sizing: border-box;
    margin: 0;
    padding: 0;
}
body {
    font-family: 'Calibri', 'Helvetica Neue', Arial, sans-serif;
    color: #000000;
    background: #ffffff;
    line-height: 1.28;
    font-size: 9.5pt;
}
.container {
    width: 100%;
}
.header {
    text-align: center;
    border-bottom: 1.5pt solid #000000;
    padding-bottom: 5px;
    margin-bottom: 8px;
}
.name {
    font-size: 16pt;
    font-weight: bold;
    letter-spacing: 0.5px;
    text-transform: uppercase;
}
.tagline {
    font-size: 10.5pt;
    font-weight: bold;
    margin-top: 2px;
    color: #111111;
}
.contact-info {
    font-size: 8.5pt;
    margin-top: 4px;
    color: #222222;
}
.contact-info a {
    color: #000000;
    text-decoration: underline;
}
.section {
    margin-bottom: 7px;
}
.section-title {
    font-size: 10pt;
    font-weight: bold;
    text-transform: uppercase;
    border-bottom: 0.8pt solid #000000;
    padding-bottom: 1.5px;
    margin-bottom: 4px;
    letter-spacing: 0.3px;
}
.summary-text {
    font-size: 9pt;
    text-align: justify;
    line-height: 1.3;
}
.item {
    margin-bottom: 5px;
}
.item-header {
    display: flex;
    justify-content: space-between;
    font-weight: bold;
    font-size: 9.5pt;
}
.item-sub {
    font-size: 8.5pt;
    font-style: italic;
    color: #222222;
    margin-bottom: 2px;
}
ul {
    padding-left: 14px;
    margin-top: 2px;
}
li {
    font-size: 8.8pt;
    margin-bottom: 2px;
    line-height: 1.25;
}
.skills-grid {
    display: grid;
    grid-template-columns: 140px 1fr;
    row-gap: 2.5px;
    font-size: 8.8pt;
}
.skill-category {
    font-weight: bold;
}
"""

def generate_html_template(role_title, summary, skills_dict, projects, cloud_tools, target_roles):
    skills_rows = "".join([f"<div class='skill-category'>{k}:</div><div>{v}</div>" for k, v in skills_dict.items()])
    
    projects_html = ""
    for p in projects:
        bullets = "".join([f"<li>{b}</li>" for b in p['bullets']])
        projects_html += f"""
        <div class="item">
            <div class="item-header">
                <span>{p['title']}</span>
                <span>{p.get('tech', '')}</span>
            </div>
            <ul>{bullets}</ul>
        </div>
        """

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <title>Full Stack / Python Developer - {role_title}</title>
    <style>{BASE_CSS}</style>
</head>
<body>
<div class="container">
    <div class="header">
        <div class="name">Full Stack / Python Developer</div>
        <div class="tagline">{role_title}</div>
        <div class="contact-info">
            Ahmedabad, Gujarat, India &nbsp;|&nbsp; +91 9876543210 &nbsp;|&nbsp; 
            <a href="mailto:your_email@example.com">your_email@example.com</a> &nbsp;|&nbsp; 
            <a href="https://www.linkedin.com/in/your-profile/">LinkedIn</a> &nbsp;|&nbsp; 
            <a href="https://github.com/your-github-profile">GitHub</a>
        </div>
    </div>

    <div class="section">
        <div class="section-title">Professional Summary</div>
        <div class="summary-text">{summary}</div>
    </div>

    <div class="section">
        <div class="section-title">Technical Skills</div>
        <div class="skills-grid">
            {skills_rows}
        </div>
    </div>

    <div class="section">
        <div class="section-title">Key Technical Projects</div>
        {projects_html}
    </div>

    <div class="section">
        <div class="section-title">Cloud, Systems &amp; Developer Tools</div>
        <div class="skills-grid">
            <div class="skill-category">DevOps &amp; Cloud:</div>
            <div>{cloud_tools.get('devops', 'Docker, AWS Fundamentals (EC2, S3, IAM), Linux (Ubuntu), Nginx, Git/GitHub')}</div>
            <div class="skill-category">Developer Tools:</div>
            <div>{cloud_tools.get('tools', 'VS Code, Postman, Linux Terminal, Jupyter Notebook, Streamlit, Git CLI')}</div>
        </div>
    </div>

    <div class="section">
        <div class="section-title">Education</div>
        <div class="item">
            <div class="item-header">
                <span>Bachelor of Technology (B.Tech) – Computer Science &amp; Engineering</span>
                <span>Expected 2027</span>
            </div>
            <div class="item-sub">Rai University, Ahmedabad, Gujarat &nbsp;|&nbsp; CGPA: 7.42 / 10.0</div>
        </div>
    </div>

    <div class="section">
        <div class="section-title">Target Roles &amp; Availability</div>
        <div style="font-size: 8.8pt;">
            <strong>Target Roles:</strong> {target_roles} &nbsp;|&nbsp; <strong>Availability:</strong> Immediate Joiner (Internship / Trainee / Full-Time Entry Level)
        </div>
    </div>
</div>
</body>
</html>
"""

# 1. DATA ANALYST & BI RESUME
data_analyst_html = generate_html_template(
    role_title="DATA ANALYST | BUSINESS INTELLIGENCE | DATA SCIENCE INTERN",
    summary="Results-driven Computer Science Engineering undergraduate with robust hands-on expertise in Python, SQL, Exploratory Data Analysis (EDA), Statistical Modeling, and Business Intelligence dashboarding. Experienced in building automated data cleaning and web scraping pipelines, extracting business metrics, and translating complex datasets into actionable executive insights. Passionate about solving real-world business problems through analytical solutions and AI technologies.",
    skills_dict={
        "Analytics & BI": "Exploratory Data Analysis (EDA), Data Cleaning, Feature Engineering, Data Visualization, Statistical Analysis, KPI Dashboards",
        "Python Libraries": "Pandas, NumPy, Matplotlib, Seaborn, Scikit-Learn, NLTK, Streamlit",
        "Databases & Querying": "SQL (Complex Queries, Joins, Aggregations, Subqueries), PostgreSQL, MySQL, SQLite",
        "Machine Learning": "Supervised Learning, Regression, Classification Models, NLP, Model Evaluation & Metrics",
        "ETL & Web Scraping": "Playwright, BeautifulSoup, Automated Data Extraction, REST APIs, JSON/CSV Normalization"
    },
    projects=[
        {
            "title": "Crime Analytics & Intelligence Platform",
            "tech": "Python, Data Analytics, Pandas, Geospatial Concepts",
            "bullets": [
                "Architected an analytical intelligence platform to evaluate regional crime statistics, trends, and incident clusters.",
                "Engineered automated data preprocessing and feature extraction pipelines across multi-attribute law enforcement datasets.",
                "Designed executive KPI dashboards to visualize high-risk zones, seasonal patterns, and district-level distribution."
            ]
        },
        {
            "title": "Spam Detection & NLP Classification Engine",
            "tech": "Python, Scikit-Learn, NLTK, Streamlit, TF-IDF",
            "bullets": [
                "Developed an end-to-end NLP machine learning classifier for identifying spam SMS/emails with high statistical accuracy.",
                "Implemented text preprocessing (tokenization, stop-word removal, TF-IDF vectorization) and model evaluation matrices.",
                "Deployed an interactive Streamlit analytics dashboard allowing real-time text classification and metric visualization."
            ]
        },
        {
            "title": "AI Product Intelligence & Enrichment Engine (Hackathon)",
            "tech": "Python, ETL Pipelines, Knowledge Graphs, Data Processing",
            "bullets": [
                "Built structured data ingestion and enrichment pipelines to process product catalogs and market intelligence.",
                "Designed data modeling schemas and evaluated entity extraction pipelines for multi-source commercial data."
            ]
        }
    ],
    cloud_tools={
        "devops": "Linux (Ubuntu Server), Docker, AWS (EC2, S3, IAM Fundamentals), Git/GitHub Workflows",
        "tools": "VS Code, Jupyter Notebook, Google AI Studio, Postman, Streamlit, Linux Terminal, Git CLI"
    },
    target_roles="Data Analyst Intern, Python Analyst Trainee, Data Science Intern, Junior Analyst"
)

# 2. PYTHON & BACKEND DEVELOPER RESUME
python_backend_html = generate_html_template(
    role_title="PYTHON DEVELOPER | BACKEND DEVELOPER | SOFTWARE ENGINEER INTERN",
    summary="Passionate Computer Science undergraduate with strong practical skills in Python programming, Django backend framework, REST API development, database architecture, and containerized deployment. Experienced in building secure authentication systems, CRUD services, full-stack web applications, and integrating machine learning backends with clean MVC/MVT architecture. Eager to contribute to high-performance backend engineering teams.",
    skills_dict={
        "Backend & Frameworks": "Python, Django, Django REST Framework, RESTful API Design, CRUD Operations, MVT Architecture, Session & Token Auth",
        "Databases & ORM": "PostgreSQL, MySQL, SQLite, Django ORM, Database Schema Design, Query Optimization, Migrations",
        "Programming & Scripting": "Python (Advanced OOP, Async/Threading concepts), JavaScript, Bash/Shell Scripting",
        "DevOps & Servers": "Docker, Docker Compose, Linux (Ubuntu), Nginx Configuration, Environment Variables, Git/GitHub",
        "Testing & Tools": "Postman API Testing, Pytest Basics, Streamlit, JSON Serialization, Middleware Implementation"
    },
    projects=[
        {
            "title": "Django Backend API & Authentication Service",
            "tech": "Python, Django, Django REST Framework, PostgreSQL, Docker",
            "bullets": [
                "Designed and implemented modular RESTful APIs with token-based user authentication, role management, and input validation.",
                "Structured relational schemas in PostgreSQL using Django ORM with automated migrations and optimized query joins.",
                "Containerized the application stack with Docker and configured Nginx reverse proxy for production deployment."
            ]
        },
        {
            "title": "Spam Classifier REST Service & Web Interface",
            "tech": "Python, Scikit-Learn, Streamlit, NLTK, REST APIs",
            "bullets": [
                "Built an ML-powered backend service using Scikit-Learn for text classification and exposed prediction endpoints.",
                "Engineered TF-IDF vectorization pipelines and wrapped inference logic into clean, reusable Python modules.",
                "Created responsive frontend interface in Streamlit connected to the backend for real-time model interaction."
            ]
        },
        {
            "title": "Automated Web Scraping & Data Ingestion Engine",
            "tech": "Python, Playwright, Asynchronous I/O, Pandas, openpyxl",
            "bullets": [
                "Engineered a resilient, multi-threaded web scraper extracting structured entity data across dynamic JavaScript websites.",
                "Integrated automated data normalization, error handling, rate-limiting delays, and Excel/JSON data sync."
            ]
        }
    ],
    cloud_tools={
        "devops": "Linux (Ubuntu Server), Docker, Docker Compose, AWS EC2, S3, Nginx, Git Workflows",
        "tools": "VS Code, Postman, Linux Terminal, Git CLI, Docker Desktop, PyCharm"
    },
    target_roles="Python Developer Intern, Backend Developer Trainee, Software Engineer Intern, Junior Python Engineer"
)

# 3. DEVOPS & CLOUD / LINUX RESUME
devops_cloud_html = generate_html_template(
    role_title="DEVOPS ENGINEER | CLOUD & LINUX INFRASTRUCTURE INTERN",
    summary="Proactive Computer Science Engineering student specializing in Linux administration, Docker containerization, AWS cloud fundamentals, Bash automation, and CI/CD concepts. Hands-on experience in configuring Ubuntu servers, troubleshooting network and permission issues, writing automation scripts, and containerizing full-stack web applications. Passionate about infrastructure as code, cloud reliability, and scalable deployments.",
    skills_dict={
        "Operating Systems": "Linux (Ubuntu Server, Debian), Linux Administration, User/Group Management, File Permissions, Process Monitoring (systemd)",
        "Containerization": "Docker, Dockerfile Optimization, Docker Compose Multi-Container Orchestration, Container Networking & Volumes",
        "Cloud & Infrastructure": "AWS Fundamentals (EC2, S3, IAM, VPC Basics, Security Groups), AWS CLI, Nginx Reverse Proxy, SSH Keys",
        "Automation & Scripting": "Bash/Shell Scripting, Python Automation, Cron Jobs, System Health Monitoring, Log Analysis",
        "Networking & Version Control": "TCP/IP Basics, DNS, HTTP/HTTPS, Firewall (UFW), Git, GitHub Actions (CI/CD Concepts), Branching & PRs"
    },
    projects=[
        {
            "title": "Containerized Web Stack Deployment with Docker & Nginx",
            "tech": "Docker, Docker Compose, Linux, Nginx, Python, PostgreSQL",
            "bullets": [
                "Architected a multi-container environment using Docker Compose separating application, database, and web server layers.",
                "Configured Nginx as a reverse proxy with custom routing, gzip compression, and secure header enforcement.",
                "Automated database persistence using Docker named volumes and managed secure secrets via environment files."
            ]
        },
        {
            "title": "Linux Server Administration & Bash Automation Toolkit",
            "tech": "Linux (Ubuntu), Bash Scripting, systemd, SSH, Cron",
            "bullets": [
                "Created automated Bash scripts for automated server backups, system resource auditing, and error log rotation.",
                "Configured user privilege isolation, SSH key-based authentication, and UFW firewall rules on remote Ubuntu servers.",
                "Diagnosed and resolved system-level bottlenecks, file permission conflicts, and service startup failures."
            ]
        },
        {
            "title": "AWS Cloud Infrastructure & Storage Setup",
            "tech": "AWS EC2, AWS S3, AWS IAM, AWS CLI",
            "bullets": [
                "Provisioned and configured secure EC2 Linux instances with custom security group firewall policies.",
                "Implemented S3 bucket policies for artifact storage and managed IAM least-privilege roles and access keys."
            ]
        }
    ],
    cloud_tools={
        "devops": "Docker, Docker Compose, AWS CLI, Linux (Ubuntu), Nginx, KVM Virtualization Exposure",
        "tools": "Linux Terminal / SSH, VS Code, Git CLI, Postman, GitHub Desktop, Docker Desktop"
    },
    target_roles="DevOps Intern, Cloud Engineer Trainee, Linux System Administrator Trainee, Site Reliability Engineer (SRE) Intern"
)

# 4. AI / ML & GENERATIVE AI RESUME
ai_ml_html = generate_html_template(
    role_title="AI / ML ENGINEER | GENERATIVE AI & NLP INTERN",
    summary="Innovative Computer Science undergraduate with solid grounding in Machine Learning algorithms, Natural Language Processing (NLP), Generative AI fundamentals, and Retrieval-Augmented Generation (RAG). Experienced in building supervised classification pipelines, TF-IDF text classifiers, prompt engineering workflows, and integrating LLM APIs (Gemini/OpenAI) for intelligent data extraction and reasoning applications.",
    skills_dict={
        "Machine Learning & NLP": "Scikit-Learn, Supervised Learning, Classification, Regression, Feature Extraction, TF-IDF, NLTK, Model Evaluation",
        "Generative AI & LLMs": "LLM Fundamentals, Prompt Engineering, Retrieval-Augmented Generation (RAG), AI Agents, Google Gemini API, Knowledge Graphs",
        "Python Data Stack": "Pandas, NumPy, Matplotlib, Seaborn, Streamlit, Scikit-Learn, JSON/Embedding Processing",
        "Backend & Integration": "Python, Django REST APIs, Docker, Linux Administration, Postman, Asynchronous API Calls",
        "Data Engineering": "Automated Web Scraping (Playwright), Data Preprocessing, Text Cleaning, Tokenization, Vectorization"
    },
    projects=[
        {
            "title": "AI Product Intelligence Platform (Hackathon)",
            "tech": "LLMs, RAG Architecture, AI Agents, Knowledge Graphs, Python",
            "bullets": [
                "Designed an AI-driven architecture for multi-source product intelligence and automated document comprehension.",
                "Evaluated RAG pipelines and knowledge graph schema integration for contextual entity linking and reasoning.",
                "Implemented prompt engineering workflows and evaluated LLM response consistency for industrial commerce."
            ]
        },
        {
            "title": "Spam Message Classifier & NLP Pipeline",
            "tech": "Python, Scikit-Learn, NLTK, Streamlit, TF-IDF Vectorization",
            "bullets": [
                "Built an end-to-end NLP classification pipeline to detect spam and malicious messages from unstructured text.",
                "Applied text cleaning, stop-word removal, and TF-IDF feature extraction with multi-algorithm benchmark comparison.",
                "Deployed an interactive Streamlit web dashboard for real-time model inference and probability scoring."
            ]
        },
        {
            "title": "Crime Analytics & Pattern Visualization Platform",
            "tech": "Python, Pandas, AI Concepts, Data Visualization",
            "bullets": [
                "Designed an analytical intelligence model to discover crime frequency clusters, regional trends, and anomalies.",
                "Structured exploratory data analysis (EDA) workflows to evaluate risk indicators across multi-dimensional incident data."
            ]
        }
    ],
    cloud_tools={
        "devops": "Linux (Ubuntu Server), Docker, AWS Fundamentals, Git/GitHub Version Control",
        "tools": "VS Code, Jupyter Notebook, Google AI Studio, Streamlit, Postman, Linux Terminal"
    },
    target_roles="AI/ML Intern, Generative AI Trainee, Data Science Intern, NLP Engineer Intern, Machine Learning Trainee"
)

RESUMES = [
    ("resume_data_analyst.html", "Developer_Data_Analyst_Resume.pdf", data_analyst_html),
    ("resume_python_backend.html", "Developer_Python_Backend_Resume.pdf", python_backend_html),
    ("resume_devops_cloud.html", "Developer_DevOps_Cloud_Resume.pdf", devops_cloud_html),
    ("resume_ai_ml.html", "Developer_AI_ML_Resume.pdf", ai_ml_html),
]

async def compile_resumes():
    for html_file, pdf_file, content in RESUMES:
        with open(html_file, "w", encoding="utf-8") as f:
            f.write(content)
        print(f"Saved {html_file}")

    print("Launching Chromium to generate PDF resumes...")
    async with async_playwright() as p:
        browser = await p.chromium.launch()
        page = await browser.new_page()

        for html_file, pdf_file, _ in RESUMES:
            file_url = f"file://{os.path.abspath(html_file)}"
            await page.goto(file_url, wait_until="networkidle")
            await page.pdf(
                path=pdf_file,
                format="A4",
                print_background=True,
                margin={"top": "12mm", "bottom": "12mm", "left": "15mm", "right": "15mm"}
            )
            print(f"✅ Successfully compiled: {pdf_file}")

        await browser.close()
    print("\nAll 4 ATS resumes compiled successfully to PDF!")

if __name__ == "__main__":
    asyncio.run(compile_resumes())
