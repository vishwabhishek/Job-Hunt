# Automated Developer Job Hunting, Scraping & Zero-Bounce Outreach Ecosystem

An open-source, automated developer recruitment intelligence and agentic outreach ecosystem. Built to discover high-intent tech hiring openings, scrape verified corporate decision-maker mailboxes, auto-apply via LinkedIn, and execute cold email campaigns with 0% bounce rate.

---

## 🌟 Key Capabilities

1. **Multi-Platform Scraping & Lead OSINT**:
   - **LinkedIn Freshers & Interns Scraper**: Scrapes 100% fresher/entry-level tech postings (`f_E=1,2`) with negative keyword filtering.
   - **GitHub Scout Engine**: Scrapes GitHub organizations, developers, and tech teams by location and language.
   - **Scout OSINT Suite (`Scout/`)**: Interactive CLI tool for profile and email extraction across LinkedIn, GitHub, Instagram, YouTube, and TikTok.
   - **GIFT City & Local Tech Hub Sourcing**: Scrapes RoC, SEZ units, and boutique software houses.

2. **5-Layer Zero-Bounce Email Intelligence Engine**:
   - Deep crawls company websites (`/about`, `/contact`, `/careers`, `/team`) for published mailboxes.
   - Resolves DNS MX records to identify mail servers.
   - Simulates SMTP port 25 `RCPT TO` handshakes to verify inbox existence.
   - Detects catch-all/accept-all honeypot domains.
   - Auto-syncs with IMAP bounce monitoring to permanently blacklist failed addresses.

3. **Cognitive Agentic LinkedIn Easy Apply Bot**:
   - Scans full job descriptions to understand role requirements.
   - Dynamically selects the matching ATS resume track (Python Backend, AI/ML, Data Analyst, or DevOps).
   - Auto-solves multi-step recruiter screening questionnaires (experience years, notice period, compensation, work authorization, checkboxes, and natural cover summaries).

4. **Complete Job Hunt AI Prompt Library & Playbook (`prompts/` & `docs/`)**:
   - Cold email prompts for CTOs, Founders, and Recruiters.
   - LinkedIn networking & referral request templates.
   - ATS resume tailoring & JD keyword extraction prompts.
   - Technical interview & assignment review prompts.
   - Strategic multi-channel job hunting playbook.

---

## 📁 Repository Structure

```
├── prompts/                               # 🧠 AI PROMPTS FOR DEVELOPER JOB HUNTING
│   ├── 01_cold_email_recruiter_pitches.md
│   ├── 02_linkedin_outreach_and_networking.md
│   ├── 03_ats_resume_and_jd_optimization.md
│   ├── 04_technical_interview_and_assignment_prep.md
│   ├── 05_portfolio_and_proof_of_work_builder.md
│   └── 06_salary_and_offer_negotiation.md
│
├── docs/                                  # 📄 PLAYBOOKS & TEMPLATES
│   ├── JOB_HUNT_PLAYBOOK_AND_IDEAS.md    # Multi-channel recruitment strategies
│   └── Candidate_Profile_Ground_Truth.example.md
│
├── Scout/                                 # 🛰️ MULTI-PLATFORM OSINT & LEAD GENERATION
│   ├── scout.py                           # Interactive CLI tool
│   ├── app/scrapers/                      # Platform modules (GitHub, LinkedIn, etc.)
│   └── requirements.txt
│
├── src/                                   # 💻 CORE SCRAPERS & AUTOMATION ENGINES
│   ├── scrapers/                          # Scrapers (LinkedIn, GitHub Scout, Job Portals)
│   │   ├── scout_ahmedabad_tech.py
│   │   ├── scrape_linkedin_freshers_only.py
│   │   ├── scrape_linkedin_recent_jobs.py
│   │   ├── scrape_live_job_portals.py
│   │   └── scrape_gift_city_and_roc_tech.py
│   ├── verification/                      # Zero-Bounce Engine & IMAP Scanner
│   │   ├── email_intelligence_engine.py
│   │   ├── clean_and_scan_bounces.py
│   │   └── run_full_deep_verification_audit.py
│   ├── campaigns/                         # Batch Outreach & Cognitive Auto-Apply
│   │   ├── batch_github_scout_campaign_runner.py
│   │   ├── linkedin_agentic_apply_bot.py
│   │   ├── verified_safe_dispatcher.py
│   │   └── batch_verified_campaign_runner.py
│   └── builders/                          # ATS Resume & Dataset Formatters
│       ├── build_all_resumes.py
│       └── generate_pdf_resume.py
│
├── outputs/                               # 🎯 STRUCTURED DATASETS & DIRECTORIES
│   ├── excel_directories/                 # Master Excel Spreadsheets (.xlsx)
│   ├── json_datasets/                     # Structured JSON databases
│   └── resumes/                           # ATS HTML resume templates
│
├── email_config.example.json              # SMTP/IMAP App Configuration Template
├── linkedin_auth_state.example.json       # Session Cookie State Template
├── Candidate_Profile_Ground_Truth.example.md
└── requirements.txt                       # Python dependencies
```

---

## 🚀 Quick Start Guide

### 1. Clone & Setup Virtual Environment
```bash
git clone <your-repo-url>
cd "Data Scapping"

python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
pip install -r Scout/requirements.txt
```

### 2. Configure Credentials & Settings
```bash
# Setup Email SMTP credentials
cp email_config.example.json email_config.json

# Setup LinkedIn Authentication
cp linkedin_auth_state.example.json linkedin_auth_state.json

# Setup Scout Environment
cp Scout/.env.example Scout/.env
```

### 3. Run Tools
* **Launch Scout Lead Generation CLI**:
  ```bash
  cd Scout && python3 scout.py
  ```
* **Run GitHub Tech Scout**:
  ```bash
  python3 src/scrapers/scout_ahmedabad_tech.py
  ```
* **Run LinkedIn Fresher Scraper**:
  ```bash
  python3 src/scrapers/scrape_linkedin_freshers_only.py
  ```
* **Run Cognitive LinkedIn Auto-Apply Bot**:
  ```bash
  python3 src/campaigns/linkedin_agentic_apply_bot.py
  ```
* **Run Zero-Bounce Email Dispatcher**:
  ```bash
  python3 src/campaigns/batch_verified_campaign_runner.py
  ```

---

## 🔒 Security & Privacy Notice
All private authentication tokens (`li_at` cookies, Gmail app passwords), personal resumes (`*.pdf`), and local runtime states are strictly ignored via `.gitignore` and never pushed to remote repositories. Use the provided `.example` templates for local configuration.
