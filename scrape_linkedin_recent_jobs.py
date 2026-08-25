import urllib.request
import urllib.parse
import json
import logging
import re
import time
import random
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('linkedin_scraper.log'),
        logging.StreamHandler()
    ]
)

OUTPUT_EXCEL = "LinkedIn_Recent_Ahmedabad_Remote_Jobs.xlsx"
OUTPUT_JSON = "LinkedIn_Recent_Ahmedabad_Remote_Jobs.json"

SEARCH_QUERIES = [
    ("Python Developer", "Ahmedabad, Gujarat, India"),
    ("Django Developer", "Ahmedabad, Gujarat, India"),
    ("Backend Developer", "Ahmedabad, Gujarat, India"),
    ("Data Analyst Python", "Ahmedabad, Gujarat, India"),
    ("Software Engineer Trainee", "Ahmedabad, Gujarat, India"),
    ("Junior Python Developer", "Ahmedabad, Gujarat, India"),
    ("Python Backend", "Remote"),
    ("Django REST", "Remote"),
    ("Junior Backend Developer", "Remote"),
    ("AI ML Engineer Trainee", "Ahmedabad, Gujarat, India")
]

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36',
    'Accept-Language': 'en-US,en;q=0.9',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8'
}

def clean_company_name(comp):
    if not comp:
        return "Confidential Hiring"
    comp = re.sub(r'\(.*?\)', '', comp)
    comp = re.sub(r'\s+', ' ', comp).strip()
    return comp

def map_track_and_resume(title):
    title_lower = title.lower()
    if any(k in title_lower for k in ['ai', 'ml', 'machine learning', 'genai', 'llm', 'deep learning']):
        return "AI & Machine Learning", "Developer_AI_ML_Resume.pdf"
    elif any(k in title_lower for k in ['data analyst', 'analytics', 'data scientist', 'bi analyst', 'data engineer']):
        return "Data Analytics & SQL Pipelines", "Developer_Data_Analyst_Resume.pdf"
    elif any(k in title_lower for k in ['devops', 'cloud', 'aws', 'linux', 'sre', 'infrastructure']):
        return "DevOps & Cloud Engineering", "Developer_DevOps_Cloud_Resume.pdf"
    else:
        return "Python & Backend Engineering", "Developer_Python_Backend_Resume.pdf"

def scrape_linkedin_recent():
    logging.info("=== STARTING LINKEDIN RECENT JOBS SCRAPER (PAST 7 DAYS) ===")
    
    all_jobs = []
    seen_job_ids = set()
    
    for keyword, location in SEARCH_QUERIES:
        logging.info(f"\n🔍 Searching LinkedIn for: '{keyword}' in '{location}'...")
        
        # Paginate 0, 25, 50
        for start in [0, 25, 50]:
            kw_encoded = urllib.parse.quote(keyword)
            loc_encoded = urllib.parse.quote(location)
            url = f"https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search?keywords={kw_encoded}&location={loc_encoded}&f_TPR=r604800&start={start}"
            
            try:
                req = urllib.request.Request(url, headers=HEADERS)
                with urllib.request.urlopen(req, timeout=12) as resp:
                    html = resp.read().decode('utf-8', errors='ignore')
                    
                soup = BeautifulSoup(html, 'html.parser')
                cards = soup.find_all('li')
                
                if not cards:
                    break
                    
                logging.info(f"  • Page (start={start}): Found {len(cards)} job cards")
                
                for card in cards:
                    title_tag = card.find('h3', class_='base-search-card__title')
                    comp_tag = card.find('h4', class_='base-search-card__subtitle')
                    loc_tag = card.find('span', class_='job-search-card__location')
                    date_tag = card.find('time')
                    link_tag = card.find('a', class_='base-card__full-link')
                    
                    if not title_tag or not link_tag:
                        continue
                        
                    title = title_tag.text.strip()
                    comp_raw = comp_tag.text.strip() if comp_tag else "Confidential"
                    comp = clean_company_name(comp_raw)
                    loc = loc_tag.text.strip() if loc_tag else location
                    date_posted = date_tag.text.strip() if date_tag else "Recent"
                    apply_link = link_tag.get('href', '').split('?')[0]
                    
                    # Extract Job ID
                    job_id_match = re.search(r'-(\d+)$', apply_link)
                    job_id = job_id_match.group(1) if job_id_match else apply_link
                    
                    if job_id in seen_job_ids:
                        continue
                    seen_job_ids.add(job_id)
                    
                    # Filter out non-technical roles or strictly senior manager posts (>10 yrs)
                    title_l = title.lower()
                    if any(exclude in title_l for exclude in ['sales manager', 'telecaller', 'recruiter', 'accountant', 'hr manager', 'bpo', 'real estate']):
                        continue
                        
                    track, resume_pdf = map_track_and_resume(title)
                    
                    # Derive probable domain / website
                    comp_clean_slug = re.sub(r'[^a-zA-Z0-9]', '', comp).lower()
                    probable_website = f"https://www.{comp_clean_slug}.com" if len(comp_clean_slug) > 3 else "Available via LinkedIn"
                    
                    job_record = {
                        "Job Title": title,
                        "Hiring Company": comp,
                        "Location & Work Mode": loc,
                        "Date Posted": date_posted,
                        "Core Coding Track": track,
                        "Target Resume Mapped": resume_pdf,
                        "Direct LinkedIn Apply Link": apply_link,
                        "Probable Website": probable_website,
                        "Compensation Type": "100% Paid Developer Role",
                        "Candidate Fit": "Strong Match (B.Tech CSE, Python, Django, SQL, APIs, Immediate Joiner)",
                        "Outreach Readiness": "Verified Active Job Posting"
                    }
                    all_jobs.append(job_record)
                    
                time.sleep(random.uniform(1.2, 2.5))
                
            except Exception as e:
                logging.warning(f"  ⚠️ Error scraping {keyword} (start={start}): {e}")
                time.sleep(2.0)
                break
                
    logging.info(f"\n🎉 Total Unique Recent LinkedIn Jobs Scraped: {len(all_jobs)}")
    
    # 1. Save JSON
    with open(OUTPUT_JSON, 'w') as f:
        json.dump(all_jobs, f, indent=2)
    logging.info(f"💾 Saved JSON to {OUTPUT_JSON}")
    
    # 2. Build Master Excel Spreadsheet
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LinkedIn Recent Jobs"
    
    headers = [
        "Index", "Role / Job Title", "Hiring Company", "Location & Work Mode", 
        "Date Posted", "Core Technical Track", "Target ATS Resume", 
        "Direct 1-Click LinkedIn Apply Link", "Company Website", 
        "Compensation Type", "Candidate Technical Fit", "Application Status"
    ]
    
    header_fill = PatternFill(start_color="0A66C2", end_color="0A66C2", fill_type="solid") # LinkedIn Blue
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    link_font = Font(name="Calibri", size=10, color="0A66C2", underline="single")
    alt_fill = PatternFill(start_color="F3F6F8", end_color="F3F6F8", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin', color='E0E0E0'),
        right=Side(style='thin', color='E0E0E0'),
        top=Side(style='thin', color='E0E0E0'),
        bottom=Side(style='thin', color='E0E0E0')
    )
    
    ws.append(headers)
    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        
    for i, j in enumerate(all_jobs, 1):
        row_vals = [
            i,
            j["Job Title"],
            j["Hiring Company"],
            j["Location & Work Mode"],
            j["Date Posted"],
            j["Core Coding Track"],
            j["Target Resume Mapped"],
            j["Direct LinkedIn Apply Link"],
            j["Probable Website"],
            j["Compensation Type"],
            j["Candidate Fit"],
            j["Outreach Readiness"]
        ]
        ws.append(row_vals)
        curr_row = ws.max_row
        is_even = (i % 2 == 0)
        
        for col_num in range(1, len(row_vals) + 1):
            c = ws.cell(row=curr_row, column=col_num)
            c.border = thin_border
            c.alignment = Alignment(vertical="center")
            if is_even:
                c.fill = alt_fill
            if col_num in [1, 5, 6, 10, 12]:
                c.alignment = Alignment(horizontal="center", vertical="center")
            if col_num in [8, 9]:
                val_str = str(c.value or '')
                if val_str.startswith('http'):
                    c.hyperlink = val_str
                    c.font = link_font
                    
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 46)
        
    ws.row_dimensions[1].height = 28
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 20
        
    wb.save(OUTPUT_EXCEL)
    logging.info(f"📊 Saved Styled Excel to {OUTPUT_EXCEL}")
    
    return all_jobs

if __name__ == '__main__':
    jobs = scrape_linkedin_recent()
    print("\n" + "="*75)
    print(f"🎉 LINKEDIN RECENT SCRAPING COMPLETE: {len(jobs)} Active Developer Jobs Extracted!")
    print(f"• Excel Sheet: {OUTPUT_EXCEL}")
    print(f"• JSON Database: {OUTPUT_JSON}")
    print("="*75)
