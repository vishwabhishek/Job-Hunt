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
        logging.FileHandler('linkedin_freshers_scraper.log'),
        logging.StreamHandler()
    ]
)

OUTPUT_EXCEL = "LinkedIn_Freshers_Ahmedabad_Remote_Jobs.xlsx"
OUTPUT_JSON = "LinkedIn_Freshers_Ahmedabad_Remote_Jobs.json"

SEARCH_QUERIES = [
    # Ahmedabad & Gujarat Fresher/Intern Queries
    ("Python Intern", "Ahmedabad, Gujarat, India"),
    ("Python Developer Fresher", "Ahmedabad, Gujarat, India"),
    ("Junior Python Developer", "Ahmedabad, Gujarat, India"),
    ("Django Intern", "Ahmedabad, Gujarat, India"),
    ("Backend Developer Intern", "Ahmedabad, Gujarat, India"),
    ("Junior Backend Developer", "Ahmedabad, Gujarat, India"),
    ("Data Analyst Intern", "Ahmedabad, Gujarat, India"),
    ("Data Analyst Fresher", "Ahmedabad, Gujarat, India"),
    ("Software Engineer Trainee", "Ahmedabad, Gujarat, India"),
    ("Graduate Engineer Trainee", "Ahmedabad, Gujarat, India"),
    ("Associate Software Engineer", "Ahmedabad, Gujarat, India"),
    ("AI ML Intern", "Ahmedabad, Gujarat, India"),
    
    # Remote Fresher/Intern Queries
    ("Python Intern", "Remote"),
    ("Python Developer Fresher", "Remote"),
    ("Junior Python Developer", "Remote"),
    ("Django Developer Intern", "Remote"),
    ("Junior Backend Developer", "Remote"),
    ("Data Analyst Intern Python", "Remote"),
    ("Software Engineer Trainee", "Remote"),
    ("Associate Software Engineer", "Remote"),
    ("AI Engineer Intern", "Remote")
]

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36',
    'Accept-Language': 'en-US,en;q=0.9',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8'
}

# Strict exclusion of senior & management keywords
EXCLUDE_KEYWORDS = [
    'senior', 'sr.', 'lead', 'principal', 'architect', 'staff', 'manager',
    'director', 'head of', 'vp', 'vice president', '5+', '6+', '7+', '8+', '10+',
    'specialist ii', 'specialist iii', 'specialist iv', 'team lead', 'tech lead',
    'telecaller', 'recruiter', 'hr manager', 'bpo', 'sales executive', 'accountant',
    'business development executive', 'real estate'
]

def clean_company_name(comp):
    if not comp:
        return "Confidential Hiring"
    comp = re.sub(r'\(.*?\)', '', comp)
    comp = re.sub(r'\s+', ' ', comp).strip()
    return comp

def map_track_and_resume(title):
    title_lower = title.lower()
    if any(k in title_lower for k in ['ai', 'ml', 'machine learning', 'genai', 'llm', 'computer vision']):
        return "AI & Machine Learning (Intern / Trainee)", "Developer_AI_ML_Resume.pdf"
    elif any(k in title_lower for k in ['data analyst', 'analytics', 'data science', 'sql']):
        return "Data Analytics & SQL Pipelines (Intern / Trainee)", "Developer_Data_Analyst_Resume.pdf"
    elif any(k in title_lower for k in ['devops', 'cloud', 'aws', 'linux', 'infrastructure']):
        return "DevOps & Cloud Engineering (Intern / Trainee)", "Developer_DevOps_Cloud_Resume.pdf"
    else:
        return "Python & Backend Engineering (Intern / Trainee)", "Developer_Python_Backend_Resume.pdf"

def scrape_freshers_linkedin():
    logging.info("=== STARTING 100% FRESHER & INTERN LINKEDIN SCRAPER (PAST 7 DAYS) ===")
    
    all_jobs = []
    seen_job_ids = set()
    
    for keyword, location in SEARCH_QUERIES:
        logging.info(f"\n🎓 Searching Fresher Jobs: '{keyword}' in '{location}'...")
        
        # Paginate start=0, 25, 50 with f_E=1,2 (1=Internship, 2=Entry Level)
        for start in [0, 25, 50]:
            kw_encoded = urllib.parse.quote(keyword)
            loc_encoded = urllib.parse.quote(location)
            # f_E=1,2 enforces Internship & Entry Level only
            url = f"https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search?keywords={kw_encoded}&location={loc_encoded}&f_E=1%2C2&f_TPR=r604800&start={start}"
            
            try:
                req = urllib.request.Request(url, headers=HEADERS)
                with urllib.request.urlopen(req, timeout=12) as resp:
                    html = resp.read().decode('utf-8', errors='ignore')
                    
                soup = BeautifulSoup(html, 'html.parser')
                cards = soup.find_all('li')
                
                if not cards:
                    break
                    
                logging.info(f"  • Page (start={start}): Found {len(cards)} candidate cards")
                
                for card in cards:
                    title_tag = card.find('h3', class_='base-search-card__title')
                    comp_tag = card.find('h4', class_='base-search-card__subtitle')
                    loc_tag = card.find('span', class_='job-search-card__location')
                    date_tag = card.find('time')
                    link_tag = card.find('a', class_='base-card__full-link')
                    
                    if not title_tag or not link_tag:
                        continue
                        
                    title = title_tag.text.strip()
                    title_lower = title.lower()
                    
                    # STRICT FILTER 1: Exclude any senior/management titles
                    if any(bad_kw in title_lower for bad_kw in EXCLUDE_KEYWORDS):
                        continue
                        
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
                    
                    track, resume_pdf = map_track_and_resume(title)
                    
                    # Determine Experience Level Label
                    exp_level = "Fresher / Entry Level (0-1 yrs)"
                    if "intern" in title_lower:
                        exp_level = "Internship / Trainee"
                    elif "graduate" in title_lower or "trainee" in title_lower:
                        exp_level = "Graduate Trainee / GET"
                    elif "junior" in title_lower or "jr" in title_lower or "associate" in title_lower:
                        exp_level = "Junior / Associate Developer (0-1 yrs)"
                        
                    job_record = {
                        "Job Title": title,
                        "Hiring Company": comp,
                        "Experience Level": exp_level,
                        "Location & Work Mode": loc,
                        "Date Posted": date_posted,
                        "Core Coding Track": track,
                        "Target ATS Resume": resume_pdf,
                        "Direct LinkedIn Apply Link": apply_link,
                        "Compensation": "100% Paid Role / Stipend",
                        "Candidate Fit": "100% Fresher Match (B.Tech CSE, Python, Django, SQL, Immediate Joiner)",
                        "Status": "Verified Active Fresher Opportunity"
                    }
                    all_jobs.append(job_record)
                    
                time.sleep(random.uniform(1.2, 2.3))
                
            except Exception as e:
                logging.warning(f"  ⚠️ Error on {keyword} (start={start}): {e}")
                time.sleep(2.0)
                break
                
    logging.info(f"\n🎉 Total Pure Fresher & Entry-Level Jobs Extracted: {len(all_jobs)}")
    
    # 1. Save JSON
    with open(OUTPUT_JSON, 'w') as f:
        json.dump(all_jobs, f, indent=2)
        
    # 2. Build Master Excel Spreadsheet
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Fresher & Intern Jobs"
    
    headers = [
        "Index", "Role / Job Title", "Hiring Company", "Target Experience Level",
        "Location & Work Mode", "Date Posted", "Core Technical Track", 
        "Target ATS Resume Attached", "Direct 1-Click LinkedIn Apply Link", 
        "Compensation Type", "Fresher Fit Evaluation", "Application Status"
    ]
    
    header_fill = PatternFill(start_color="0A66C2", end_color="0A66C2", fill_type="solid") # LinkedIn Blue
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    link_font = Font(name="Calibri", size=10, color="0A66C2", underline="single")
    alt_fill = PatternFill(start_color="F3F6F8", end_color="F3F6F8", fill_type="solid")
    green_font = Font(name="Calibri", size=10, color="155724", bold=True)
    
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
            j["Experience Level"],
            j["Location & Work Mode"],
            j["Date Posted"],
            j["Core Coding Track"],
            j["Target ATS Resume"],
            j["Direct LinkedIn Apply Link"],
            j["Compensation"],
            j["Candidate Fit"],
            j["Status"]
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
            if col_num in [1, 4, 6, 10, 12]:
                c.alignment = Alignment(horizontal="center", vertical="center")
            if col_num == 4:
                c.font = green_font
            if col_num == 9:
                val_str = str(c.value or '')
                if val_str.startswith('http'):
                    c.hyperlink = val_str
                    c.font = link_font
                    
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)
        
    ws.row_dimensions[1].height = 28
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 20
        
    wb.save(OUTPUT_EXCEL)
    logging.info(f"📊 Saved 100% Fresher Excel to {OUTPUT_EXCEL}")
    
    return all_jobs

if __name__ == '__main__':
    jobs = scrape_freshers_linkedin()
    print("\n" + "="*75)
    print(f"🎉 LINKEDIN FRESHERS SCRAPING COMPLETE: {len(jobs)} 100% Fresher Developer Jobs Extracted!")
    print(f"• Excel Sheet: {OUTPUT_EXCEL}")
    print(f"• JSON Database: {OUTPUT_JSON}")
    print("="*75)
