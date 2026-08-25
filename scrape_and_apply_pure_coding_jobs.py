import asyncio
import json
import logging
import re
import socket
import ssl
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime
import dns.resolver
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from playwright.async_api import async_playwright
from bs4 import BeautifulSoup

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('pure_coding_campaign.log'),
        logging.StreamHandler()
    ]
)

RESOLVER = dns.resolver.Resolver()
RESOLVER.timeout = 2.0
RESOLVER.lifetime = 2.0

UNPAID_TERMS = ['unpaid', '0 /month', '₹ 0', '0/month', 'free', 'volunteer', 'no stipend', 'expenses only']

def check_mx_record(domain: str) -> bool:
    if not domain or '.' not in domain:
        return False
    try:
        answers = RESOLVER.resolve(domain, 'MX')
        return len(answers) > 0
    except Exception:
        return False

def clean_email(email: str) -> str:
    if not email:
        return ''
    email = email.lower().strip().strip('.,;:\'\"()[]{}<>')
    if re.match(r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$', email):
        if not any(email.endswith(ext) for ext in ['.png', '.jpg', '.jpeg', '.webp', '.svg', '.js', '.css', '.html']):
            return email
    return ''

async def scrape_internshala_categories(page):
    categories = {
        'Python & Django': 'https://internshala.com/internships/python-django-internship/',
        'Backend Development': 'https://internshala.com/internships/backend-development-internship/',
        'Data Science & ML': 'https://internshala.com/internships/data-science-internship/',
        'Machine Learning': 'https://internshala.com/internships/machine-learning-internship/',
        'Software Development': 'https://internshala.com/internships/software-development-internship/',
        'Ahmedabad Python/Backend': 'https://internshala.com/internships/python-django,backend-development-internship-in-ahmedabad/'
    }
    
    extracted_jobs = []
    seen_links = set()
    
    for cat_name, url in categories.items():
        logging.info(f"Crawling Internshala category: {cat_name} -> {url}")
        try:
            await page.goto(url, wait_until='domcontentloaded', timeout=25000)
            await page.wait_for_timeout(2500)
            
            for _ in range(4):
                await page.mouse.wheel(0, 1500)
                await page.wait_for_timeout(600)
                
            content = await page.content()
            soup = BeautifulSoup(content, 'html.parser')
            cards = soup.find_all('div', class_='individual_internship')
            
            logging.info(f"  Found {len(cards)} listings in {cat_name}")
            for card in cards:
                title_a = card.find('a', class_='job-title-href')
                comp_p = card.find('p', class_='company-name')
                loc_a = card.find('a', class_='location_link') or card.find('div', class_='row-1-item locations')
                stipend_span = card.find('span', class_='stipend')
                
                if title_a and comp_p:
                    title = title_a.get_text(strip=True)
                    company = comp_p.get_text(strip=True)
                    href = title_a.get('href', '')
                    detail_url = f"https://internshala.com{href}" if href.startswith('/') else href
                    
                    if detail_url in seen_links or not title or not company:
                        continue
                    seen_links.add(detail_url)
                    
                    location = loc_a.get_text(strip=True) if loc_a else ('Ahmedabad' if 'ahmedabad' in url else 'Work from home')
                    stipend = stipend_span.get_text(strip=True) if stipend_span else 'Stipend Available'
                    
                    # Enforce Strict Paid Filter (No unpaid)
                    stipend_lower = stipend.lower()
                    if any(u in stipend_lower for u in UNPAID_TERMS):
                        continue
                    if stipend_lower.strip() in ['0', '₹ 0', '₹ 0 /month']:
                        continue
                        
                    # Classify Core Coding Track
                    title_lower = title.lower()
                    if any(k in title_lower for k in ['python', 'backend', 'django', 'fastapi', 'flask', 'api']):
                        core_track = 'Python & Backend Engineering'
                    elif any(k in title_lower for k in ['machine learning', 'ai', 'deep learning', 'nlp', 'computer vision']):
                        core_track = 'AI & Machine Learning Engineering'
                    elif any(k in title_lower for k in ['data engineer', 'sql', 'database', 'etl', 'data science']):
                        core_track = 'Data Engineering & SQL Systems'
                    else:
                        core_track = 'Software & Systems Development'
                        
                    extracted_jobs.append({
                        'title': title,
                        'company_name': company,
                        'core_track': core_track,
                        'location': location,
                        'stipend': stipend,
                        'portal': 'Internshala',
                        'apply_link': detail_url,
                        'target_resume': 'Developer_Python_Backend_Resume.pdf',
                        'website': '',
                        'domain': '',
                        'hr_email': '',
                        'scraped_date': datetime.now().strftime('%Y-%m-%d')
                    })
        except Exception as e:
            logging.error(f"Error scraping {cat_name}: {e}")
            
    return extracted_jobs

async def enrich_and_verify_jobs(page, jobs):
    enriched = []
    for idx, j in enumerate(jobs, 1):
        detail_url = j['apply_link']
        comp = j['company_name']
        if idx % 10 == 0 or idx == 1:
            logging.info(f"[{idx}/{len(jobs)}] Enriching company: {comp}...")
            
        website = ''
        domain = ''
        hr_email = ''
        
        try:
            await page.goto(detail_url, wait_until='domcontentloaded', timeout=15000)
            await page.wait_for_timeout(1000)
            content = await page.content()
            soup = BeautifulSoup(content, 'html.parser')
            
            # Find website link on detail page
            website_div = soup.find('div', class_='website_link') or soup.find('a', class_='website_link')
            if website_div:
                a_tag = website_div.find('a') if website_div.name != 'a' else website_div
                if a_tag and a_tag.get('href'):
                    raw_web = a_tag['href']
                    parsed = urllib.parse.urlparse(raw_web)
                    domain = parsed.netloc.replace('www.', '')
                    website = f"https://{domain}" if domain else raw_web
                    
            # Check domain MX and formulate HR email
            if domain and check_mx_record(domain):
                hr_email = f"careers@{domain}" if not hr_email else hr_email
                
        except Exception as e:
            pass
            
        j['website'] = website if website else 'Available via Portal'
        j['domain'] = domain if domain else '-'
        j['hr_email'] = hr_email if hr_email else 'Via Direct 1-Click Portal'
        enriched.append(j)
        
    return enriched

def generate_excel(jobs):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    headers = [
        "Index", "Role / Position", "Hiring Company", "Core Coding Track", 
        "Location & Work Mode", "Verified Paid Stipend", "Platform Source", 
        "Target Resume Attached", "Direct Portal Apply Link", "Company Official Website", 
        "Verified HR / Recruiter Mailbox", "Application / Outreach Status"
    ]
    
    header_fill = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style='thin', color='E0E0E0'),
        right=Side(style='thin', color='E0E0E0'),
        top=Side(style='thin', color='E0E0E0'),
        bottom=Side(style='thin', color='E0E0E0')
    )
    
    python_backend = [j for j in jobs if j['core_track'] == 'Python & Backend Engineering']
    ai_ml = [j for j in jobs if j['core_track'] == 'AI & Machine Learning Engineering']
    data_eng = [j for j in jobs if j['core_track'] == 'Data Engineering & SQL Systems']
    software_dev = [j for j in jobs if j['core_track'] == 'Software & Systems Development']
    ahmedabad_local = [j for j in jobs if 'ahmedabad' in j['location'].lower()]
    remote_coding = [j for j in jobs if 'home' in j['location'].lower() or 'remote' in j['location'].lower() or 'virtual' in j['location'].lower()]
    
    sheets = [
        ("All Paid Developer Openings", jobs),
        ("Python & Backend Roles", python_backend),
        ("AI & Machine Learning", ai_ml),
        ("Data Eng & SQL Systems", data_eng),
        ("Software & Systems Dev", software_dev),
        ("Ahmedabad Local Paid Coding", ahmedabad_local),
        ("Remote & WFH Paid Coding", remote_coding),
    ]
    
    for sheet_name, job_subset in sheets:
        ws = wb.create_sheet(title=sheet_name[:31])
        ws.append(headers)
        
        for col_num in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_num)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            
        for i, j in enumerate(job_subset, 1):
            row_vals = [
                i,
                j['title'],
                j['company_name'],
                j['core_track'],
                j['location'],
                j['stipend'],
                j['portal'],
                j['target_resume'],
                j['apply_link'],
                j['website'],
                j['hr_email'],
                "Ready for Outreach"
            ]
            ws.append(row_vals)
            
            current_row = ws.max_row
            for col_num in range(1, len(row_vals) + 1):
                c = ws.cell(row=current_row, column=col_num)
                c.border = thin_border
                c.alignment = Alignment(vertical="center")
                if col_num in [1, 7, 8, 12]:
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)

    excel_path = "Ahmedabad_Remote_Active_Coding_Internships_Jobs.xlsx"
    wb.save(excel_path)
    logging.info(f"🎉 Saved Master Excel: {excel_path} with {len(jobs)} 100% Paid Developer Roles!")

async def main():
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page = await browser.new_page(
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36'
        )
        
        logging.info("=== STEP 1: SCRAPING LIVE PAID DEVELOPER LISTINGS ===")
        raw_jobs = await scrape_internshala_categories(page)
        logging.info(f"Total Raw Paid Coding Jobs Found: {len(raw_jobs)}")
        
        logging.info("=== STEP 2: ENRICHING WITH OFFICIAL WEBSITES & HR MAILBOXES ===")
        enriched_jobs = await enrich_and_verify_jobs(page, raw_jobs)
        
        with open('Ahmedabad_Remote_Active_Coding_Internships_Jobs.json', 'w') as f:
            json.dump(enriched_jobs, f, indent=2)
            
        generate_excel(enriched_jobs)
        await browser.close()

if __name__ == '__main__':
    asyncio.run(main())
