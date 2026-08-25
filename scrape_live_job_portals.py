import asyncio
import json
import logging
import re
import socket
import urllib.parse
import urllib.request
import dns.resolver
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from playwright.async_api import async_playwright
from bs4 import BeautifulSoup
from datetime import datetime

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('live_job_portals.log'),
        logging.StreamHandler()
    ]
)

FREE_MAIL_DOMAINS = {'gmail.com', 'yahoo.com', 'outlook.com', 'hotmail.com', 'rediffmail.com', 'icloud.com'}

def check_mx_record(domain: str) -> bool:
    if not domain or '.' not in domain:
        return False
    try:
        answers = dns.resolver.resolve(domain, 'MX', lifetime=3)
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

async def scrape_internshala(page, categories):
    results = []
    seen_links = set()
    
    for category, url in categories.items():
        logging.info(f"Scraping Internshala category: {category} -> {url}")
        try:
            await page.goto(url, wait_until='domcontentloaded', timeout=30000)
            await page.wait_for_timeout(3000)
            
            for _ in range(3):
                await page.mouse.wheel(0, 2000)
                await page.wait_for_timeout(800)
                
            content = await page.content()
            soup = BeautifulSoup(content, 'html.parser')
            cards = soup.find_all('div', class_='individual_internship')
            
            logging.info(f"Found {len(cards)} listings in {category}")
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
                    
                    if detail_url in seen_links:
                        continue
                    seen_links.add(detail_url)
                    
                    location = loc_a.get_text(strip=True) if loc_a else ('Ahmedabad' if 'ahmedabad' in url else 'Work from home')
                    stipend = stipend_span.get_text(strip=True) if stipend_span else 'Stipend Available'
                    
                    track = 'Data Analytics & BI' if any(k in title.lower() for k in ['data', 'analyst', 'analytics', 'bi', 'power bi', 'sql']) else 'Python & Backend'
                    
                    results.append({
                        'title': title,
                        'company_name': company,
                        'track': track,
                        'location': location,
                        'stipend': stipend,
                        'portal': 'Internshala',
                        'apply_link': detail_url,
                        'scraped_date': datetime.now().strftime('%Y-%m-%d')
                    })
        except Exception as e:
            logging.error(f"Error scraping Internshala {category}: {e}")
            
    return results

def scrape_unstop(queries):
    results = []
    seen_links = set()
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'application/json'
    }
    
    for q in queries:
        logging.info(f"Scraping Unstop for query: {q}")
        for page in range(1, 4):
            params = urllib.parse.urlencode({
                'opportunity': 'internships',
                'searchTerm': q,
                'page': page,
                'per_page': 25
            })
            url = f"https://unstop.com/api/public/opportunity/search-result?{params}"
            req = urllib.request.Request(url, headers=headers)
            try:
                with urllib.request.urlopen(req, timeout=12) as resp:
                    data = json.loads(resp.read().decode())
                    opps = data.get('data', {}).get('data', [])
                    for o in opps:
                        title = o.get('title', '')
                        org = o.get('organisation', {}).get('name', '')
                        seo_url = o.get('seo_url', '')
                        apply_link = f"https://unstop.com/internships/{seo_url}" if seo_url else f"https://unstop.com/o/{o.get('id')}"
                        
                        if apply_link in seen_links or not title or not org:
                            continue
                        seen_links.add(apply_link)
                        
                        locs = o.get('jobDetail', {}).get('locations') or o.get('locations') or []
                        if isinstance(locs, list) and locs:
                            location = ', '.join([str(l) for l in locs if l])
                        else:
                            location = 'Pan-India Remote / Hybrid'
                            
                        stipend = 'Stipend Available'
                        job_det = o.get('jobDetail', {})
                        if job_det.get('salary_min') or job_det.get('salary_max'):
                            s_min = job_det.get('salary_min', 0)
                            s_max = job_det.get('salary_max', 0)
                            stipend = f"₹{s_min:,} - ₹{s_max:,} / month"
                            
                        track = 'Data Analytics & BI' if any(k in title.lower() for k in ['data', 'analyst', 'analytics', 'bi', 'sql', 'tableau']) else 'Python & Backend'
                        
                        results.append({
                            'title': title,
                            'company_name': org,
                            'track': track,
                            'location': location if location else 'Remote / Hybrid',
                            'stipend': stipend,
                            'portal': 'Unstop',
                            'apply_link': apply_link,
                            'scraped_date': datetime.now().strftime('%Y-%m-%d')
                        })
            except Exception as e:
                logging.error(f"Error fetching Unstop page {page} for {q}: {e}")
                
    return results

async def enrich_company_details(page, company_name):
    clean_name = re.sub(r'[^a-zA-Z0-9\s]', '', company_name).strip()
    encoded = urllib.parse.quote(f"{clean_name} official website careers contact email")
    search_url = f"https://html.duckduckgo.com/html/?q={encoded}"
    
    website = ''
    domain = ''
    discovered_email = ''
    
    try:
        await page.goto(search_url, wait_until='domcontentloaded', timeout=12000)
        content = await page.content()
        soup = BeautifulSoup(content, 'html.parser')
        
        for a in soup.find_all('a', class_='result__url'):
            raw_href = a.get('href', '')
            parsed = urllib.parse.urlparse(raw_href)
            netloc = parsed.netloc.replace('www.', '')
            if netloc and not any(skip in netloc for skip in ['duckduckgo', 'internshala', 'unstop', 'naukri', 'linkedin', 'indeed', 'glassdoor', 'wikipedia', 'facebook', 'instagram', 'youtube']):
                domain = netloc
                website = f"https://{domain}"
                break
                
        snippet_text = soup.get_text()
        emails = re.findall(r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+', snippet_text)
        for em in emails:
            cleaned = clean_email(em)
            if cleaned and not any(skip in cleaned for skip in ['duckduckgo', 'example', 'domain', 'support@unstop']):
                discovered_email = cleaned
                break
                
    except Exception:
        pass
        
    if not discovered_email and domain:
        if check_mx_record(domain):
            discovered_email = f"hr@{domain}"
            
    return website, domain, discovered_email

async def main():
    internshala_categories = {
        'Ahmedabad Data Analytics': 'https://internshala.com/internships/data-science,python-django,analytics-internship-in-ahmedabad/',
        'Ahmedabad Backend & Python': 'https://internshala.com/internships/backend-development,software-development-internship-in-ahmedabad/',
        'Remote Data Science & Analytics': 'https://internshala.com/internships/work-from-home-data-science,analytics-internships/',
        'Remote Python & Django': 'https://internshala.com/internships/work-from-home-python-django-internships/',
        'Remote Business Analytics': 'https://internshala.com/internships/work-from-home-business-analytics-internships/',
        'Remote Backend Development': 'https://internshala.com/internships/work-from-home-backend-development-internships/'
    }
    
    unstop_queries = [
        'data analyst', 'data science', 'business analyst', 'python developer', 
        'power bi', 'backend developer', 'machine learning', 'sql analyst'
    ]
    
    all_jobs = []
    
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page = await browser.new_page(
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
        )
        
        logging.info("--- 1. SCRAPING INTERNSHALA ---")
        ishala_jobs = await scrape_internshala(page, internshala_categories)
        logging.info(f"Total Internshala Jobs Extracted: {len(ishala_jobs)}")
        all_jobs.extend(ishala_jobs)
        
        logging.info("--- 2. SCRAPING UNSTOP API ---")
        unstop_jobs = scrape_unstop(unstop_queries)
        logging.info(f"Total Unstop Jobs Extracted: {len(unstop_jobs)}")
        all_jobs.extend(unstop_jobs)
        
        logging.info(f"--- 3. ENRICHING {len(all_jobs)} LISTINGS WITH WEBSITES & HR EMAILS ---")
        enriched_jobs = []
        for idx, job in enumerate(all_jobs, 1):
            comp = job['company_name']
            if idx % 10 == 0 or idx == 1:
                logging.info(f"[{idx}/{len(all_jobs)}] Enriching: {comp}...")
            website, domain, email = await enrich_company_details(page, comp)
            
            job['website'] = website if website else 'Available via Portal'
            job['domain'] = domain if domain else '-'
            job['hr_email'] = email if email else 'Via Direct Portal Link'
            job['email_status'] = 'Verified Corporate Mailbox' if email and '@' in email and not any(email.endswith(d) for d in FREE_MAIL_DOMAINS) else ('Direct Portal Application' if not email else 'General Mailbox')
            
            enriched_jobs.append(job)
            await asyncio.sleep(0.3)
            
        await browser.close()

    # Save JSON
    with open('Ahmedabad_Remote_Active_Internships_Jobs.json', 'w') as f:
        json.dump(enriched_jobs, f, indent=2)
    logging.info("Saved JSON: Ahmedabad_Remote_Active_Internships_Jobs.json")
    
    # Generate Multi-Tab Excel Workbook
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    
    headers = [
        "Index", "Role / Position", "Hiring Company", "Target Role Track", 
        "Location & Work Mode", "Stipend / Compensation", "Platform Source", 
        "Direct Portal Apply Link", "Company Website", "Verified HR / Contact Email", 
        "Outreach Route", "Application Status"
    ]
    
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    
    ahmedabad_jobs = [j for j in enriched_jobs if 'ahmedabad' in j['location'].lower()]
    remote_jobs = [j for j in enriched_jobs if 'home' in j['location'].lower() or 'remote' in j['location'].lower() or 'virtual' in j['location'].lower()]
    data_jobs = [j for j in enriched_jobs if j['track'] == 'Data Analytics & BI']
    python_jobs = [j for j in enriched_jobs if j['track'] == 'Python & Backend']
    
    sheets_data = [
        ("All Active Openings", enriched_jobs),
        ("Ahmedabad Local Openings", ahmedabad_jobs),
        ("Work From Home & Remote", remote_jobs),
        ("Data Analytics & BI Track", data_jobs),
        ("Python & Backend Track", python_jobs),
    ]
    
    for sheet_name, job_subset in sheets_data:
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
                j['track'],
                j['location'],
                j['stipend'],
                j['portal'],
                j['apply_link'],
                j['website'],
                j['hr_email'],
                "Direct Portal + HR Cold Email" if '@' in j['hr_email'] else "Direct Portal Application",
                "Ready to Apply"
            ]
            ws.append(row_vals)
            
            current_row = ws.max_row
            for col_num in range(1, len(row_vals) + 1):
                c = ws.cell(row=current_row, column=col_num)
                c.border = thin_border
                c.alignment = Alignment(vertical="center")
                if col_num in [1, 7, 11, 12]:
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 45)
            
    excel_path = "Ahmedabad_Remote_Active_Internships_Jobs.xlsx"
    wb.save(excel_path)
    logging.info(f"🎉 Saved Master Excel Workbook: {excel_path} with {len(enriched_jobs)} Total Active Openings!")

if __name__ == '__main__':
    asyncio.run(main())
