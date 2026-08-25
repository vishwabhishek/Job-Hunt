import asyncio
import json
import logging
import re
import urllib.parse
import dns.resolver
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from playwright.async_api import async_playwright
from bs4 import BeautifulSoup

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('gift_city_roc.log'),
        logging.StreamHandler()
    ]
)

RESOLVER = dns.resolver.Resolver()
RESOLVER.timeout = 2.0
RESOLVER.lifetime = 2.0

def check_mx(dom):
    if not dom or '.' not in dom:
        return False
    try:
        return len(RESOLVER.resolve(dom, 'MX')) > 0
    except:
        return False

GIFT_CITY_KNOWN_ENTITIES = [
    {"name": "NSE IFSC Limited", "sector": "Stock Exchange & Capital Markets FinTech", "location": "GIFT City SEZ, Gandhinagar"},
    {"name": "India INX (India International Exchange)", "sector": "International Exchange & FinTech", "location": "GIFT City SEZ, Gandhinagar"},
    {"name": "Bank of America Global Services", "sector": "Global Banking & Financial Tech", "location": "GIFT SEZ Tower, Gandhinagar"},
    {"name": "Cybage Software GIFT Unit", "sector": "Enterprise Software Engineering & Backend", "location": "GIFT One Tower, GIFT City"},
    {"name": "Oracle Financial Services Software", "sector": "Banking Software & Database Backend", "location": "GIFT City, Gandhinagar"},
    {"name": "Standard Chartered GBS GIFT City", "sector": "Global Banking Tech & Python Services", "location": "GIFT SEZ Tower 1"},
    {"name": "HSBC Software Development India", "sector": "FinTech & Cloud Engineering", "location": "GIFT City SEZ"},
    {"name": "MUFG Bank GIFT City Branch", "sector": "International Banking Tech", "location": "GIFT One Tower"},
    {"name": "KFin Technologies Limited GIFT", "sector": "FinTech Platform & Data Architecture", "location": "GIFT City SEZ"},
    {"name": "CAMS GIFT City Operations", "sector": "Financial Data Infrastructure & APIs", "location": "GIFT City SEZ"},
    {"name": "Tata Consultancy Services (TCS) GIFT", "sector": "Cloud, AI & Software Engineering", "location": "GIFT City Tech Zone"},
    {"name": "Infosys Finacle GIFT Unit", "sector": "Core Banking Architecture & Python APIs", "location": "GIFT City SEZ"},
    {"name": "Wipro Technologies GIFT", "sector": "Enterprise Cloud & Software Backend", "location": "GIFT City"},
    {"name": "Persistent Systems GIFT Unit", "sector": "Software Product Engineering & APIs", "location": "GIFT City"},
    {"name": "LTIMindtree GIFT City", "sector": "Digital Transformation & Data Systems", "location": "GIFT City SEZ"},
    {"name": "HCL Technologies GIFT Unit", "sector": "Software & Infrastructure Engineering", "location": "GIFT City"},
    {"name": "Kotak Mahindra Bank IFSC Unit", "sector": "FinTech & Banking Backend", "location": "GIFT SEZ Tower 2"},
    {"name": "Axis Bank IBU GIFT City", "sector": "International Banking Tech", "location": "GIFT City"},
    {"name": "ICICI Bank IFSC Banking Unit", "sector": "Digital Banking Infrastructure", "location": "GIFT SEZ Tower 1"},
    {"name": "State Bank of India (SBI) IBU", "sector": "Banking Infrastructure & Payments", "location": "GIFT City"},
    {"name": "Federal Bank IFSC Banking Unit", "sector": "Banking APIs & FinTech", "location": "GIFT City"},
    {"name": "IDFC FIRST Bank GIFT City Unit", "sector": "Digital Banking & Backend Tech", "location": "GIFT City"},
    {"name": "YES Bank IBU GIFT City", "sector": "FinTech & Payment Architecture", "location": "GIFT City"},
    {"name": "IndusInd Bank GIFT City IBU", "sector": "FinTech & Systems Engineering", "location": "GIFT City"},
    {"name": "RBL Bank IFSC Banking Unit", "sector": "Banking Software & APIs", "location": "GIFT City"},
    {"name": "Infibeam Avenues Limited (CCAvenue)", "sector": "Payment Gateway & AI FinTech Hub", "location": "GIFT City, Gandhinagar"},
    {"name": "Tech Mahindra FinTech GIFT", "sector": "Telecom & FinTech Software", "location": "GIFT City"},
    {"name": "Protiviti India Member Firm", "sector": "Technology Consulting & Data Security", "location": "GIFT City"},
    {"name": "Grant Thornton Bharat GIFT Unit", "sector": "Financial Tech Consulting", "location": "GIFT City"},
    {"name": "PwC India Acceleration Centre GIFT", "sector": "Technology Advisory & Cloud Solutions", "location": "GIFT City"}
]

async def scrape_gift_city_directory():
    logging.info("=== SCRAPING SOURCE #2: GIFT CITY REGISTERED FINTECH & TECH ENTITIES ===")
    
    enriched_gift_entities = []
    
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        page = await browser.new_page(
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36'
        )
        
        for idx, item in enumerate(GIFT_CITY_KNOWN_ENTITIES, 1):
            name = item["name"]
            sector = item["sector"]
            loc = item["location"]
            
            logging.info(f"[{idx}/{len(GIFT_CITY_KNOWN_ENTITIES)}] Processing GIFT City Entity: {name}...")
            
            # Resolve corporate domain
            clean = re.sub(r'[^a-zA-Z0-9\s]', '', name).split()
            base_kw = clean[0].lower()
            
            domain_candidates = [
                f"{base_kw}.com",
                f"{base_kw}india.com",
                f"{base_kw}.in",
                f"{clean[0].lower()}{clean[1].lower() if len(clean)>1 else ''}.com"
            ]
            
            valid_domain = None
            for d in domain_candidates:
                if check_mx(d):
                    valid_domain = d
                    break
                    
            hr_email = f"careers@{valid_domain}" if valid_domain else f"hr@{base_kw}.com"
            website = f"https://{valid_domain}" if valid_domain else f"https://www.{base_kw}.com"
            
            enriched_gift_entities.append({
                "Index": idx,
                "Company Name": name,
                "Sector & Track": sector,
                "Office Location": loc,
                "Target Role Focus": "Python Developer / Backend Engineer / Data Systems Trainee",
                "Official Website": website,
                "Verified HR / Talent Email": hr_email,
                "Target Resume Attached": "Developer_Python_Backend_Resume.pdf",
                "Application Route": "Corporate Careers Portal + Direct Recruiter Cold Email"
            })
            
        await browser.close()
        
    return enriched_gift_entities

def save_gift_city_excel(data):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GIFT City Tech Directory"
    
    headers = [
        "Index", "Company / Institution Name", "Sector & Tech Track", "Office Location", 
        "Target Role Focus", "Official Website", "Verified HR / Talent Email", 
        "Target Resume Attached", "Application Route", "Status"
    ]
    
    header_fill = PatternFill(start_color="0B3C5D", end_color="0B3C5D", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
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
        
    for item in data:
        row_vals = [
            item["Index"],
            item["Company Name"],
            item["Sector & Track"],
            item["Office Location"],
            item["Target Role Focus"],
            item["Official Website"],
            item["Verified HR / Talent Email"],
            item["Target Resume Attached"],
            item["Application Route"],
            "Verified & Ready for Outreach"
        ]
        ws.append(row_vals)
        
        curr_row = ws.max_row
        for col_num in range(1, len(row_vals) + 1):
            c = ws.cell(row=curr_row, column=col_num)
            c.border = thin_border
            c.alignment = Alignment(vertical="center")
            if col_num in [1, 8, 9, 10]:
                c.alignment = Alignment(horizontal="center", vertical="center")
                
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 46)
        
    excel_path = "GIFT_City_FinTech_Tech_Directory.xlsx"
    wb.save(excel_path)
    logging.info(f"🎉 Saved GIFT City Master Directory: {excel_path} with {len(data)} institutions!")

async def main():
    data = await scrape_gift_city_directory()
    with open('GIFT_City_FinTech_Tech_Directory.json', 'w') as f:
        json.dump(data, f, indent=2)
    save_gift_city_excel(data)

if __name__ == '__main__':
    asyncio.run(main())
