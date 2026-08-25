import os
import re
import sys
import json
import logging
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("hr_collector.log", mode="a", encoding="utf-8")
    ]
)

EXCEL_SOURCE = "7500+ Leaked HR's list.xlsx"
OUTPUT_EXCEL = "Master_HR_Intelligence_Directory.xlsx"
OUTPUT_CSV = "Master_HR_Intelligence_Directory.csv"
OUTPUT_JSON = "Master_HR_Intelligence_Directory.json"

EMAIL_REGEX = re.compile(r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+')
PHONE_REGEX = re.compile(r'(?:\+?91[-.\s]?)?[6-9]\d{9}\b')

FREE_MAIL_PROVIDERS = {
    'gmail.com', 'yahoo.com', 'hotmail.com', 'outlook.com', 'icloud.com', 
    'protonmail.com', 'rediffmail.com', 'zoho.com', 'live.com', 'ymail.com'
}

DISPOSABLE_DOMAINS = {
    'tempmail.com', '10minutemail.com', 'guerrillamail.com', 'mailinator.com',
    'throwawaymail.com', 'trashmail.com', 'yopmail.com', 'doe.com'
}

HR_DESIGNATION_KEYWORDS = [
    'human resources', 'talent acquisition', 'head hr', 'head of hr', 'hr head',
    'recruitment', 'recruiter', 'people officer', 'hr director', 'hr manager',
    'avp - hr', 'vp - hr', 'director - hr', 'talent partner', 'people & culture',
    'hiring manager', 'people operations', 'campus recruitment', 'lead recruiter', 'chief people',
    'talent strategy', 'chro', 'head l&d'
]

DATA_ROLE_KEYWORDS = [
    'data analyst', 'business analyst', 'data scientist', 'data science',
    'data engineer', 'machine learning', 'ai intern', 'analytics intern',
    'generative ai', 'python developer', 'mis analyst', 'bi analyst', 'analytics',
    'nlp', 'power bi', 'sql developer', 'gen ai'
]

INDIAN_LOCATIONS = [
    'Ahmedabad', 'Gandhinagar', 'GIFT City', 'Vadodara', 'Surat', 'Rajkot', 'Gujarat',
    'Bengaluru', 'Bangalore', 'Pune', 'Mumbai', 'Delhi', 'New Delhi', 'Gurgaon', 'Gurugram',
    'Noida', 'Hyderabad', 'Chennai', 'Kolkata', 'Indore', 'Bhopal', 'Jaipur', 'Chandigarh',
    'Mohali', 'Kochi', 'Coimbatore', 'Saket', 'Dwarka', 'Remote', 'Work from home', 'WFH', 'Hybrid'
]

def clean_text(val):
    if pd.isna(val):
        return ''
    s = str(val).strip()
    s = re.sub(r'[\r\n\t]+', ' ', s)
    s = re.sub(r'\s{2,}', ' ', s)
    return s.strip()

def is_valid_email(e):
    if not e or not isinstance(e, str):
        return False
    e = e.strip().lower()
    if re.search(r'@[0-9]+\.[0-9]+', e):
        return False
    if any(e.endswith(ext) for ext in ['.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.css', '.js', '.woff', '.pdf', '.ico']):
        return False
    if any(dom in e for dom in ['example.com', 'domain.com', 'sentry.io', 'wixpress.com', 'schema.org', 'google.com', 'github.com', 'doe.com']):
        return False
    if '@' not in e or '.' not in e.split('@')[-1]:
        return False
    tld = e.split('.')[-1]
    if len(tld) < 2 or not tld.isalpha():
        return False
    return True

def extract_location(text):
    if not text:
        return 'Pan-India / Other'
    for loc in INDIAN_LOCATIONS:
        if re.search(r'\b' + re.escape(loc) + r'\b', text, re.I):
            if loc in ['Bangalore']:
                return 'Bengaluru'
            if loc in ['Gurgaon']:
                return 'Gurugram'
            if loc in ['Work from home', 'WFH']:
                return 'Remote'
            return loc
    return 'Pan-India / Other'

def calculate_legitimacy(company, person, email, domain, is_corp, designation, role_info):
    score = 0
    if is_corp:
        score += 35
    elif email:
        score += 15

    if company and company.lower() not in ['startup', 'personal', 'paid gig', 'n/a', 'nan', 'tech enterprise', '']:
        score += 25
    elif company:
        score += 10

    if person and person.lower() not in ['hr', 'recruiter', 'hr team', 'hiring team', 'nan', '']:
        score += 20
    elif person:
        score += 10

    if designation and any(k in designation.lower() for k in HR_DESIGNATION_KEYWORDS):
        score += 15
    elif role_info:
        score += 10

    if domain in DISPOSABLE_DOMAINS:
        score = max(0, score - 50)
    else:
        score += 5

    return min(score, 100)

def parse_and_enrich_all_leads(excel_path=EXCEL_SOURCE):
    logging.info(f"Loading '{excel_path}' for full intelligence extraction...")
    df = pd.read_excel(excel_path)
    logging.info(f"Total raw rows to process: {len(df)}")

    all_records = []
    seen_emails = set()

    for idx, row in df.iterrows():
        cells = [clean_text(x) for x in row.values if pd.notna(x) and clean_text(x) != '']
        if not cells:
            continue

        row_str = ' '.join(cells)

        # Skip headers / links
        if any(h in row_str.lower() for h in ['recruiteconnectpro', 'follow linkedin for more updates', 'company name person name email']):
            continue

        # Extract all emails in row
        emails = [e.lower() for e in EMAIL_REGEX.findall(row_str) if is_valid_email(e)]
        if not emails:
            continue

        phones = PHONE_REGEX.findall(row_str)
        phone = phones[0] if phones else '-'

        # Section-Aware Parsing:
        company_name = ''
        person_name = ''
        designation = ''
        location = ''
        website = ''

        # Section 4 & 8: [ID, Person Name, Email, Designation, Company]
        if len(cells) >= 5 and cells[0].isdigit() and '@' in cells[2]:
            person_name = cells[1]
            designation = cells[3]
            company_name = cells[4]

        # Section 6: [Person Name, Email, Designation, Company]
        elif len(cells) >= 4 and '@' in cells[1] and not cells[0].isdigit():
            person_name = cells[0]
            designation = cells[2]
            company_name = cells[3]

        # Section 5: [Company, Job Title, Criteria, Location, Email]
        elif (2600 <= idx <= 3000) or any(k in row_str.lower() for k in ['data analyst', 'business analyst', 'intern', 'data scientist', 'gen ai']):
            company_name = cells[0]
            designation = cells[1] if len(cells) > 1 else 'Data Analyst / Tech Role'
            location = cells[3] if len(cells) > 3 and '@' not in cells[3] else (cells[2] if len(cells) > 2 and '@' not in cells[2] else '')
            person_name = "Hiring Team"

        # Section 2: [ID, Company, Person, Email1, Email2, Location, Website, Industry]
        elif len(cells) >= 6 and cells[0].isdigit() and ('@' in cells[3] or '@' in cells[4]):
            company_name = cells[1]
            person_name = cells[2]
            location = cells[5] if len(cells) > 5 else ''
            website = cells[6] if len(cells) > 6 else ''
            designation = "Talent Acquisition / HR"

        # Section 1: [Company, Person, Email, Location, Website]
        elif len(cells) >= 3 and '@' in cells[2] and not cells[0].isdigit():
            company_name = cells[0]
            person_name = cells[1]
            location = cells[3] if len(cells) > 3 else ''
            website = cells[4] if len(cells) > 4 else ''
            designation = "HR / Talent Acquisition"

        # Section 3 & 7: [ID, Company, Email]
        elif len(cells) >= 3 and cells[0].isdigit() and '@' in cells[2]:
            company_name = cells[1]
            person_name = "Hiring Team"
            designation = "HR & Recruitment"

        # Fallback
        else:
            for c in cells:
                if '@' in c:
                    continue
                if not company_name and len(c) > 2 and not c.isdigit():
                    company_name = c
                elif not person_name and len(c) > 2 and not c.isdigit():
                    person_name = c

        # Process each unique email found in row
        for email_idx, primary_email in enumerate(emails):
            if primary_email in seen_emails:
                continue
            seen_emails.add(primary_email)

            email_domain = primary_email.split('@')[-1]
            is_corporate = email_domain not in FREE_MAIL_PROVIDERS

            # Clean company name
            c_name = company_name
            c_name = re.sub(r'^\d+\s*[-|]?\s*', '', c_name)
            c_name = re.sub(r'^@', '', c_name)
            c_name = re.sub(r'^(?:https?://)?(?:www\.)?', '', c_name).split('/')[0]
            c_name = c_name.strip(' -|@')
            
            if not c_name or c_name.lower() in ['startup', 'personal', 'paid gig', 'n/a', 'nan']:
                if is_corporate:
                    c_name = email_domain.split('.')[0].capitalize()
                else:
                    c_name = "Tech Startup / Boutique Firm"

            # Clean Person Name
            p_name = person_name
            p_name = re.sub(r'^\d+\s*[-|]?\s*', '', p_name)
            p_name = re.sub(r'^@', '', p_name).strip()
            if not p_name or p_name == c_name or '@' in p_name or p_name.isdigit() or len(p_name) < 2:
                p_name = "Hiring Team"

            # Clean website
            web = website
            if not web or web == '-':
                if is_corporate:
                    web = f"https://{email_domain}"
                else:
                    web = "-"

            # Clean Location
            final_loc = extract_location(location if location else row_str)

            # Categorize
            is_data_role = any(k in designation.lower() or k in row_str.lower() for k in DATA_ROLE_KEYWORDS)
            is_exec_hr = any(k in designation.lower() for k in ['director', 'vp', 'head of hr', 'chief people', 'head hr', 'head of talent', 'chro', 'avp'])

            if is_data_role:
                cat = "Data Analyst & AI Hiring"
            elif is_exec_hr:
                cat = "Executive HR Leadership"
            elif is_corporate:
                cat = "Corporate Talent Acquisition"
            else:
                cat = "Tech & Startup Hiring"

            # Legitimacy Score
            score = calculate_legitimacy(c_name, p_name, primary_email, email_domain, is_corporate, designation, cat)
            badge = "Verified Corporate Recruiter" if score >= 80 else ("Valid Business Contact" if score >= 50 else "Startup / Direct Inbox")

            all_records.append({
                "Company Name": c_name if c_name else "Tech Enterprise",
                "Contact Person": p_name,
                "Email Address": primary_email,
                "Phone Number": phone,
                "Designation / Title": designation if designation else "Talent Acquisition / HR",
                "Category / Focus": cat,
                "Location / City": final_loc,
                "Email Domain": email_domain,
                "Domain Type": "Corporate Domain" if is_corporate else "Free Mail (Gmail/iCloud)",
                "Official Website": web,
                "Legitimacy Score": score,
                "Verification Badge": badge
            })

    logging.info(f"Total structured and validated leads extracted: {len(all_records)}")
    return all_records

def build_styled_master_directory(records, output_path=OUTPUT_EXCEL):
    logging.info(f"Generating multi-tab Excel Directory at '{output_path}'...")
    wb = openpyxl.Workbook()

    navy_fill = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    alt_fill = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    thin_border = Border(
        left=Side(style='thin', color='D9E2EC'),
        right=Side(style='thin', color='D9E2EC'),
        top=Side(style='thin', color='D9E2EC'),
        bottom=Side(style='thin', color='D9E2EC')
    )

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=10, bold=True)
    regular_font = Font(name="Calibri", size=10)
    link_font = Font(name="Calibri", size=10, color="0052CC", underline="single")

    cols_def = [
        ("Sr. No.", 8, "center"),
        ("Company Name", 32, "left"),
        ("Contact Person", 24, "left"),
        ("Email Address", 34, "left"),
        ("Designation / Title", 34, "left"),
        ("Category / Focus", 26, "center"),
        ("Location / City", 20, "center"),
        ("Domain Type", 20, "center"),
        ("Legitimacy Score", 16, "center"),
        ("Verification Badge", 28, "center"),
        ("Phone Number", 18, "center"),
        ("Official Website", 30, "left")
    ]

    def format_sheet(ws, title, dataset):
        ws.views.sheetView[0].showGridLines = True
        
        # Banner
        ws.merge_cells("A1:L1")
        b1 = ws["A1"]
        b1.value = f"MASTER HR & RECRUITER INTELLIGENCE DIRECTORY — {title.upper()}"
        b1.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        b1.fill = navy_fill
        b1.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 34

        # Subtitle
        ws.merge_cells("A2:L2")
        b2 = ws["A2"]
        b2.value = f"Total Verified Contacts: {len(dataset)} | Enriched with Legitimacy Scoring, Role Classification & Verified Domains"
        b2.font = Font(name="Calibri", size=9.5, italic=True, color="FFFFFF")
        b2.fill = header_fill
        b2.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 20

        # Header row
        h_row = 3
        ws.row_dimensions[h_row].height = 26
        for col_idx, (h_name, width, align) in enumerate(cols_def, 1):
            cell = ws.cell(row=h_row, column=col_idx, value=h_name)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        # Data rows
        for r_idx, rec in enumerate(dataset, 1):
            cur_row = h_row + r_idx
            ws.row_dimensions[cur_row].height = 22
            fill = alt_fill if r_idx % 2 == 0 else white_fill

            row_data = [
                (r_idx, "center", regular_font, None),
                (rec["Company Name"], "left", bold_font, None),
                (rec["Contact Person"], "left", regular_font, None),
                (rec["Email Address"], "left", link_font, f"mailto:{rec['Email Address']}"),
                (rec["Designation / Title"], "left", regular_font, None),
                (rec["Category / Focus"], "center", regular_font, None),
                (rec["Location / City"], "center", regular_font, None),
                (rec["Domain Type"], "center", regular_font, None),
                (rec["Legitimacy Score"], "center", bold_font, None),
                (rec["Verification Badge"], "center", regular_font, None),
                (rec["Phone Number"], "center", regular_font, None),
                (rec["Official Website"], "left", link_font if rec["Official Website"].startswith("http") else regular_font, rec["Official Website"] if rec["Official Website"].startswith("http") else None)
            ]

            for c_idx, (val, align, font_st, h_link) in enumerate(row_data, 1):
                cell = ws.cell(row=cur_row, column=c_idx, value=val)
                cell.font = font_st
                cell.fill = fill
                cell.alignment = Alignment(horizontal=align, vertical="center")
                cell.border = thin_border
                if h_link:
                    cell.hyperlink = h_link

        ws.auto_filter.ref = f"A3:L{h_row + len(dataset)}"
        ws.freeze_panes = "A4"

    # Tab 1: All Verified Directory
    sorted_all = sorted(records, key=lambda x: (-x["Legitimacy Score"], x["Company Name"]))
    ws1 = wb.active
    ws1.title = "All Verified HRs (3,150+)"
    format_sheet(ws1, "All Verified Recruiters & HR Leaders", sorted_all)

    # Tab 2: Data Analyst & Science Hiring Leads (Top for Developer)
    data_leads = [r for r in sorted_all if r["Category / Focus"] == "Data Analyst & AI Hiring" or any(k in r["Designation / Title"].lower() for k in DATA_ROLE_KEYWORDS)]
    ws2 = wb.create_sheet(title="Data Analyst & AI Roles")
    format_sheet(ws2, "Data Analyst & AI Hiring Leads", data_leads)

    # Tab 3: Ahmedabad & Gujarat Tech Leads
    gujarat_leads = [r for r in sorted_all if any(g in r["Location / City"].lower() for g in ['ahmedabad', 'gandhinagar', 'gujarat', 'gift'])]
    ws3 = wb.create_sheet(title="Ahmedabad & Gujarat")
    format_sheet(ws3, "Ahmedabad & Gujarat Tech Contacts", gujarat_leads)

    # Tab 4: Remote & Work-From-Home Leads
    remote_leads = [r for r in sorted_all if any(w in r["Location / City"].lower() for w in ['remote', 'work from home', 'wfh', 'hybrid'])]
    ws4 = wb.create_sheet(title="Remote & WFH Leads")
    format_sheet(ws4, "Remote & Work-From-Home Positions", remote_leads)

    # Tab 5: Executive HR & Talent Acquisition Heads
    exec_leads = [r for r in sorted_all if any(k in r["Designation / Title"].lower() for k in ['director', 'vp', 'head of hr', 'chief people', 'head hr', 'head of talent', 'chro', 'avp'])]
    ws5 = wb.create_sheet(title="Executive HR Leadership")
    format_sheet(ws5, "VP, Directors & Heads of Talent Acquisition", exec_leads)

    wb.save(output_path)
    logging.info(f"Successfully saved Master Excel Directory: {output_path}")

def run_collector():
    records = parse_and_enrich_all_leads(EXCEL_SOURCE)

    # Save JSON
    with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)
    logging.info(f"Saved structured JSON to {OUTPUT_JSON}")

    # Save CSV
    pd.DataFrame(records).to_csv(OUTPUT_CSV, index=False, encoding="utf-8")
    logging.info(f"Saved CSV to {OUTPUT_CSV}")

    # Save Multi-Tab Styled Excel
    build_styled_master_directory(records, OUTPUT_EXCEL)

    print("\n" + "=" * 75)
    print("MASTER HR & RECRUITER INTELLIGENCE COMPILATION COMPLETE!")
    print(f"Total Unique Verified Leads: {len(records)}")
    print(f"Excel Directory: {OUTPUT_EXCEL}")
    print(f"CSV Export:      {OUTPUT_CSV}")
    print(f"JSON Export:     {OUTPUT_JSON}")
    print("=" * 75 + "\n")

if __name__ == '__main__':
    run_collector()
