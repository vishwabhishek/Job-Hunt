import re
import os
import json
import pandas as pd
from urllib.parse import urlparse

EMAIL_REGEX = re.compile(r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+')
PHONE_REGEX = re.compile(r'(?:\+?91[-.\s]?)?[6-9]\d{9}\b')
URL_REGEX = re.compile(r'https?://[^\s/$.?#].[^\s]*|www\.[^\s/$.?#].[^\s]*|[a-zA-Z0-9-]+\.(?:com|in|io|org|net|co|ai|tech|co\.in)')

FREE_MAIL_PROVIDERS = {'gmail.com', 'yahoo.com', 'hotmail.com', 'outlook.com', 'icloud.com', 'protonmail.com', 'rediffmail.com', 'zoho.com'}

HR_DESIGNATION_KEYWORDS = [
    'human resources', 'talent acquisition', 'head hr', 'head of hr', 'hr head',
    'recruitment', 'recruiter', 'people officer', 'hr director', 'hr manager',
    'avp - hr', 'vp - hr', 'director - hr', 'talent partner', 'people & culture',
    'hiring manager', 'people operations', 'campus recruitment'
]

DATA_ROLE_KEYWORDS = [
    'data analyst', 'business analyst', 'data scientist', 'data science',
    'data engineer', 'machine learning', 'ai intern', 'analytics intern',
    'generative ai', 'python developer', 'mis analyst', 'bi analyst'
]

INDIAN_CITIES = [
    'Ahmedabad', 'Gandhinagar', 'GIFT City', 'Vadodara', 'Surat', 'Rajkot', 'Gujarat',
    'Bengaluru', 'Bangalore', 'Pune', 'Mumbai', 'Delhi', 'New Delhi', 'Gurgaon', 'Gurugram',
    'Noida', 'Hyderabad', 'Chennai', 'Kolkata', 'Indore', 'Bhopal', 'Jaipur', 'Chandigarh',
    'Mohali', 'Kochi', 'Coimbatore', 'Remote', 'Work from home', 'WFH', 'Hybrid'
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
    if any(e.endswith(ext) for ext in ['.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.css', '.js', '.woff', '.pdf']):
        return False
    if any(dom in e for dom in ['example.com', 'domain.com', 'sentry.io', 'wixpress.com', 'schema.org', 'google.com', 'github.com', 'doe.com']):
        return False
    if '@' not in e or '.' not in e.split('@')[-1]:
        return False
    tld = e.split('.')[-1]
    if len(tld) < 2 or not tld.isalpha():
        return False
    return True

def extract_city(text):
    if not text:
        return 'Not Specified'
    for city in INDIAN_CITIES:
        if re.search(r'\b' + re.escape(city) + r'\b', text, re.I):
            if city in ['Bangalore']:
                return 'Bengaluru'
            if city in ['Gurgaon']:
                return 'Gurugram'
            if city in ['Work from home', 'WFH']:
                return 'Remote'
            return city
    return 'Other / Pan-India'

def calculate_legitimacy_score(company, person, email, domain, is_corp, designation, role_info):
    score = 0
    # Corporate email domain
    if is_corp:
        score += 35
    elif email:
        score += 15 # Free mail (Gmail/iCloud) but valid email
        
    # Company Name presence
    if company and company.lower() not in ['startup', 'personal', 'paid gig', 'n/a', 'nan', '']:
        score += 25
    elif company:
        score += 10
        
    # Person Name presence
    if person and person.lower() not in ['hr', 'recruiter', 'hr team', 'nan', '']:
        score += 20
    elif person:
        score += 10

    # Designation / Role verification
    if designation and any(k in designation.lower() for k in HR_DESIGNATION_KEYWORDS):
        score += 15
    elif role_info:
        score += 10

    # Domain / Website verified
    if domain and domain != 'Not Available':
        score += 5

    return min(score, 100)

def parse_full_hr_dataset(excel_path="7500+ Leaked HR's list.xlsx"):
    df = pd.read_excel(excel_path)
    print(f"Loaded {len(df)} raw rows from '{excel_path}'")

    parsed_records = []
    seen_emails = set()

    for idx, row in df.iterrows():
        # Get non-null cells
        cells = [clean_text(x) for x in row.values if pd.notna(x) and clean_text(x) != '']
        if not cells:
            continue

        row_str = ' '.join(cells)
        
        # Skip header rows
        if any(h in row_str.lower() for h in ['recruiteconnectpro', 'follow linkedin for more updates', 'company name person name email']):
            continue

        # Extract all emails in row
        emails = [e.lower() for e in EMAIL_REGEX.findall(row_str) if is_valid_email(e)]
        if not emails:
            continue

        primary_email = emails[0]
        # Skip duplicates if already processed
        if primary_email in seen_emails:
            continue
        seen_emails.add(primary_email)

        alt_emails = emails[1:] if len(emails) > 1 else []

        # Extract phone numbers
        phones = PHONE_REGEX.findall(row_str)
        phone = phones[0] if phones else ''

        # Email domain & Corporate classification
        email_domain = primary_email.split('@')[-1]
        is_corporate = email_domain not in FREE_MAIL_PROVIDERS

        # Intelligent Field Extraction depending on row pattern
        company_name = ''
        person_name = ''
        designation = ''
        role_type = ''
        location = ''
        website = ''

        # Pattern A: 5 columns [Company, Person, Email, Location, Website]
        # Pattern B: [ID, Company, Person, Email1, Email2, Location, Website, Industry]
        # Pattern C: [Company, Role, Criteria, Location, Email]
        # Pattern D: [ID, Person, Email, Title, Company]
        # Pattern E: [Person, Email, Title, Company]

        # Let's inspect by matching designations or job roles
        has_data_role = False
        for k in DATA_ROLE_KEYWORDS:
            if re.search(r'\b' + re.escape(k) + r'\b', row_str, re.I):
                has_data_role = True
                role_type = k.title()
                break

        has_hr_title = False
        for k in HR_DESIGNATION_KEYWORDS:
            if re.search(r'\b' + re.escape(k) + r'\b', row_str, re.I):
                has_hr_title = True
                break

        # Positional classification heuristics:
        if len(cells) >= 4 and any('@' in cells[2] for _ in [1]):
            # Typical format: [Company, Person, Email, Location, Website] or [ID, Person, Email, Designation, Company]
            if cells[0].isdigit():
                # [ID, Person, Email, Title, Company] or [ID, Company, Person, Email, Location]
                if has_hr_title and len(cells) >= 5:
                    person_name = cells[1]
                    designation = cells[3]
                    company_name = cells[4]
                else:
                    company_name = cells[1]
                    person_name = cells[2]
                    location = cells[4] if len(cells) > 4 else ''
            else:
                company_name = cells[0]
                person_name = cells[1]
                location = cells[3] if len(cells) > 3 else ''
                website = cells[4] if len(cells) > 4 else ''

        elif has_data_role:
            # e.g., [Company, "Data Analyst Intern", "0-2 years", "Location", "Email"]
            company_name = cells[0]
            designation = cells[1] if len(cells) > 1 else 'Data Analyst Hiring'
            location = cells[3] if len(cells) > 3 else ''
            role_type = "Data Analyst / Analytics"

        elif has_hr_title:
            # e.g., [Person, Email, Title, Company]
            person_name = cells[0] if not cells[0].isdigit() else (cells[1] if len(cells) > 1 else '')
            for c in cells:
                if any(h in c.lower() for h in HR_DESIGNATION_KEYWORDS):
                    designation = c
                elif c != person_name and '@' not in c and not c.isdigit() and len(c) > 2:
                    company_name = c

        else:
            # Fallback assignment
            for c in cells:
                if '@' in c:
                    continue
                if not company_name and len(c) > 2 and not c.isdigit():
                    company_name = c
                elif not person_name and len(c) > 2 and not c.isdigit():
                    person_name = c

        # Extract website from cells or domain
        if not website:
            for c in cells:
                if (c.startswith('http') or 'www.' in c) and '@' not in c:
                    website = c
                    break
        if not website and is_corporate:
            website = f"https://{email_domain}"

        # Clean Company Name
        company_name = re.sub(r'^(?:https?://)?(?:www\.)?', '', company_name).split('/')[0]
        company_name = re.sub(r'^\d+\s+', '', company_name).strip(' -|@')
        if not company_name and is_corporate:
            company_name = email_domain.split('.')[0].capitalize()

        # Clean Person Name
        if person_name == company_name or '@' in person_name or person_name.isdigit():
            person_name = 'Hiring Team'
        if not person_name:
            person_name = 'Hiring Team'

        # Infer Location from text
        detected_city = extract_city(row_str)
        if location and location != 'Not Specified':
            final_location = extract_city(location)
            if final_location == 'Other / Pan-India':
                final_location = location
        else:
            final_location = detected_city

        # Tag category
        if has_data_role:
            category_tag = "Data Analyst & AI Hiring"
        elif has_hr_title or is_corporate:
            category_tag = "HR & Talent Leadership"
        else:
            category_tag = "Startup / Tech Direct"

        # Calculate Legitimacy Score (0-100)
        legit_score = calculate_legitimacy_score(
            company_name, person_name, primary_email, website, is_corporate, designation, role_type
        )
        
        if legit_score >= 80:
            legit_badge = "High (Verified Recruiter / Corporate)"
        elif legit_score >= 50:
            legit_badge = "Medium (Corporate General / Valid Contact)"
        else:
            legit_badge = "Fair (Startup / Personal Mailbox)"

        parsed_records.append({
            "company_name": company_name if company_name else "Tech Enterprise",
            "contact_person": person_name,
            "primary_email": primary_email,
            "alt_emails": ', '.join(alt_emails) if alt_emails else '-',
            "phone_number": phone if phone else '-',
            "designation_role": designation if designation else (role_type if role_type else "HR / Talent Acquisition"),
            "category_tag": category_tag,
            "location_city": final_location,
            "email_domain": email_domain,
            "is_corporate_domain": "Yes" if is_corporate else "No (Gmail/iCloud/Yahoo)",
            "official_website": website if website else "Not Available",
            "legitimacy_score": legit_score,
            "legitimacy_badge": legit_badge
        })

    print(f"Successfully extracted {len(parsed_records)} structured, deduplicated HR leads!")
    return parsed_records

if __name__ == '__main__':
    recs = parse_full_hr_dataset()
    df_out = pd.DataFrame(recs)
    print("\nExtraction Summary:")
    print("Total Unique Leads:", len(df_out))
    print("Corporate Domain Ratio:", f"{(df_out['is_corporate_domain'] == 'Yes').mean() * 100:.1f}%")
    print("\nCategory Distribution:")
    print(df_out['category_tag'].value_counts())
    print("\nTop Locations:")
    print(df_out['location_city'].value_counts().head(12))
    print("\nLegitimacy Badge Distribution:")
    print(df_out['legitimacy_badge'].value_counts())
