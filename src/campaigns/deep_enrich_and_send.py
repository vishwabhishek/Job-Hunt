import os
import re
import time
import json
import random
import logging
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urljoin, urlparse, quote_plus
import requests
from bs4 import BeautifulSoup
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

import cold_email_engine
from email_templates import get_cold_email_content, clean_company_name_for_email

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("deep_enrichment.log", mode="a", encoding="utf-8")
    ]
)

EMAIL_REGEX = re.compile(r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+')
IGNORED_EXTENSIONS = ('.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.css', '.js', '.woff', '.woff2', '.ttf', '.ico', '.pdf')
JUNK_EMAIL_DOMAINS = ('example.com', 'domain.com', 'sentry.io', 'wixpress.com', 'wordpress.org', 'schema.org', 'google.com', 'github.com', 'cloudflare.com', 'jsdelivr.net', 'unpkg.com', 'doe.com')

# Known verified domains for top Ahmedabad tech companies if listing URL had WhatsApp/Calendly/Forms link
KNOWN_COMPANY_DOMAINS = {
    "Elsner Technologies": "https://www.elsner.com/",
    "Royal Technosoft": "https://royaltechnosoft.com/",
    "Third Rock Techkno": "https://www.thirdrocktechkno.com/",
    "Innovatics": "https://innovatics.in/",
    "Innoventaa Technology": "https://innoventaa.com/",
    "HorseTech Analytics": "https://www.horsetechanalytics.com/",
    "JSS DATA TECH": "https://jssdatatech.com/",
    "Technowire Data Science": "https://technowire.in/",
    "Itvedant Ahmedabad": "https://www.itvedant.com/",
}

def is_valid_email(e):
    if not e or not isinstance(e, str):
        return False
    e = e.strip().lower()
    if re.search(r'@[0-9]+\.[0-9]+', e):
        return False
    if any(e.endswith(ext) for ext in IGNORED_EXTENSIONS):
        return False
    if any(dom in e for dom in JUNK_EMAIL_DOMAINS):
        return False
    if '@' not in e or '.' not in e.split('@')[-1]:
        return False
    tld = e.split('.')[-1]
    if len(tld) < 2 or not tld.isalpha():
        return False
    return True

def deep_find_company_email(company):
    name = company.get('name', '')
    web = company.get('website', '')
    
    # Check known domain mappings
    clean_name = clean_company_name_for_email(name)
    for k, v in KNOWN_COMPANY_DOMAINS.items():
        if k.lower() in name.lower() or k.lower() in clean_name.lower():
            web = v
            break

    found_emails = set()
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
    }

    # 1. Direct website crawl (if valid HTTP web URL)
    if web and web.startswith(('http://', 'https://')) and not any(x in web for x in ['forms.gle', 'wa.me', 'whatsapp.com', 'calendly.com', 'justdial.com']):
        try:
            resp = requests.get(web, headers=headers, timeout=8, verify=False)
            if resp.status_code == 200:
                soup = BeautifulSoup(resp.text, 'html.parser')
                for mailto in soup.select('a[href^="mailto:"]'):
                    cleaned = mailto.get('href', '').replace('mailto:', '').split('?')[0]
                    if is_valid_email(cleaned):
                        found_emails.add(cleaned.lower())
                for m in EMAIL_REGEX.findall(resp.text):
                    if is_valid_email(m):
                        found_emails.add(m.lower())

                # Find subpages
                base_domain = urlparse(web).netloc
                subpages = []
                for a in soup.find_all('a', href=True):
                    full_url = urljoin(web, a['href'])
                    p = urlparse(full_url)
                    if p.netloc == base_domain:
                        pl = p.path.lower()
                        if any(k in pl for k in ['contact', 'career', 'job', 'about', 'join-us', 'reach-us', 'team']):
                            if full_url != web and full_url not in subpages:
                                subpages.append(full_url)

                for s_url in subpages[:3]:
                    try:
                        s_resp = requests.get(s_url, headers=headers, timeout=6, verify=False)
                        if s_resp.status_code == 200:
                            s_soup = BeautifulSoup(s_resp.text, 'html.parser')
                            for mailto in s_soup.select('a[href^="mailto:"]'):
                                cleaned = mailto.get('href', '').replace('mailto:', '').split('?')[0]
                                if is_valid_email(cleaned):
                                    found_emails.add(cleaned.lower())
                            for m in EMAIL_REGEX.findall(s_resp.text):
                                if is_valid_email(m):
                                    found_emails.add(m.lower())
                    except Exception:
                        pass
        except Exception as e:
            logging.debug(f"Direct crawl failed for {web}: {e}")

    # 2. Targeted search queries if no email found
    if not found_emails:
        queries = [
            f'"{clean_name}" ahmedabad email OR contact OR careers',
            f'"{clean_name}" "info@" OR "hr@" OR "careers@" ahmedabad',
            f'site:{urlparse(web).netloc} contact OR email' if web and '.' in urlparse(web).netloc else f'"{name}" ahmedabad contact'
        ]
        for q in queries:
            try:
                search_url = f"https://html.duckduckgo.com/html/?q={quote_plus(q)}"
                s_resp = requests.get(search_url, headers=headers, timeout=6)
                if s_resp.status_code == 200:
                    for m in EMAIL_REGEX.findall(s_resp.text):
                        if is_valid_email(m) and not any(x in m for x in ['duckduckgo', 'yahoo', 'bing', 'yandex', 'google']):
                            found_emails.add(m.lower())
                if found_emails:
                    break
            except Exception:
                pass

    # Sort so priority emails come first (hr@, careers@, info@, contact@, sales@, hello@)
    def sort_prio(e):
        for idx, prefix in enumerate(['hr@', 'careers@', 'talent@', 'hiring@', 'info@', 'contact@', 'sales@', 'hello@', 'business@', 'connect@', 'support@']):
            if e.startswith(prefix):
                return idx
        return 99

    sorted_emails = sorted(list(found_emails), key=sort_prio)
    return {
        'company_name': name,
        'website': web,
        'emails': sorted_emails,
        'primary_email': sorted_emails[0] if sorted_emails else ''
    }

def main():
    json_path = "Data_Analyst_Companies_Ahmedabad.json"
    with open(json_path, "r", encoding="utf-8") as f:
        records = json.load(f)

    # Filter uncontacted companies
    uncontacted = [r for r in records if not r.get("outreach_status", "").startswith("Sent")]
    logging.info(f"Starting deep discovery for {len(uncontacted)} uncontacted companies...")

    discovered_count = 0
    with ThreadPoolExecutor(max_workers=8) as executor:
        future_to_rec = {
            executor.submit(deep_find_company_email, r): r
            for r in uncontacted
        }
        for future in as_completed(future_to_rec):
            r = future_to_rec[future]
            try:
                res = future.result()
                if res['primary_email']:
                    r['primary_email'] = res['primary_email']
                    r['all_emails'] = ', '.join(res['emails'])
                    if res['website'] and not r.get('website'):
                        r['website'] = res['website']
                    discovered_count += 1
                    logging.info(f"✨ Found Email for {r['name']}: {r['primary_email']}")
            except Exception as e:
                logging.warning(f"Discovery error for {r.get('name')}: {e}")

    logging.info(f"Deep discovery complete! Found new emails for {discovered_count} companies.")

    # Save JSON & CSV
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)
    pd.DataFrame(records).to_csv("Data_Analyst_Companies_Ahmedabad.csv", index=False)

    # Now launch outreach for all newly discovered companies!
    cfg = cold_email_engine.load_or_create_config()
    newly_ready = [r for r in records if r.get("primary_email") and not r.get("outreach_status", "").startswith("Sent")]
    logging.info(f"Queue ready for sending: {len(newly_ready)} companies.")

    if newly_ready:
        cold_email_engine.run_batch_outreach(cfg, batch_limit=len(newly_ready))
    else:
        logging.info("No additional emails to send at this time.")

if __name__ == "__main__":
    main()
