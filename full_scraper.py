import os
import re
import time
import json
import logging
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urljoin, urlparse, quote_plus
import pandas as pd
import requests
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("scraping_execution.log", mode="w", encoding="utf-8")
    ]
)

EMAIL_REGEX = re.compile(r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+')
IGNORED_EXTENSIONS = ('.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.css', '.js', '.woff', '.woff2', '.ttf', '.ico', '.pdf')
JUNK_EMAIL_DOMAINS = ('example.com', 'domain.com', 'sentry.io', 'wixpress.com', 'wordpress.org', 'schema.org', 'google.com', 'github.com', 'cloudflare.com')

AHMEDABAD_AREAS = [
    'SG Highway', 'S.G. Highway', 'S.G Highway', 'Sarkhej - Gandhinagar Highway',
    'Prahlad Nagar', 'Prahladnagar', 'Sindhu Bhavan Road', 'Sindhu Bhavan', 'SBR',
    'Bodakdev', 'Satellite', 'Navrangpura', 'Vastrapur', 'Thaltej', 'Makarba',
    'Gota', 'Chandkheda', 'Ellisbridge', 'Maninagar', 'Ambawadi', 'Ashram Road',
    'Science City', 'Paldi', 'Bopal', 'South Bopal', 'Shela', 'Nikol', 'Naroda',
    'C.G. Road', 'CG Road', 'Drive In Road', 'Gurukul', 'Naranpura', 'Usmanpura',
    'GIFT City', 'Infocity', 'Gandhinagar', 'Sanand', 'Changodar', 'Iscon', 'Vejalpur'
]

def extract_area_from_address(address):
    """Detects and returns the prominent Ahmedabad locality from the address."""
    if not address or not isinstance(address, str):
        return 'Ahmedabad'
    for area in AHMEDABAD_AREAS:
        pattern = r'\b' + re.escape(area) + r'\b'
        if re.search(pattern, address, re.I):
            if area in ['S.G. Highway', 'S.G Highway', 'Sarkhej - Gandhinagar Highway']:
                return 'SG Highway'
            if area in ['Prahladnagar']:
                return 'Prahlad Nagar'
            if area in ['Sindhu Bhavan', 'SBR']:
                return 'Sindhu Bhavan Road'
            if area in ['CG Road']:
                return 'C.G. Road'
            return area
    return 'Ahmedabad (Other)'

def clean_email(email):
    """Filter out invalid or junk emails."""
    if not email:
        return None
    email = email.strip().lower().rstrip('.')
    if any(email.endswith(ext) for ext in IGNORED_EXTENSIONS):
        return None
    if any(domain in email for domain in JUNK_EMAIL_DOMAINS):
        return None
    if len(email) < 6 or len(email) > 75:
        return None
    if email.startswith(('u00', 'support@wix', 'info@wix', 'test@', 'user@')):
        return None
    return email

def enrich_company_website(record):
    """
    Crawls company website homepage and key contact/about subpages to discover:
    - Contact email addresses
    - Alternative phone numbers
    - LinkedIn, Twitter, Facebook, Instagram
    """
    website_url = record.get('website', '')
    company_name = record.get('name', '')
    
    res = {
        'emails': set(),
        'alt_phone': '',
        'linkedin': '',
        'facebook': '',
        'twitter': '',
        'instagram': ''
    }

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
        'Accept-Language': 'en-US,en;q=0.9',
    }

    if website_url and isinstance(website_url, str) and website_url.startswith(('http://', 'https://')):
        base_domain = urlparse(website_url).netloc
        subpages = []

        try:
            resp = requests.get(website_url, headers=headers, timeout=8, verify=False)
            if resp.status_code == 200:
                soup = BeautifulSoup(resp.text, 'html.parser')
                
                # 1. Mailto links
                for mailto in soup.select('a[href^="mailto:"]'):
                    href = mailto.get('href', '')
                    raw = href.replace('mailto:', '').split('?')[0]
                    cleaned = clean_email(raw)
                    if cleaned:
                        res['emails'].add(cleaned)

                # 2. Text regex
                for match in EMAIL_REGEX.findall(resp.text):
                    cleaned = clean_email(match)
                    if cleaned:
                        res['emails'].add(cleaned)

                # 3. Socials
                for a in soup.find_all('a', href=True):
                    href = a['href']
                    if 'linkedin.com/company' in href or 'linkedin.com/in' in href:
                        if not res['linkedin']:
                            res['linkedin'] = href.strip()
                    elif 'facebook.com' in href and not any(x in href for x in ['sharer', 'share.php', 'facebook.com/tr']):
                        if not res['facebook']:
                            res['facebook'] = href.strip()
                    elif ('twitter.com' in href or 'x.com' in href) and not 'share' in href:
                        if not res['twitter']:
                            res['twitter'] = href.strip()
                    elif 'instagram.com' in href and not 'share' in href:
                        if not res['instagram']:
                            res['instagram'] = href.strip()

                # 4. Extract Contact / About subpages
                for a in soup.find_all('a', href=True):
                    href = a['href']
                    full_url = urljoin(website_url, href)
                    parsed = urlparse(full_url)
                    if parsed.netloc == base_domain:
                        path_lower = parsed.path.lower()
                        if any(k in path_lower for k in ['contact', 'about', 'get-in-touch', 'reach-us', 'careers']):
                            if full_url != website_url and full_url not in subpages:
                                subpages.append(full_url)

            # Check up to 3 subpages (e.g. /contact-us, /about-us)
            for sub_url in subpages[:3]:
                try:
                    s_resp = requests.get(sub_url, headers=headers, timeout=6, verify=False)
                    if s_resp.status_code == 200:
                        s_soup = BeautifulSoup(s_resp.text, 'html.parser')
                        for mailto in s_soup.select('a[href^="mailto:"]'):
                            href = mailto.get('href', '')
                            raw = href.replace('mailto:', '').split('?')[0]
                            cleaned = clean_email(raw)
                            if cleaned:
                                res['emails'].add(cleaned)
                        for match in EMAIL_REGEX.findall(s_resp.text):
                            cleaned = clean_email(match)
                            if cleaned:
                                res['emails'].add(cleaned)
                        for a in s_soup.find_all('a', href=True):
                            href = a['href']
                            if 'linkedin.com/company' in href and not res['linkedin']:
                                res['linkedin'] = href.strip()
                except Exception:
                    pass

        except Exception as e:
            logging.debug(f"Website scrape issue for {website_url}: {e}")

    # Fallback: If no email found, try DuckDuckGo html search for company contact
    if not res['emails'] and company_name:
        try:
            search_q = f'"{company_name}" ahmedabad contact email'
            ddg_url = f"https://html.duckduckgo.com/html/?q={quote_plus(search_q)}"
            d_resp = requests.get(ddg_url, headers=headers, timeout=6)
            if d_resp.status_code == 200:
                for match in EMAIL_REGEX.findall(d_resp.text):
                    cleaned = clean_email(match)
                    if cleaned and not any(x in cleaned for x in ['duckduckgo', 'yahoo', 'bing', 'yandex']):
                        res['emails'].add(cleaned)
                if not res['linkedin']:
                    l_match = re.search(r'https?://[a-z\.]*linkedin\.com/company/[a-zA-Z0-9_-]+', d_resp.text)
                    if l_match:
                        res['linkedin'] = l_match.group(0)
        except Exception:
            pass

    # Sort emails to place info@, contact@, sales@, hello@ at the top
    def email_priority(e):
        for idx, prefix in enumerate(['info@', 'contact@', 'sales@', 'hello@', 'business@', 'support@', 'hr@']):
            if e.startswith(prefix):
                return idx
        return 99

    sorted_emails = sorted(list(res['emails']), key=email_priority)
    
    return {
        'emails': sorted_emails,
        'alt_phone': res['alt_phone'],
        'linkedin': res['linkedin'],
        'facebook': res['facebook'],
        'twitter': res['twitter'],
        'instagram': res['instagram']
    }


def run_full_pipeline():
    """Main function executing deep extraction across all search terms."""
    search_queries = [
        "data analyst companies in ahmedabad",
        "data analytics company in ahmedabad",
        "data science companies in ahmedabad",
        "business intelligence companies in ahmedabad",
        "data engineering companies in ahmedabad",
        "big data companies in ahmedabad",
        "AI and data analytics company in ahmedabad"
    ]

    all_places = {} # key: cleaned_url -> meta

    logging.info("Step 1: Discovering listings from Google Maps...")
    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,
            args=[
                '--no-sandbox',
                '--disable-setuid-sandbox',
                '--disable-dev-shm-usage',
                '--disable-gpu',
                '--lang=en-US'
            ]
        )
        context = browser.new_context(
            locale='en-US',
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
        )
        page = context.new_page()

        for q_idx, query in enumerate(search_queries, 1):
            logging.info(f"--- Query [{q_idx}/{len(search_queries)}]: '{query}' ---")
            search_url = f"https://www.google.com/maps/search/{query.replace(' ', '+')}"
            
            try:
                page.goto(search_url, timeout=30000, wait_until='domcontentloaded')
                time.sleep(3)

                # Dismiss consent if present
                try:
                    btn = page.locator('button:has-text("Accept all"), button:has-text("I agree")').first
                    if btn.count() > 0:
                        btn.click()
                        time.sleep(1)
                except Exception:
                    pass

                # Scroll results feed
                feed_locator = page.locator('div[role="feed"]')
                if feed_locator.count() > 0:
                    last_count = 0
                    retries = 0
                    while retries < 4:
                        page.evaluate('''() => {
                            const feed = document.querySelector('div[role="feed"]');
                            if (feed) {
                                feed.scrollTop = feed.scrollHeight;
                            }
                        }''')
                        time.sleep(2)
                        
                        items = page.locator('div[role="feed"] a[href*="/maps/place/"]').count()
                        end_msg = page.locator('text="You\'ve reached the end of the list."').count()
                        if end_msg > 0:
                            logging.info("Reached end of list for query.")
                            break
                        if items == last_count:
                            retries += 1
                            page.mouse.wheel(0, 4000)
                            time.sleep(1.5)
                        else:
                            retries = 0
                            last_count = items
                            
                        if items >= 35:
                            break

                links = page.locator('div[role="feed"] a[href*="/maps/place/"]')
                count = links.count()
                logging.info(f"Feed returned {count} items for query '{query}'")

                for i in range(count):
                    try:
                        href = links.nth(i).get_attribute('href')
                        if href:
                            # Normalize URL
                            norm_url = href.split('?')[0] if '?' in href else href
                            if norm_url not in all_places:
                                all_places[norm_url] = {
                                    'raw_url': href,
                                    'query': query
                                }
                    except Exception:
                        pass

                logging.info(f"Total unique places gathered so far: {len(all_places)}")

            except Exception as e:
                logging.error(f"Error querying '{query}': {e}")

        logging.info(f"\nStep 2: Deep scraping details for {len(all_places)} unique places...")
        scraped_records = []
        
        for idx, (norm_url, meta) in enumerate(all_places.items(), 1):
            place_url = meta['raw_url']
            try:
                logging.info(f"[{idx}/{len(all_places)}] Visiting place details...")
                page.goto(place_url, timeout=25000, wait_until='domcontentloaded')
                time.sleep(1.5)

                item = {
                    'name': '',
                    'category': '',
                    'rating': '',
                    'reviews_count': '',
                    'address': '',
                    'area': '',
                    'phone': '',
                    'website': '',
                    'plus_code': '',
                    'opening_hours': '',
                    'maps_url': place_url,
                    'search_query': meta['query']
                }

                # Name
                try:
                    h1 = page.locator('h1').first
                    if h1.count() > 0:
                        item['name'] = h1.inner_text().strip()
                except Exception:
                    pass

                if not item['name']:
                    try:
                        title = page.title().split('-')[0].strip()
                        if 'Google Maps' not in title:
                            item['name'] = title
                    except Exception:
                        pass

                # Category
                try:
                    cat_btn = page.locator('button[jsaction*="category"]').first
                    if cat_btn.count() > 0:
                        item['category'] = cat_btn.inner_text().strip()
                    else:
                        cat_el = page.locator('.fontBodyMedium').first
                        if cat_el.count() > 0:
                            item['category'] = cat_el.inner_text().strip()
                except Exception:
                    pass

                # Rating & Reviews
                try:
                    rating_el = page.locator('div[role="main"] span[aria-hidden="true"]:has-text(".")').first
                    if rating_el.count() > 0:
                        item['rating'] = rating_el.inner_text().strip()
                except Exception:
                    pass

                try:
                    reviews_el = page.locator('button[aria-label*="reviews"], span:has-text("reviews")').first
                    if reviews_el.count() > 0:
                        raw_rev = reviews_el.get_attribute('aria-label') or reviews_el.inner_text()
                        m = re.search(r'([\d,]+)\s*(?:reviews|\()', raw_rev, re.I)
                        if m:
                            item['reviews_count'] = m.group(1).replace(',', '')
                except Exception:
                    pass

                # Info rows
                info_nodes = page.locator('button[data-item-id], a[data-item-id]')
                for n_idx in range(info_nodes.count()):
                    node = info_nodes.nth(n_idx)
                    item_id = node.get_attribute('data-item-id') or ''
                    aria = node.get_attribute('aria-label') or ''
                    href = node.get_attribute('href') or ''
                    text = node.inner_text().strip()

                    if item_id.startswith('address') or 'Address:' in aria:
                        item['address'] = aria.replace('Address:', '').strip() if 'Address:' in aria else text
                    elif item_id.startswith('authority') or 'Website:' in aria or (href and not 'google.com' in href and not 'javascript:' in href):
                        if not item['website']:
                            item['website'] = href if href.startswith('http') else f"https://{text}"
                    elif item_id.startswith('phone') or 'Phone:' in aria:
                        item['phone'] = aria.replace('Phone:', '').strip() if 'Phone:' in aria else text
                    elif item_id.startswith('oloc') or 'Plus code:' in aria:
                        item['plus_code'] = aria.replace('Plus code:', '').strip() if 'Plus code:' in aria else text

                # Direct Fallbacks
                if not item['address']:
                    try:
                        addr_btn = page.locator('button[aria-label^="Address:"]').first
                        if addr_btn.count() > 0:
                            item['address'] = addr_btn.get_attribute('aria-label').replace('Address:', '').strip()
                    except Exception:
                        pass

                if not item['phone']:
                    try:
                        phone_btn = page.locator('button[aria-label^="Phone:"]').first
                        if phone_btn.count() > 0:
                            item['phone'] = phone_btn.get_attribute('aria-label').replace('Phone:', '').strip()
                    except Exception:
                        pass

                if not item['website']:
                    try:
                        web_btn = page.locator('a[aria-label^="Website:"]').first
                        if web_btn.count() > 0:
                            item['website'] = web_btn.get_attribute('href') or web_btn.inner_text().strip()
                    except Exception:
                        pass

                # Opening Hours
                try:
                    hours_btn = page.locator('button[data-item-id*="oh"], div[aria-label*="Hours"]').first
                    if hours_btn.count() > 0:
                        item['opening_hours'] = hours_btn.inner_text().split('\n')[0].strip()
                except Exception:
                    pass

                # Extract Area
                item['area'] = extract_area_from_address(item['address'])

                if item['name'] and 'Google Maps' not in item['name']:
                    scraped_records.append(item)
                    logging.info(f"-> Extracted: {item['name']} | Rating: {item['rating']} ({item['reviews_count']}) | Area: {item['area']} | Phone: {item['phone']}")

            except Exception as e:
                logging.error(f"Error extracting listing: {e}")

        browser.close()

    logging.info(f"\nStep 3: Enriching contact emails and socials for {len(scraped_records)} companies...")
    enriched_records = []
    
    with ThreadPoolExecutor(max_workers=12) as executor:
        future_to_rec = {
            executor.submit(enrich_company_website, r): r
            for r in scraped_records
        }
        for future in as_completed(future_to_rec):
            r = future_to_rec[future]
            try:
                enr = future.result()
                r['primary_email'] = enr['emails'][0] if enr['emails'] else ''
                r['all_emails'] = ', '.join(enr['emails']) if enr['emails'] else ''
                r['linkedin'] = enr['linkedin']
                r['facebook'] = enr['facebook']
                r['twitter'] = enr['twitter']
                r['instagram'] = enr['instagram']
            except Exception as e:
                r['primary_email'] = ''
                r['all_emails'] = ''
                r['linkedin'] = ''
                r['facebook'] = ''
                r['twitter'] = ''
                r['instagram'] = ''
            enriched_records.append(r)

    # Sort records: Rating (desc), Reviews Count (desc), Name
    def sort_key(rec):
        try:
            r_val = float(rec['rating']) if rec['rating'] else 0.0
        except ValueError:
            r_val = 0.0
        try:
            rev_val = int(rec['reviews_count']) if rec['reviews_count'] else 0
        except ValueError:
            rev_val = 0
        return (-r_val, -rev_val, rec['name'])

    enriched_records.sort(key=sort_key)

    # Deduplicate by company name if multiple variations
    unique_records = []
    seen_names = set()
    for r in enriched_records:
        norm_name = re.sub(r'[^a-zA-Z0-9]', '', r['name'].lower())
        if norm_name and norm_name not in seen_names:
            seen_names.add(norm_name)
            unique_records.append(r)

    logging.info(f"Total Unique Verified Companies: {len(unique_records)}")

    # Step 4: Export to JSON, CSV, and Styled Excel
    json_path = "Data_Analyst_Companies_Ahmedabad.json"
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(unique_records, f, indent=2, ensure_ascii=False)
    logging.info(f"Saved: {json_path}")

    csv_path = "Data_Analyst_Companies_Ahmedabad.csv"
    pd.DataFrame(unique_records).to_csv(csv_path, index=False, encoding="utf-8")
    logging.info(f"Saved: {csv_path}")

    excel_path = "Data_Analyst_Companies_Ahmedabad.xlsx"
    generate_styled_excel(unique_records, excel_path)
    logging.info(f"Saved: {excel_path}")

    return unique_records

def generate_styled_excel(records, output_path="Data_Analyst_Companies_Ahmedabad.xlsx"):
    """Creates a polished, multi-sheet workbook."""
    wb = openpyxl.Workbook()
    
    # Sheet 1: Master Directory
    ws = wb.active
    ws.title = "Companies Directory"
    ws.views.sheetView[0].showGridLines = True

    # Title Banner
    ws.merge_cells("A1:M1")
    title_cell = ws["A1"]
    title_cell.value = "DATA ANALYST & SCIENCE COMPANIES IN AHMEDABAD — MASTER DIRECTORY"
    title_cell.font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="102A43", end_color="102A43", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    # Subtitle / Summary Info
    ws.merge_cells("A2:M2")
    sub_cell = ws["A2"]
    sub_cell.value = f"Total Verified Companies: {len(records)} | Enriched with Phone Numbers, Discovered Emails, Locality, Rating & Social Links"
    sub_cell.font = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
    sub_cell.fill = PatternFill(start_color="243B53", end_color="243B53", fill_type="solid")
    sub_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # Headers
    headers = [
        ("Sr. No.", 8),
        ("Company Name", 34),
        ("Primary Category", 24),
        ("Rating (★)", 12),
        ("Reviews Count", 14),
        ("Contact Number", 18),
        ("Primary Email", 30),
        ("All Discovered Emails", 35),
        ("Area / Locality", 20),
        ("Full Address", 46),
        ("Official Website", 32),
        ("LinkedIn Profile", 32),
        ("Google Maps URL", 26)
    ]

    header_row = 3
    ws.row_dimensions[header_row].height = 28
    header_fill = PatternFill(start_color="334E68", end_color="334E68", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style='thin', color='D9E2EC'),
        right=Side(style='thin', color='D9E2EC'),
        top=Side(style='thin', color='D9E2EC'),
        bottom=Side(style='thin', color='D9E2EC')
    )

    for col_idx, (h_title, col_width) in enumerate(headers, 1):
        cell = ws.cell(row=header_row, column=col_idx, value=h_title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = col_width

    # Data Rows
    alt_fill = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    regular_font = Font(name="Calibri", size=10)
    link_font = Font(name="Calibri", size=10, color="0052CC", underline="single")
    bold_font = Font(name="Calibri", size=10, bold=True)

    for r_idx, rec in enumerate(records, 1):
        current_row = header_row + r_idx
        ws.row_dimensions[current_row].height = 24
        fill = alt_fill if r_idx % 2 == 0 else white_fill

        vals = [
            (r_idx, "center", regular_font, None),
            (rec.get('name', ''), "left", bold_font, None),
            (rec.get('category', '') or 'IT / Analytics Services', "left", regular_font, None),
            (float(rec['rating']) if rec.get('rating') else '-', "center", regular_font, None),
            (int(rec['reviews_count']) if rec.get('reviews_count') else 0, "center", regular_font, None),
            (rec.get('phone', '') or 'Not Listed', "center", regular_font, None),
            (rec.get('primary_email', '') or 'Check Website', "left", link_font if rec.get('primary_email') else regular_font, f"mailto:{rec['primary_email']}" if rec.get('primary_email') else None),
            (rec.get('all_emails', '') or '-', "left", regular_font, None),
            (rec.get('area', '') or 'Ahmedabad', "center", regular_font, None),
            (rec.get('address', '') or 'Ahmedabad, Gujarat', "left", regular_font, None),
            (rec.get('website', '') or 'Not Available', "left", link_font if rec.get('website') else regular_font, rec.get('website') if rec.get('website') else None),
            (rec.get('linkedin', '') or '-', "left", link_font if rec.get('linkedin') else regular_font, rec.get('linkedin') if rec.get('linkedin') else None),
            ("View on Google Maps", "center", link_font if rec.get('maps_url') else regular_font, rec.get('maps_url') if rec.get('maps_url') else None)
        ]

        for c_idx, (val, align, font_style, hyperlink) in enumerate(vals, 1):
            cell = ws.cell(row=current_row, column=c_idx, value=val)
            cell.font = font_style
            cell.fill = fill
            cell.alignment = Alignment(horizontal=align, vertical="center")
            cell.border = thin_border
            if hyperlink:
                cell.hyperlink = hyperlink

    ws.auto_filter.ref = f"A3:M{header_row + len(records)}"
    ws.freeze_panes = "A4"

    # Sheet 2: Locality Analysis & Hubs
    ws2 = wb.create_sheet(title="Ahmedabad Tech Hubs")
    ws2.views.sheetView[0].showGridLines = True

    ws2.merge_cells("A1:C1")
    t2 = ws2["A1"]
    t2.value = "AHMEDABAD TECH HUBS & DATA ANALYTICS DISTRIBUTION"
    t2.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    t2.fill = PatternFill(start_color="102A43", end_color="102A43", fill_type="solid")
    t2.alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 32

    area_counts = {}
    for r in records:
        a = r.get('area', 'Ahmedabad (Other)')
        area_counts[a] = area_counts.get(a, 0) + 1

    sorted_areas = sorted(area_counts.items(), key=lambda x: x[1], reverse=True)

    ws2.cell(row=3, column=1, value="Locality / Tech Hub").font = header_font
    ws2.cell(row=3, column=1).fill = header_fill
    ws2.cell(row=3, column=1).alignment = Alignment(horizontal="left", vertical="center")
    ws2.cell(row=3, column=1).border = thin_border

    ws2.cell(row=3, column=2, value="Total Companies").font = header_font
    ws2.cell(row=3, column=2).fill = header_fill
    ws2.cell(row=3, column=2).alignment = Alignment(horizontal="center", vertical="center")
    ws2.cell(row=3, column=2).border = thin_border

    ws2.cell(row=3, column=3, value="Percentage Share").font = header_font
    ws2.cell(row=3, column=3).fill = header_fill
    ws2.cell(row=3, column=3).alignment = Alignment(horizontal="center", vertical="center")
    ws2.cell(row=3, column=3).border = thin_border

    ws2.column_dimensions['A'].width = 28
    ws2.column_dimensions['B'].width = 18
    ws2.column_dimensions['C'].width = 18

    total_companies = len(records)
    for idx, (area, count) in enumerate(sorted_areas, 4):
        ws2.row_dimensions[idx].height = 22
        fill = alt_fill if idx % 2 == 0 else white_fill
        
        c1 = ws2.cell(row=idx, column=1, value=area)
        c1.font = regular_font
        c1.fill = fill
        c1.border = thin_border
        
        c2 = ws2.cell(row=idx, column=2, value=count)
        c2.font = regular_font
        c2.fill = fill
        c2.alignment = Alignment(horizontal="center")
        c2.border = thin_border

        c3 = ws2.cell(row=idx, column=3, value=f"{(count / total_companies * 100):.1f}%" if total_companies > 0 else "0%")
        c3.font = regular_font
        c3.fill = fill
        c3.alignment = Alignment(horizontal="center")
        c3.border = thin_border

    wb.save(output_path)
    logging.info(f"Styled Excel workbook saved to: {output_path}")

if __name__ == '__main__':
    run_full_pipeline()
