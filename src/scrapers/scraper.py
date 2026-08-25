import os
import re
import time
import json
import logging
from urllib.parse import urljoin, urlparse
from playwright.sync_api import sync_playwright
import pandas as pd
import requests
from bs4 import BeautifulSoup

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[logging.StreamHandler()]
)

EMAIL_REGEX = re.compile(r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+')
IGNORED_EMAIL_EXTENSIONS = ('.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.css', '.js', '.woff', '.woff2', '.ttf')

def clean_email(email):
    """Clean and filter out false positive email matches."""
    email = email.strip().lower().rstrip('.')
    if any(email.endswith(ext) for ext in IGNORED_EMAIL_EXTENSIONS):
        return None
    if 'example.com' in email or 'domain.com' in email or 'sentry.io' in email or 'wixpress.com' in email:
        return None
    if len(email) < 6 or len(email) > 80:
        return None
    return email

def enrich_website_info(website_url):
    """
    Crawls the company website (homepage and contact/about pages) to find:
    - Email addresses
    - Alternative phone numbers
    - Social links (LinkedIn, Twitter/X, Facebook, Instagram)
    """
    if not website_url or not isinstance(website_url, str) or not website_url.startswith(('http://', 'https://')):
        return {
            'emails': [],
            'alt_phone': '',
            'linkedin': '',
            'facebook': '',
            'twitter': '',
            'instagram': ''
        }

    info = {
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

    base_domain = urlparse(website_url).netloc
    pages_to_check = [website_url]

    try:
        resp = requests.get(website_url, headers=headers, timeout=10, verify=False)
        if resp.status_code == 200:
            soup = BeautifulSoup(resp.text, 'html.parser')
            
            # Find mailto links
            for mailto in soup.select('a[href^="mailto:"]'):
                href = mailto.get('href', '')
                raw_email = href.replace('mailto:', '').split('?')[0]
                cleaned = clean_email(raw_email)
                if cleaned:
                    info['emails'].add(cleaned)

            # Find emails in body text
            for match in EMAIL_REGEX.findall(resp.text):
                cleaned = clean_email(match)
                if cleaned:
                    info['emails'].add(cleaned)

            # Extract social links
            for a in soup.find_all('a', href=True):
                href = a['href']
                if 'linkedin.com/company' in href or 'linkedin.com/in' in href:
                    if not info['linkedin']:
                        info['linkedin'] = href.strip()
                elif 'facebook.com' in href and not any(x in href for x in ['sharer', 'share.php']):
                    if not info['facebook']:
                        info['facebook'] = href.strip()
                elif 'twitter.com' in href or 'x.com' in href:
                    if not info['twitter'] and not 'share' in href:
                        info['twitter'] = href.strip()
                elif 'instagram.com' in href:
                    if not info['instagram']:
                        info['instagram'] = href.strip()

            # Find subpages like /contact, /about
            subpages = []
            for a in soup.find_all('a', href=True):
                href = a['href']
                full_url = urljoin(website_url, href)
                parsed = urlparse(full_url)
                if parsed.netloc == base_domain:
                    path_lower = parsed.path.lower()
                    if any(key in path_lower for key in ['contact', 'about', 'reach-us', 'get-in-touch']):
                        if full_url not in pages_to_check and full_url not in subpages:
                            subpages.append(full_url)

            # Check up to 2 subpages (like /contact-us)
            for sub_url in subpages[:2]:
                try:
                    s_resp = requests.get(sub_url, headers=headers, timeout=8, verify=False)
                    if s_resp.status_code == 200:
                        s_soup = BeautifulSoup(s_resp.text, 'html.parser')
                        for mailto in s_soup.select('a[href^="mailto:"]'):
                            href = mailto.get('href', '')
                            raw_email = href.replace('mailto:', '').split('?')[0]
                            cleaned = clean_email(raw_email)
                            if cleaned:
                                info['emails'].add(cleaned)
                        for match in EMAIL_REGEX.findall(s_resp.text):
                            cleaned = clean_email(match)
                            if cleaned:
                                info['emails'].add(cleaned)
                        for a in s_soup.find_all('a', href=True):
                            href = a['href']
                            if 'linkedin.com/company' in href and not info['linkedin']:
                                info['linkedin'] = href.strip()
                except Exception:
                    pass

    except Exception as e:
        logging.debug(f"Error crawling website {website_url}: {e}")

    return {
        'emails': list(info['emails']),
        'alt_phone': info['alt_phone'],
        'linkedin': info['linkedin'],
        'facebook': info['facebook'],
        'twitter': info['twitter'],
        'instagram': info['instagram']
    }

def scrape_google_maps_query(query, max_results=50):
    """Scrapes Google Maps for a given search query using Playwright."""
    results = []
    seen_urls = set()

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,
            args=[
                '--no-sandbox',
                '--disable-setuid-sandbox',
                '--disable-dev-shm-usage',
                '--disable-accelerated-2d-canvas',
                '--disable-gpu',
                '--lang=en-US'
            ]
        )
        context = browser.new_context(
            locale='en-US',
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
        )
        page = context.new_page()

        search_url = f"https://www.google.com/maps/search/{query.replace(' ', '+')}"
        logging.info(f"Navigating to: {search_url}")
        page.goto(search_url, timeout=30000, wait_until='domcontentloaded')
        time.sleep(3)

        # Accept cookies if prompt appears
        try:
            reject_or_accept = page.locator('button:has-text("Accept all"), button:has-text("I agree"), form[action*="consent"] button')
            if reject_or_accept.count() > 0:
                reject_or_accept.first.click()
                time.sleep(2)
        except Exception:
            pass

        # Wait for feed
        try:
            page.wait_for_selector('div[role="feed"]', timeout=15000)
        except Exception:
            logging.warning("Feed selector not found directly, checking if single place loaded or waiting longer.")

        # Scroll the feed
        feed_locator = page.locator('div[role="feed"]')
        if feed_locator.count() > 0:
            logging.info("Feed container found. Scrolling to load all results...")
            last_count = 0
            retries = 0
            while retries < 5:
                # Scroll within the feed
                page.evaluate('''() => {
                    const feed = document.querySelector('div[role="feed"]');
                    if (feed) {
                        feed.scrollTop = feed.scrollHeight;
                    }
                }''')
                time.sleep(2)
                
                # Check for end of list text
                end_text = page.locator('text="You\'ve reached the end of the list."')
                if end_text.count() > 0:
                    logging.info("Reached the end of Google Maps feed.")
                    break

                # Count place links
                items = page.locator('div[role="feed"] a[href*="/maps/place/"]').count()
                if items == last_count:
                    retries += 1
                    # try a little wheel scroll or mouse hover
                    page.mouse.wheel(0, 5000)
                    time.sleep(2)
                else:
                    retries = 0
                    last_count = items
                    logging.info(f"Loaded {items} listings so far...")
                
                if items >= max_results:
                    logging.info(f"Reached requested limit of {max_results} listings.")
                    break

        # Collect listing links or elements
        feed_items = page.locator('div[role="feed"] a[href*="/maps/place/"]')
        item_count = feed_items.count()
        logging.info(f"Total listings extracted from feed: {item_count}")

        urls_to_visit = []
        for i in range(item_count):
            try:
                href = feed_items.nth(i).get_attribute('href')
                if href and href not in seen_urls:
                    seen_urls.add(href)
                    urls_to_visit.append(href)
            except Exception:
                pass

        logging.info(f"Unique place URLs to inspect: {len(urls_to_visit)}")

        # Visit each place page or click on it to extract rich details
        for idx, place_url in enumerate(urls_to_visit, 1):
            try:
                logging.info(f"[{idx}/{len(urls_to_visit)}] Extracting details for place...")
                page.goto(place_url, timeout=25000, wait_until='domcontentloaded')
                time.sleep(2)

                place_data = {
                    'name': '',
                    'category': '',
                    'rating': '',
                    'reviews_count': '',
                    'address': '',
                    'phone': '',
                    'website': '',
                    'plus_code': '',
                    'opening_hours': '',
                    'maps_url': place_url,
                    'search_query': query
                }

                # Name
                try:
                    h1 = page.locator('h1').first
                    if h1.count() > 0:
                        place_data['name'] = h1.inner_text().strip()
                except Exception:
                    pass

                # If name is empty, skip or try fallback
                if not place_data['name']:
                    try:
                        title = page.title().split('-')[0].strip()
                        place_data['name'] = title
                    except Exception:
                        pass

                # Category
                try:
                    category_btn = page.locator('button[jsaction*="category"]').first
                    if category_btn.count() > 0:
                        place_data['category'] = category_btn.inner_text().strip()
                    else:
                        cat_el = page.locator('.fontBodyMedium').first
                        if cat_el.count() > 0:
                            place_data['category'] = cat_el.inner_text().strip()
                except Exception:
                    pass

                # Rating & Reviews
                try:
                    rating_el = page.locator('div[role="main"] span[aria-hidden="true"]:has-text(".")').first
                    if rating_el.count() > 0:
                        place_data['rating'] = rating_el.inner_text().strip()
                except Exception:
                    pass

                try:
                    reviews_el = page.locator('button[aria-label*="reviews"], span:has-text("reviews")').first
                    if reviews_el.count() > 0:
                        raw_rev = reviews_el.get_attribute('aria-label') or reviews_el.inner_text()
                        m = re.search(r'([\d,]+)\s*(?:reviews|\()', raw_rev, re.I)
                        if m:
                            place_data['reviews_count'] = m.group(1).replace(',', '')
                except Exception:
                    pass

                # Parse info rows (Address, Phone, Website, Plus Code)
                info_nodes = page.locator('button[data-item-id], a[data-item-id]')
                for n_idx in range(info_nodes.count()):
                    node = info_nodes.nth(n_idx)
                    item_id = node.get_attribute('data-item-id') or ''
                    aria = node.get_attribute('aria-label') or ''
                    href = node.get_attribute('href') or ''
                    text = node.inner_text().strip()

                    if item_id.startswith('address') or 'Address:' in aria:
                        place_data['address'] = aria.replace('Address:', '').strip() if 'Address:' in aria else text
                    elif item_id.startswith('authority') or 'Website:' in aria or (href and not 'google.com' in href and not 'javascript:' in href):
                        if not place_data['website']:
                            place_data['website'] = href if href.startswith('http') else f"https://{text}"
                    elif item_id.startswith('phone') or 'Phone:' in aria:
                        place_data['phone'] = aria.replace('Phone:', '').strip() if 'Phone:' in aria else text
                    elif item_id.startswith('oloc') or 'Plus code:' in aria:
                        place_data['plus_code'] = aria.replace('Plus code:', '').strip() if 'Plus code:' in aria else text

                # Direct fallbacks
                if not place_data['address']:
                    try:
                        addr_btn = page.locator('button[aria-label^="Address:"]').first
                        if addr_btn.count() > 0:
                            place_data['address'] = addr_btn.get_attribute('aria-label').replace('Address:', '').strip()
                    except Exception:
                        pass

                if not place_data['phone']:
                    try:
                        phone_btn = page.locator('button[aria-label^="Phone:"]').first
                        if phone_btn.count() > 0:
                            place_data['phone'] = phone_btn.get_attribute('aria-label').replace('Phone:', '').strip()
                    except Exception:
                        pass

                if not place_data['website']:
                    try:
                        web_btn = page.locator('a[aria-label^="Website:"]').first
                        if web_btn.count() > 0:
                            place_data['website'] = web_btn.get_attribute('href') or web_btn.inner_text().strip()
                    except Exception:
                        pass

                # Opening Hours
                try:
                    hours_btn = page.locator('button[data-item-id*="oh"], div[aria-label*="Hours"]').first
                    if hours_btn.count() > 0:
                        place_data['opening_hours'] = hours_btn.inner_text().split('\n')[0].strip()
                except Exception:
                    pass

                logging.info(f"Scraped: {place_data['name']} | Phone: {place_data['phone']} | Website: {place_data['website']}")
                results.append(place_data)

            except Exception as e:
                logging.error(f"Error scraping place details: {e}")

        browser.close()

    return results

if __name__ == '__main__':
    print("Testing single query scrape...")
    res = scrape_google_maps_query("data analyst companies in ahmedabad", max_results=5)
    print(f"Scraped {len(res)} items in test.")
    print(json.dumps(res, indent=2))
