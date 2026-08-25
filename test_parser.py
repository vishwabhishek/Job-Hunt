import re
import time
import json
import logging
from urllib.parse import urlparse
from playwright.sync_api import sync_playwright
import pandas as pd
import requests
from bs4 import BeautifulSoup

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

def extract_details_from_page(page):
    """Extract details of the currently opened place in Google Maps details pane."""
    data = {}
    
    # Wait for the main heading or container
    try:
        page.wait_for_selector('h1', timeout=5000)
    except Exception:
        pass
    
    # Company Name
    try:
        h1 = page.locator('h1').first
        data['name'] = h1.inner_text().strip() if h1.count() > 0 else ''
    except Exception:
        data['name'] = ''

    # Category / Tagline
    try:
        category_btn = page.locator('button[jsaction*="category"]').first
        if category_btn.count() > 0:
            data['category'] = category_btn.inner_text().strip()
        else:
            # fallback category selector
            cat_el = page.locator('.fontBodyMedium').first
            data['category'] = cat_el.inner_text().strip() if cat_el.count() > 0 else ''
    except Exception:
        data['category'] = ''

    # Rating & Reviews
    try:
        rating_el = page.locator('span[aria-hidden="true"]:has-text(".")').first
        data['rating'] = rating_el.inner_text().strip() if rating_el.count() > 0 else ''
    except Exception:
        data['rating'] = ''

    try:
        # Reviews count is usually in parentheses e.g. (45) or "45 reviews"
        reviews_el = page.locator('button[aria-label*="reviews"]').first
        if reviews_el.count() > 0:
            raw_rev = reviews_el.get_attribute('aria-label') or reviews_el.inner_text()
            match = re.search(r'([\d,]+)\s+review', raw_rev, re.I)
            data['reviews_count'] = match.group(1).replace(',', '') if match else ''
        else:
            data['reviews_count'] = ''
    except Exception:
        data['reviews_count'] = ''

    # Address, Website, Phone from info buttons
    data['address'] = ''
    data['website'] = ''
    data['phone'] = ''
    data['plus_code'] = ''
    data['opening_hours'] = ''

    try:
        # Information buttons/rows in Google Maps typically have data-item-id or specific aria-labels
        info_buttons = page.locator('button[data-item-id], a[data-item-id]')
        count = info_buttons.count()
        for i in range(count):
            btn = info_buttons.nth(i)
            item_id = btn.get_attribute('data-item-id') or ''
            aria_label = btn.get_attribute('aria-label') or ''
            text = btn.inner_text().strip()

            if item_id.startswith('address') or 'Address:' in aria_label:
                data['address'] = aria_label.replace('Address:', '').strip() if 'Address:' in aria_label else text
            elif item_id.startswith('authority') or 'Website:' in aria_label or (btn.get_attribute('href') and not 'google.com' in btn.get_attribute('href')):
                href = btn.get_attribute('href')
                data['website'] = href if href else text
            elif item_id.startswith('phone') or 'Phone:' in aria_label or re.search(r'\+?\d[\d\s\-]{8,}\d', text):
                data['phone'] = aria_label.replace('Phone:', '').strip() if 'Phone:' in aria_label else text
            elif item_id.startswith('oloc') or 'Plus code:' in aria_label:
                data['plus_code'] = aria_label.replace('Plus code:', '').strip() if 'Plus code:' in aria_label else text
    except Exception as e:
        logging.warning(f"Error parsing info buttons: {e}")

    # Fallback search for phone, website, address if missing
    if not data['address']:
        try:
            addr_el = page.locator('button[aria-label*="Address:"]').first
            if addr_el.count() > 0:
                data['address'] = addr_el.get_attribute('aria-label').replace('Address:', '').strip()
        except Exception:
            pass

    if not data['phone']:
        try:
            phone_el = page.locator('button[aria-label*="Phone:"]').first
            if phone_el.count() > 0:
                data['phone'] = phone_el.get_attribute('aria-label').replace('Phone:', '').strip()
        except Exception:
            pass

    if not data['website']:
        try:
            web_el = page.locator('a[aria-label*="Website:"]').first
            if web_el.count() > 0:
                data['website'] = web_el.get_attribute('href') or web_el.inner_text().strip()
        except Exception:
            pass

    try:
        hours_el = page.locator('button[data-item-id*="oh"], div[aria-label*="Hours"]').first
        if hours_el.count() > 0:
            data['opening_hours'] = hours_el.inner_text().split('\n')[0].strip()
    except Exception:
        pass

    data['maps_url'] = page.url
    return data

if __name__ == '__main__':
    print("Testing scraper module syntax...")
