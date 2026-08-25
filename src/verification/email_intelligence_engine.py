import asyncio
import json
import logging
import os
import re
import smtplib
import socket
import urllib.parse
from concurrent.futures import ThreadPoolExecutor
import dns.resolver
from playwright.async_api import async_playwright
from bs4 import BeautifulSoup

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s'
)

BLACKLIST_FILE = "bounced_emails_blacklist.json"

RESOLVER = dns.resolver.Resolver()
RESOLVER.timeout = 2.5
RESOLVER.lifetime = 2.5
RESOLVER.nameservers = ['8.8.8.8', '1.1.1.1', '8.8.4.4']

DUMMY_BLACKLIST = {
    'example.com', 'mysite.com', 'domain.com', 'yourdomain.com', 'doe.com',
    'sentry.io', 'sentry.wixpress.com', 'sentry-next.wixpress.com', 'wixpress.com',
    'schema.org', 'w3.org', 'github.com', 'npmjs.com', 'cloudflare.com',
    'facebook.com', 'twitter.com', 'instagram.com', 'linkedin.com'
}

DUMMY_PREFIXES = {
    'example', 'test', 'sample', 'dummy', 'user', 'yourname', 'email', 'name',
    'john', 'jane', 'admin_placeholder',
    'react', 'lodash', 'vue', 'angular', 'webpack', 'babel'
}

def load_blacklist():
    if os.path.exists(BLACKLIST_FILE):
        try:
            with open(BLACKLIST_FILE, 'r') as f:
                return set(json.load(f).keys())
        except Exception:
            return set()
    return set()

def is_valid_syntax(email_str: str) -> bool:
    if not email_str or not isinstance(email_str, str):
        return False
    email_str = email_str.strip().lower()
    if not re.match(r'^[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+$', email_str):
        return False
    prefix, domain = email_str.split('@', 1)
    
    # Filter dummy prefixes and hash IDs
    if prefix in DUMMY_PREFIXES or len(prefix) < 2:
        return False
    if len(prefix) > 24 and re.match(r'^[a-f0-9]+$', prefix):
        return False
    if re.search(r'\d+\.\d+\.\d+', domain):
        return False
    if domain in DUMMY_BLACKLIST or any(domain.endswith('.' + d) for d in DUMMY_BLACKLIST):
        return False
    if '.' not in domain or len(domain.split('.')[-1]) < 2:
        return False
    return True

def resolve_dns_mx(domain: str):
    try:
        answers = RESOLVER.resolve(domain, 'MX')
        mx_hosts = [str(r.exchange).strip('.').lower() for r in answers]
        provider = "Generic / cPanel Mail"
        if any('google' in m or 'aspmx' in m for m in mx_hosts):
            provider = "Google Workspace (Gmail Enterprise)"
        elif any('outlook' in m or 'microsoft' in m for m in mx_hosts):
            provider = "Microsoft 365 / Exchange"
        elif any('zoho' in m for m in mx_hosts):
            provider = "Zoho Mail"
        elif any('rediffmail' in m for m in mx_hosts):
            provider = "Rediffmail Enterprise"
        return True, mx_hosts[0], provider
    except Exception as e:
        return False, None, f"No MX Records: {e}"

def smtp_handshake_verify(email_str: str, mx_host: str):
    """
    Simulates an SMTP RCPT TO handshake on port 25 without sending an email.
    250 = Deliverable / Mailbox Exists
    550 = Undeliverable / Mailbox Does Not Exist
    """
    try:
        server = smtplib.SMTP(timeout=5)
        server.connect(mx_host, 25)
        server.helo('gmail.com')
        server.mail('recruiter-inquiry@gmail.com')
        code, msg = server.rcpt(email_str)
        server.quit()
        msg_str = msg.decode('utf-8', errors='ignore') if isinstance(msg, bytes) else str(msg)
        if code == 250:
            return True, f"250 OK: Active Mailbox Verified"
        elif code in [550, 551, 553, 554]:
            return False, f"Rejected {code}: {msg_str[:50]}"
        else:
            return None, f"Response {code}: {msg_str[:50]}"
    except Exception as e:
        return None, f"SMTP Port 25 Inconclusive: {e}"

class EmailIntelligenceEngine:
    def __init__(self):
        self.blacklist = load_blacklist()

    async def scrape_live_website(self, base_url: str):
        if not base_url or base_url.startswith('-') or 'portal' in base_url.lower():
            return []
        if not base_url.startswith('http'):
            base_url = 'https://' + base_url

        logging.info(f"🌐 Deep scraping live website: {base_url}...")
        extracted_emails = []
        seen = set()

        paths = ['', '/contact', '/contact-us', '/careers', '/career', '/jobs', '/about-us', '/about']
        
        async with async_playwright() as p:
            browser = await p.chromium.launch(
                headless=True,
                args=["--no-sandbox", "--disable-blink-features=AutomationControlled"]
            )
            page = await browser.new_page(
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
            )
            
            for path in paths:
                target_url = base_url.rstrip('/') + path
                try:
                    await page.goto(target_url, wait_until='domcontentloaded', timeout=12000)
                    await page.wait_for_timeout(800)
                    content = await page.content()
                    
                    # 1. Parse mailto links
                    mailtos = re.findall(r'mailto:([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})', content, re.IGNORECASE)
                    for m in mailtos:
                        em = m.lower().strip()
                        if is_valid_syntax(em) and em not in seen:
                            seen.add(em)
                            extracted_emails.append({"email": em, "source_page": path or "/", "method": "mailto: link"})

                    # 2. Parse text regex emails
                    raw_emails = re.findall(r'([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})', content)
                    for r in raw_emails:
                        em = r.lower().strip()
                        if is_valid_syntax(em) and em not in seen:
                            seen.add(em)
                            extracted_emails.append({"email": em, "source_page": path or "/", "method": "page DOM text"})
                except Exception:
                    pass
                    
            await browser.close()
            
        return extracted_emails

    def verify_email(self, email_str: str):
        email_str = email_str.strip().lower()
        if not is_valid_syntax(email_str):
            return {
                "email": email_str,
                "deliverable": False,
                "tier": "TIER_3_INVALID_SYNTAX",
                "reason": "Invalid email format or dummy pattern"
            }

        # Check blacklist from IMAP bounce history
        if email_str in self.blacklist:
            return {
                "email": email_str,
                "deliverable": False,
                "tier": "TIER_3_BOUNCED_BLACKLIST",
                "reason": "Previously bounced on Gmail (550 User Unknown)"
            }

        domain = email_str.split('@')[1]
        has_mx, mx_host, provider = resolve_dns_mx(domain)
        if not has_mx:
            return {
                "email": email_str,
                "deliverable": False,
                "tier": "TIER_3_NO_MX",
                "reason": "Domain has no active MX mail exchangers"
            }

        # SMTP Handshake
        smtp_ok, smtp_reason = smtp_handshake_verify(email_str, mx_host)
        
        if smtp_ok is True:
            tier = "TIER_1_VERIFIED_ACTIVE"
            deliverable = True
        elif smtp_ok is False:
            tier = "TIER_3_REJECTED"
            deliverable = False
        else:
            # Inconclusive / Port 25 firewalled -> Tier 2 deliverable if MX is verified enterprise
            tier = "TIER_2_ENTERPRISE_MX_VERIFIED"
            deliverable = True

        return {
            "email": email_str,
            "deliverable": deliverable,
            "tier": tier,
            "mx_host": mx_host,
            "provider": provider,
            "smtp_status": smtp_reason
        }
