import os
import time
from playwright.sync_api import sync_playwright

def generate_pdf():
    html_path = os.path.abspath("resume_ats.html")
    pdf_path = os.path.abspath("Developer_Data_Analyst_Resume.pdf")
    
    print(f"Loading {html_path}...")
    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,
            args=['--no-sandbox', '--disable-setuid-sandbox']
        )
        page = browser.new_page()
        page.goto(f"file://{html_path}", wait_until="networkidle")
        time.sleep(1)
        
        page.pdf(
            path=pdf_path,
            format="A4",
            print_background=True,
            margin={
                "top": "10mm",
                "bottom": "10mm",
                "left": "14mm",
                "right": "14mm"
            }
        )
        browser.close()
        
    print(f"Successfully generated ATS Resume PDF: {pdf_path} (Size: {os.path.getsize(pdf_path)} bytes)")

if __name__ == '__main__':
    generate_pdf()
