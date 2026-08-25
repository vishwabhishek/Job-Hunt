import asyncio
import json
import logging
import os
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from email_intelligence_engine import EmailIntelligenceEngine

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('full_audit.log'),
        logging.StreamHandler()
    ]
)

DATA_SOURCES = [
    ("GIFT City Tech Directory", "GIFT_City_FinTech_Tech_Directory.json"),
    ("PharmaTech Expo 2026", "PharmaTech_Expo_Ahmedabad_2026_Directory.json"),
    ("Paid Developer Roles", "Ahmedabad_Remote_Paid_Coding_Jobs.json")
]

OUTPUT_EXCEL = "Master_100_Percent_Verified_Companies.xlsx"
OUTPUT_JSON = "Master_100_Percent_Verified_Companies.json"

async def run_full_audit():
    engine = EmailIntelligenceEngine()
    logging.info("=== STARTING FULL ZERO-BOUNCE DEEP SCRAPING & VERIFICATION AUDIT ===")
    
    verified_master_list = []
    
    for category_name, json_file in DATA_SOURCES:
        if not os.path.exists(json_file):
            continue
            
        with open(json_file, 'r') as f:
            items = json.load(f)
            
        logging.info(f"\n📂 Processing Category: {category_name} ({len(items)} items)...")
        
        for idx, item in enumerate(items, 1):
            comp_name = item.get("Company Name") or item.get("company_name") or item.get("Company") or item.get("name")
            website = item.get("Official Website") or item.get("website") or item.get("url") or ""
            track = item.get("Sector & Tech Track") or item.get("core_track") or item.get("Sector") or "Software / Tech"
            
            if not website or website.startswith('-') or 'portal' in website.lower():
                continue
                
            logging.info(f"[{idx}/{len(items)}] Deep scraping website for {comp_name} ({website})...")
            
            scraped_emails = await engine.scrape_live_website(website)
            
            if scraped_emails:
                for em_info in scraped_emails:
                    em = em_info["email"]
                    ver_result = engine.verify_email(em)
                    
                    if ver_result["deliverable"]:
                        record = {
                            "Company Name": comp_name,
                            "Category / Source": category_name,
                            "Sector & Track": track,
                            "Official Website": website,
                            "Verified Published Email": em,
                            "Scraped Source Page": em_info["source_page"],
                            "Extraction Method": em_info["method"],
                            "Mail Provider": ver_result["provider"],
                            "Verification Tier": ver_result["tier"],
                            "SMTP Handshake Status": ver_result["smtp_status"],
                            "Deliverability Status": "100% Deliverable (Verified Live)"
                        }
                        verified_master_list.append(record)
                        logging.info(f"  🎯 [VERIFIED DELIVERABLE] {em} (Source: {em_info['source_page']}, Provider: {ver_result['provider']})")
                        break  # Take primary deliverable contact per company
            else:
                logging.info(f"  ℹ️ No email published on web pages for {comp_name}. Web form / portal only.")
                
    # Save Master JSON
    with open(OUTPUT_JSON, 'w') as f:
        json.dump(verified_master_list, f, indent=2)
        
    # Build Master Excel Workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "100% Verified Deliverable"
    
    headers = [
        "Index", "Company Name", "Category / Directory Source", "Sector & Track", 
        "Official Website", "Verified Published Email", "Scraped Source Page", 
        "Extraction Method", "Mail Provider", "Verification Tier", 
        "SMTP Handshake Status", "Deliverability Proof"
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
        
    for i, r in enumerate(verified_master_list, 1):
        row_vals = [
            i,
            r["Company Name"],
            r["Category / Source"],
            r["Sector & Track"],
            r["Official Website"],
            r["Verified Published Email"],
            r["Scraped Source Page"],
            r["Extraction Method"],
            r["Mail Provider"],
            r["Verification Tier"],
            r["SMTP Handshake Status"],
            r["Deliverability Status"]
        ]
        ws.append(row_vals)
        
        curr_row = ws.max_row
        for col_num in range(1, len(row_vals) + 1):
            c = ws.cell(row=curr_row, column=col_num)
            c.border = thin_border
            c.alignment = Alignment(vertical="center")
            if col_num in [1, 7, 8, 10, 12]:
                c.alignment = Alignment(horizontal="center", vertical="center")
                
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)
        
    wb.save(OUTPUT_EXCEL)
    logging.info(f"\n🎉 FULL AUDIT COMPLETE: Saved {len(verified_master_list)} 100% Deliverable Companies into {OUTPUT_EXCEL}!")

if __name__ == '__main__':
    asyncio.run(run_full_audit())
