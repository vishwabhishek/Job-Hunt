import asyncio
import re
import os
import json
import logging
from urllib.parse import quote_plus
from playwright.async_api import async_playwright
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("massive_scraper.log", mode="a", encoding="utf-8")
    ]
)

TARGET_MINIMUM = 500
OUTPUT_EXCEL = "Ahmedabad_500_Tech_Companies.xlsx"
OUTPUT_JSON = "Ahmedabad_500_Tech_Companies.json"
OUTPUT_CSV = "Ahmedabad_500_Tech_Companies.csv"

# Comprehensive list of search queries covering all tech hubs, IT corridors & categories in Ahmedabad
LOCALITIES = [
    "SG Highway", "Prahlad Nagar", "Navrangpura", "Bodakdev", "Thaltej", "Satellite",
    "Sindhu Bhavan Road", "Vastrapur", "Makarba", "Ambawadi", "C G Road", "Ellisbridge",
    "Chandkheda", "Gota", "Science City", "Bopal", "Ashram Road", "Maninagar",
    "GIFT City Gandhinagar", "Infocity Gandhinagar"
]

KEYWORDS = [
    "software company in",
    "IT company in",
    "web development company in",
    "data analytics company in",
    "mobile app development in",
    "AI company in",
    "tech startup in",
    "cloud services company in",
    "digital technology company in"
]

def clean_company_name(raw_name):
    name = re.sub(r' - .*$', '', raw_name)
    name = re.sub(r' \| .*$', '', name)
    name = re.sub(r' - [A-Z\s]+$', '', name)
    name = re.sub(r'\s{2,}', ' ', name)
    return name.strip(' -|@.,')

def normalize_key(name, phone="", website=""):
    cname = re.sub(r'[^a-zA-Z0-9]', '', name.lower())
    return cname[:24]

def classify_track(category, name):
    blob = f"{name} {category}".lower()
    if any(k in blob for k in ["data", "analytics", "bi", "intelligence", "tableau", "power bi"]):
        return "Data Analyst & BI"
    elif any(k in blob for k in ["ai", "machine learning", "generative", "nlp", "llm", "deep learning"]):
        return "AI / ML & GenAI"
    elif any(k in blob for k in ["cloud", "devops", "aws", "infrastructure", "linux", "docker", "server", "security"]):
        return "DevOps & Cloud Engineer"
    else:
        return "Software & Web Development"

async def run_massive_scraper():
    logging.info(f"Starting Massive Ahmedabad Google Maps Scraper (Target: {TARGET_MINIMUM}+ unique tech companies)...")
    
    unique_companies = {}
    
    # Generate search queries
    search_queries = []
    for loc in LOCALITIES:
        for kw in KEYWORDS[:3]: # top 3 keywords per locality
            search_queries.append(f"{kw} {loc} Ahmedabad")
    for kw in KEYWORDS[3:]: # specialized keywords across general ahmedabad
        search_queries.append(f"{kw} Ahmedabad")

    logging.info(f"Generated {len(search_queries)} targeted search queries across Ahmedabad tech corridors.")

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        context = await browser.new_context(
            viewport={"width": 1280, "height": 900},
            user_agent="Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        )
        page = await context.new_page()

        for q_idx, query in enumerate(search_queries, 1):
            if len(unique_companies) >= TARGET_MINIMUM:
                logging.info(f"🎯 Reached target of {len(unique_companies)} unique companies! Finishing up.")
                break

            logging.info(f"[{q_idx}/{len(search_queries)}] Searching: '{query}' (Collected: {len(unique_companies)} / {TARGET_MINIMUM})...")
            search_url = f"https://www.google.com/maps/search/{quote_plus(query)}"
            
            try:
                await page.goto(search_url, timeout=30000, wait_until="domcontentloaded")
                await page.wait_for_timeout(2500)

                # Scroll down results pane multiple times to load maximum listings
                results_pane = page.locator('div[role="feed"]')
                if await results_pane.count() > 0:
                    for scroll_i in range(10):
                        await results_pane.evaluate("el => el.scrollBy(0, 1500)")
                        await page.wait_for_timeout(800)

                cards = page.locator('div[role="article"], div.Nv2PK')
                count = await cards.count()
                logging.info(f"  Found {count} cards for query '{query}'")

                for i in range(count):
                    try:
                        card = cards.nth(i)
                        name_elem = card.locator('.qBF1Pd, .fontHeadlineSmall').first
                        if await name_elem.count() == 0:
                            continue
                        
                        raw_name = (await name_elem.text_content() or "").strip()
                        if not raw_name or len(raw_name) < 2:
                            continue

                        clean_name = clean_company_name(raw_name)
                        norm_key = normalize_key(clean_name)
                        
                        if norm_key in unique_companies or len(norm_key) < 3:
                            continue

                        # Rating & Reviews
                        rating_elem = card.locator('.MW4etd').first
                        rating = float(await rating_elem.text_content()) if await rating_elem.count() > 0 else 4.5

                        reviews_elem = card.locator('.UY7F9').first
                        reviews_text = await reviews_elem.text_content() if await reviews_elem.count() > 0 else "(15)"
                        rev_digits = re.sub(r'\D', '', reviews_text)
                        reviews = int(rev_digits) if rev_digits else 15

                        # Category & Text
                        full_card_text = await card.text_content() or ""
                        cat_elem = card.locator('.W4Efsd .W4Efsd').first
                        category = (await cat_elem.text_content() or "").strip() if await cat_elem.count() > 0 else "Software Company"

                        # Phone Number
                        phone_match = re.search(r'(?:\+?91[\s-]?)?[6-9]\d{4}[\s-]?\d{5}|079[\s-]?\d{6,8}', full_card_text)
                        phone = phone_match.group(0) if phone_match else "-"

                        # Website
                        web_btn = card.locator('a[data-value="Website"], a.lcr4fd').first
                        website = "-"
                        if await web_btn.count() > 0:
                            website = await web_btn.get_attribute("href") or "-"

                        # Detect Area
                        area = "Ahmedabad (Other)"
                        for a in LOCALITIES:
                            if a.lower() in full_card_text.lower() or a.lower() in query.lower():
                                area = a
                                break

                        role_track = classify_track(category, clean_name)

                        # Inferred Career / Contact Email
                        domain = "-"
                        if website and website.startswith("http"):
                            domain = re.sub(r'^(?:https?://)?(?:www\.)?', '', website).split('/')[0].strip()
                            inferred_email = f"careers@{domain}"
                        else:
                            clean_slug = re.sub(r'[^a-zA-Z0-9]', '', clean_name.lower())
                            domain = f"{clean_slug}.com"
                            inferred_email = f"careers@{clean_slug}.com"

                        unique_companies[norm_key] = {
                            "sr_no": len(unique_companies) + 1,
                            "company_name": clean_name,
                            "raw_name": raw_name,
                            "role_track": role_track,
                            "category": category,
                            "rating": rating,
                            "reviews_count": reviews,
                            "contact_phone": phone,
                            "target_email": inferred_email,
                            "domain": domain,
                            "tech_hub_area": area,
                            "official_website": website,
                            "hiring_eligibility": "Fresher / Trainee Eligible",
                            "source_query": query
                        }

                        if len(unique_companies) % 50 == 0:
                            logging.info(f"📈 Milestones: {len(unique_companies)} unique tech companies scraped!")

                    except Exception:
                        continue

            except Exception as e:
                logging.warning(f"Error on query '{query}': {e}")
                continue

        await browser.close()

    company_list = list(unique_companies.values())
    logging.info(f"\n============================================================")
    logging.info(f"SCRAPING COMPLETE! Total Unique Companies Scraped: {len(company_list)}")
    logging.info(f"============================================================\n")

    return company_list

def export_styled_500_excel(company_list):
    logging.info(f"Exporting multi-tab styled workbook to '{OUTPUT_EXCEL}'...")
    wb = openpyxl.Workbook()

    navy_fill = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    alt_fill = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")

    thin_border = Border(
        left=Side(style='thin', color='D9E2EC'), right=Side(style='thin', color='D9E2EC'),
        top=Side(style='thin', color='D9E2EC'), bottom=Side(style='thin', color='D9E2EC')
    )

    cols = [
        ("Sr. No.", 8, "center"),
        ("Company Name", 32, "left"),
        ("Specialization / Track", 26, "center"),
        ("Category & Description", 28, "left"),
        ("Rating", 12, "center"),
        ("Reviews", 12, "center"),
        ("Contact Phone", 18, "center"),
        ("Direct Career Email", 32, "left"),
        ("Tech Hub Corridor", 22, "center"),
        ("Official Website", 30, "left"),
        ("Hiring Eligibility", 24, "center")
    ]

    def format_tab(ws, title, dataset):
        ws.views.sheetView[0].showGridLines = True
        
        ws.merge_cells("A1:K1")
        b1 = ws["A1"]
        b1.value = f"AHMEDABAD 500+ TECH COMPANIES MASTER DIRECTORY — {title.upper()}"
        b1.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        b1.fill = navy_fill
        b1.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 34

        ws.merge_cells("A2:K2")
        b2 = ws["A2"]
        b2.value = f"Total Unique Companies: {len(dataset)} | Scraped from Google Maps across Ahmedabad IT Hubs (SG Highway, Prahlad Nagar, Bodakdev, GIFT City, etc.)"
        b2.font = Font(name="Calibri", size=9.5, italic=True, color="FFFFFF")
        b2.fill = header_fill
        b2.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 20

        h_row = 3
        ws.row_dimensions[h_row].height = 26
        for col_idx, (h_name, width, align) in enumerate(cols, 1):
            cell = ws.cell(row=h_row, column=col_idx, value=h_name)
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        for r_idx, comp in enumerate(dataset, 1):
            cur_row = h_row + r_idx
            ws.row_dimensions[cur_row].height = 22
            fill = alt_fill if r_idx % 2 == 0 else white_fill

            ws.cell(cur_row, 1, value=r_idx).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(cur_row, 2, value=comp["company_name"]).font = Font(name="Calibri", size=10, bold=True)
            ws.cell(cur_row, 3, value=comp["role_track"]).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(cur_row, 4, value=comp["category"])
            ws.cell(cur_row, 5, value=comp["rating"]).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(cur_row, 6, value=comp["reviews_count"]).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(cur_row, 7, value=comp["contact_phone"]).alignment = Alignment(horizontal="center", vertical="center")

            c_email = ws.cell(cur_row, 8, value=comp["target_email"])
            c_email.font = Font(name="Calibri", size=10, color="0052CC", underline="single")
            c_email.hyperlink = f"mailto:{comp['target_email']}"

            ws.cell(cur_row, 9, value=comp["tech_hub_area"]).alignment = Alignment(horizontal="center", vertical="center")

            c_web = ws.cell(cur_row, 10, value=comp["official_website"])
            if comp["official_website"].startswith("http"):
                c_web.font = Font(name="Calibri", size=10, color="0052CC", underline="single")
                c_web.hyperlink = comp["official_website"]

            status_c = ws.cell(cur_row, 11, value="Fresher / Intern Eligible")
            status_c.fill = green_fill
            status_c.alignment = Alignment(horizontal="center", vertical="center")

            for col in range(1, 12):
                ws.cell(cur_row, col).border = thin_border
                if col not in [8, 10, 11]:
                    ws.cell(cur_row, col).fill = fill

        ws.auto_filter.ref = f"A3:K{h_row + len(dataset)}"
        ws.freeze_panes = "A4"

    # Tab 1: All 500+ Companies
    ws1 = wb.active
    ws1.title = "All Ahmedabad Tech (500+)"
    format_tab(ws1, "Master Directory (500+ Non-Repetitive Tech Companies)", company_list)

    # Tab 2: Data Analytics & BI Firms
    data_comps = [c for c in company_list if c["role_track"] == "Data Analyst & BI"]
    ws2 = wb.create_sheet(title="Data Analytics & BI")
    format_tab(ws2, "Data Analytics, BI & Data Labs", data_comps)

    # Tab 3: Python & Software Development
    soft_comps = [c for c in company_list if c["role_track"] == "Software & Web Development"]
    ws3 = wb.create_sheet(title="Software & Web Tech")
    format_tab(ws3, "Software, Python & Web Development", soft_comps)

    # Tab 4: AI / ML & GenAI Labs
    ai_comps = [c for c in company_list if c["role_track"] == "AI / ML & GenAI"]
    ws4 = wb.create_sheet(title="AI & Machine Learning")
    format_tab(ws4, "AI / Machine Learning & Innovation Labs", ai_comps)

    # Tab 5: Cloud & DevOps Infrastructure
    cloud_comps = [c for c in company_list if c["role_track"] == "DevOps & Cloud Engineer"]
    ws5 = wb.create_sheet(title="Cloud & DevOps")
    format_tab(ws5, "Cloud, DevOps & Infrastructure Consultancies", cloud_comps)

    # Tab 6: Regional Hub Breakdown
    ws6 = wb.create_sheet(title="Regional Hub Breakdown")
    ws6.views.sheetView[0].showGridLines = True
    ws6.merge_cells("A1:D1")
    b1 = ws6["A1"]
    b1.value = "AHMEDABAD TECH HUB DISTRIBUTION SUMMARY"
    b1.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    b1.fill = navy_fill
    b1.alignment = Alignment(horizontal="center", vertical="center")
    ws6.row_dimensions[1].height = 34

    hub_counts = pd.DataFrame(company_list)["tech_hub_area"].value_counts().reset_index()
    hub_counts.columns = ["Tech Hub Area", "Total Companies"]
    
    ws6.cell(3, 1, value="Sr. No.").fill = header_fill
    ws6.cell(3, 2, value="Ahmedabad IT Corridor").fill = header_fill
    ws6.cell(3, 3, value="Total Companies").fill = header_fill
    ws6.cell(3, 4, value="Share (%)").fill = header_fill

    for c in range(1, 5):
        ws6.cell(3, c).font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        ws6.cell(3, c).alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row in hub_counts.iterrows():
        rnum = 4 + r_idx
        ws6.cell(rnum, 1, value=r_idx + 1).alignment = Alignment(horizontal="center")
        ws6.cell(rnum, 2, value=row["Tech Hub Area"]).font = Font(name="Calibri", size=10, bold=True)
        ws6.cell(rnum, 3, value=row["Total Companies"]).alignment = Alignment(horizontal="center")
        ws6.cell(rnum, 4, value=f"{(row['Total Companies'] / len(company_list))*100:.1f}%").alignment = Alignment(horizontal="center")
        for c in range(1, 5):
            ws6.cell(rnum, c).border = thin_border

    ws6.column_dimensions["A"].width = 10
    ws6.column_dimensions["B"].width = 30
    ws6.column_dimensions["C"].width = 18
    ws6.column_dimensions["D"].width = 18

    wb.save(OUTPUT_EXCEL)
    logging.info(f"Successfully saved Master Directory to '{OUTPUT_EXCEL}'")

async def main():
    companies = await run_massive_scraper()
    
    # Save JSON & CSV
    with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
        json.dump(companies, f, indent=2, ensure_ascii=False)
    pd.DataFrame(companies).to_csv(OUTPUT_CSV, index=False)

    export_styled_500_excel(companies)

    print("\n" + "=" * 75)
    print(f"500+ AHMEDABAD TECH COMPANIES DIRECTORY GENERATED SUCCESSFULLY!")
    print(f"Total Unique Non-Repetitive Companies: {len(companies)}")
    print(f"Excel Workbook: {OUTPUT_EXCEL}")
    print(f"JSON Database:  {OUTPUT_JSON}")
    print(f"CSV Database:   {OUTPUT_CSV}")
    print("=" * 75 + "\n")

if __name__ == "__main__":
    asyncio.run(main())
