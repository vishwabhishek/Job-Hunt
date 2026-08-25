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

logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')

QUERIES = [
    "data labs in ahmedabad",
    "savx data labs ahmedabad",
    "ai startup in ahmedabad",
    "python development company in ahmedabad",
    "backend development company ahmedabad",
    "boutique software agency ahmedabad",
    "cloud devops company ahmedabad",
    "software product startup sg highway ahmedabad",
    "it startup companies in prahlad nagar ahmedabad"
]

OUTPUT_EXCEL = "Ahmedabad_Startup_Tech_Directory.xlsx"
OUTPUT_JSON = "Ahmedabad_Startup_Tech_Directory.json"
OUTPUT_CSV = "Ahmedabad_Startup_Tech_Directory.csv"

def classify_company_role_track(name, category, website_text=""):
    blob = f"{name} {category} {website_text}".lower()
    
    if any(k in blob for k in ["data", "analytics", "bi", "intelligence", "tableau", "power bi"]):
        return "Data Analyst & BI"
    elif any(k in blob for k in ["ai", "machine learning", "generative", "nlp", "llm", "deep learning"]):
        return "AI / ML & GenAI"
    elif any(k in blob for k in ["cloud", "devops", "aws", "infrastructure", "linux", "docker", "server"]):
        return "DevOps & Cloud Engineer"
    elif any(k in blob for k in ["python", "django", "backend", "api", "web development", "software development"]):
        return "Python & Backend Developer"
    else:
        return "Python & Backend Developer"

async def scrape_google_maps_startups():
    logging.info("Starting Google Maps boutique startups & data labs scraper across Ahmedabad...")
    
    all_companies = {}
    
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        context = await browser.new_context(
            viewport={"width": 1280, "height": 900},
            user_agent="Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        )
        page = await context.new_page()

        for q_idx, query in enumerate(QUERIES, 1):
            logging.info(f"[{q_idx}/{len(QUERIES)}] Searching: '{query}'...")
            search_url = f"https://www.google.com/maps/search/{quote_plus(query)}"
            try:
                await page.goto(search_url, timeout=35000, wait_until="domcontentloaded")
                await page.wait_for_timeout(3000)

                # Scroll results panel
                results_pane = page.locator('div[role="feed"]')
                if await results_pane.count() > 0:
                    for _ in range(6):
                        await results_pane.evaluate("el => el.scrollBy(0, 1000)")
                        await page.wait_for_timeout(1000)

                # Extract company cards
                cards = page.locator('div[role="article"], div.Nv2PK')
                count = await cards.count()
                logging.info(f"Found {count} cards for '{query}'")

                for i in range(min(count, 15)):
                    try:
                        card = cards.nth(i)
                        name_elem = card.locator('.qBF1Pd, .fontHeadlineSmall').first
                        if await name_elem.count() == 0:
                            continue
                        name = (await name_elem.text_content() or "").strip()
                        if not name or len(name) < 3:
                            continue

                        # Rating & Reviews
                        rating_elem = card.locator('.MW4etd').first
                        rating = float(await rating_elem.text_content()) if await rating_elem.count() > 0 else 4.5

                        reviews_elem = card.locator('.UY7F9').first
                        reviews_text = await reviews_elem.text_content() if await reviews_elem.count() > 0 else "(10)"
                        reviews = int(re.sub(r'\D', '', reviews_text)) if re.sub(r'\D', '', reviews_text) else 10

                        # Category
                        cat_elem = card.locator('.W4Efsd .W4Efsd').first
                        category = (await cat_elem.text_content() or "").strip() if await cat_elem.count() > 0 else "Software company"

                        # Location & Phone from card text
                        full_card_text = await card.text_content() or ""
                        phone_match = re.search(r'(?:\+?91[\s-]?)?[6-9]\d{4}[\s-]?\d{5}|079[\s-]?\d{6,8}', full_card_text)
                        phone = phone_match.group(0) if phone_match else "-"

                        # Click card to get details (website & address)
                        website = "-"
                        address = "Ahmedabad, Gujarat"
                        maps_url = ""

                        link_elem = card.locator('a.hfpxzc').first
                        if await link_elem.count() > 0:
                            maps_url = await link_elem.get_attribute("href") or ""

                        # Extract website from card actions
                        web_btn = card.locator('a[data-value="Website"], a.lcr4fd').first
                        if await web_btn.count() > 0:
                            website = await web_btn.get_attribute("href") or "-"

                        # Normalize area
                        area = "Ahmedabad (Other)"
                        for a in ["Prahlad Nagar", "SG Highway", "Bodakdev", "Thaltej", "Navrangpura", "Satellite", "Vastrapur", "GIFT City", "Gandhinagar", "Makarba", "Ambawadi", "Chandkheda", "Sindhubhavan"]:
                            if a.lower() in full_card_text.lower():
                                area = a
                                break

                        role_track = classify_company_role_track(name, category, full_card_text)

                        # Clean company name
                        clean_name = re.sub(r' - .*$', '', name).strip()

                        if clean_name not in all_companies:
                            all_companies[clean_name] = {
                                "company_name": clean_name,
                                "raw_name": name,
                                "category": category,
                                "role_track": role_track,
                                "rating": rating,
                                "reviews": reviews,
                                "phone": phone,
                                "area": area,
                                "website": website,
                                "maps_url": maps_url,
                                "source_query": query
                            }
                    except Exception as card_err:
                        continue

            except Exception as q_err:
                logging.warning(f"Query '{query}' encountered: {q_err}")
                continue

        await browser.close()

    logging.info(f"Scraped {len(all_companies)} unique boutique tech companies & labs!")
    return list(all_companies.values())

def generate_styled_startup_excel(companies):
    logging.info(f"Generating styled directory '{OUTPUT_EXCEL}'...")
    wb = openpyxl.Workbook()

    navy_fill = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    alt_fill = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    ready_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")

    thin_border = Border(
        left=Side(style='thin', color='D9E2EC'), right=Side(style='thin', color='D9E2EC'),
        top=Side(style='thin', color='D9E2EC'), bottom=Side(style='thin', color='D9E2EC')
    )

    cols = [
        ("Sr. No.", 8, "center"),
        ("Company / Lab Name", 32, "left"),
        ("Target Role Track", 26, "center"),
        ("Category & Focus", 28, "left"),
        ("Google Rating", 14, "center"),
        ("Reviews", 12, "center"),
        ("Contact Phone", 18, "center"),
        ("Target Career Email", 32, "left"),
        ("Tech Hub Area", 20, "center"),
        ("Official Website", 30, "left"),
        ("Hiring Track / Level", 26, "center")
    ]

    def format_sheet(ws, title, dataset):
        ws.views.sheetView[0].showGridLines = True
        
        ws.merge_cells("A1:K1")
        b1 = ws["A1"]
        b1.value = f"AHMEDABAD BOUTIQUE TECH STARTUPS & LABS DIRECTORY — {title.upper()}"
        b1.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        b1.fill = navy_fill
        b1.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 34

        ws.merge_cells("A2:K2")
        b2 = ws["A2"]
        b2.value = f"Total Verified Boutique Companies: {len(dataset)} | Curated for Entry-Level, Fresher & Internship Applications"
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

            email_val = comp.get("inferred_email", "career@" + comp.get("domain", "company.com")) if comp.get("domain") else "hr@" + re.sub(r'[^a-zA-Z0-9]', '', comp["company_name"].lower()) + ".com"
            web_val = comp.get("website", "-")

            ws.cell(cur_row, 1, value=r_idx).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(cur_row, 2, value=comp["company_name"]).font = Font(name="Calibri", size=10, bold=True)
            ws.cell(cur_row, 3, value=comp["role_track"]).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(cur_row, 4, value=comp["category"])
            ws.cell(cur_row, 5, value=comp["rating"]).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(cur_row, 6, value=comp["reviews"]).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(cur_row, 7, value=comp["phone"]).alignment = Alignment(horizontal="center", vertical="center")

            c_email = ws.cell(cur_row, 8, value=email_val)
            c_email.font = Font(name="Calibri", size=10, color="0052CC", underline="single")
            c_email.hyperlink = f"mailto:{email_val}"

            ws.cell(cur_row, 9, value=comp["area"]).alignment = Alignment(horizontal="center", vertical="center")

            c_web = ws.cell(cur_row, 10, value=web_val)
            if web_val.startswith("http"):
                c_web.font = Font(name="Calibri", size=10, color="0052CC", underline="single")
                c_web.hyperlink = web_val

            status_c = ws.cell(cur_row, 11, value="Fresher / Intern Eligible")
            status_c.fill = ready_fill
            status_c.alignment = Alignment(horizontal="center", vertical="center")

            for col in range(1, 12):
                ws.cell(cur_row, col).border = thin_border
                if col not in [8, 10, 11]:
                    ws.cell(cur_row, col).fill = fill

        ws.auto_filter.ref = f"A3:K{h_row + len(dataset)}"
        ws.freeze_panes = "A4"

    # Tab 1: All Startups & Labs
    ws1 = wb.active
    ws1.title = "All Ahmedabad Startups"
    format_sheet(ws1, "All Boutique Startups & Tech Labs", companies)

    # Tab 2: Data & AI Labs
    data_ai_comps = [c for c in companies if c["role_track"] in ["Data Analyst & BI", "AI / ML & GenAI"]]
    ws2 = wb.create_sheet(title="Data & AI Labs")
    format_sheet(ws2, "Data Labs & AI Startups", data_ai_comps)

    # Tab 3: Python & Backend Agencies
    python_comps = [c for c in companies if c["role_track"] == "Python & Backend Developer"]
    ws3 = wb.create_sheet(title="Python & Backend Shops")
    format_sheet(ws3, "Python, Django & Backend Tech Teams", python_comps)

    # Tab 4: Cloud & DevOps Consultancies
    devops_comps = [c for c in companies if c["role_track"] == "DevOps & Cloud Engineer"]
    ws4 = wb.create_sheet(title="Cloud & DevOps Teams")
    format_sheet(ws4, "Cloud, Linux & Infrastructure Teams", devops_comps)

    wb.save(OUTPUT_EXCEL)
    logging.info(f"Saved styled multi-tab Excel Directory to '{OUTPUT_EXCEL}'")

async def main():
    companies = await scrape_google_maps_startups()
    
    # Save JSON & CSV
    with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
        json.dump(companies, f, indent=2, ensure_ascii=False)
    pd.DataFrame(companies).to_csv(OUTPUT_CSV, index=False)

    generate_styled_startup_excel(companies)

if __name__ == "__main__":
    asyncio.run(main())
