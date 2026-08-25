import json
import re
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def is_valid_email(e):
    if not e or not isinstance(e, str):
        return False
    e = e.strip().lower()
    # Exclude npm/cdn/version package tags like bootstrap@5.3.1 or user@1.0.0
    if re.search(r'@[0-9]+\.[0-9]+', e):
        return False
    if any(ext in e for ext in ['.png', '.jpg', '.jpeg', '.gif', '.svg', '.webp', '.css', '.js', '.woff', '.ttf', '.ico']):
        return False
    if any(dom in e for dom in ['example.com', 'domain.com', 'sentry.io', 'wixpress.com', 'wordpress.org', 'schema.org', 'google.com', 'github.com', 'cloudflare.com', 'jsdelivr.net', 'unpkg.com']):
        return False
    if '@' not in e or '.' not in e.split('@')[-1]:
        return False
    tld = e.split('.')[-1]
    if len(tld) < 2 or not tld.isalpha():
        return False
    return True

def clean_dataset():
    with open('Data_Analyst_Companies_Ahmedabad.json', 'r', encoding='utf-8') as f:
        records = json.load(f)

    for r in records:
        all_e = []
        if r.get('all_emails'):
            raw_list = [x.strip() for x in r['all_emails'].split(',') if x.strip()]
            all_e = [x for x in raw_list if is_valid_email(x)]
        
        # Deduplicate while preserving order
        dedup_emails = []
        for x in all_e:
            if x not in dedup_emails:
                dedup_emails.append(x)
        
        # Sort so business/contact emails come first
        def email_priority(e):
            for idx, prefix in enumerate(['info@', 'contact@', 'sales@', 'hello@', 'business@', 'support@', 'hr@', 'connect@']):
                if e.startswith(prefix):
                    return idx
            return 99

        dedup_emails.sort(key=email_priority)

        r['primary_email'] = dedup_emails[0] if dedup_emails else ''
        r['all_emails'] = ', '.join(dedup_emails) if dedup_emails else ''

    # Save cleaned JSON
    with open('Data_Analyst_Companies_Ahmedabad.json', 'w', encoding='utf-8') as f:
        json.dump(records, f, indent=2, ensure_ascii=False)

    # Save cleaned CSV
    df = pd.DataFrame(records)
    df.to_csv('Data_Analyst_Companies_Ahmedabad.csv', index=False, encoding='utf-8')

    # Regenerate Excel
    generate_styled_excel(records, 'Data_Analyst_Companies_Ahmedabad.xlsx')
    print(f"Successfully cleaned and updated all files for {len(records)} companies.")

def generate_styled_excel(records, output_path="Data_Analyst_Companies_Ahmedabad.xlsx"):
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
        ("Company Name", 36),
        ("Primary Category", 24),
        ("Rating (★)", 12),
        ("Reviews Count", 14),
        ("Contact Number", 18),
        ("Primary Email", 32),
        ("All Discovered Emails", 36),
        ("Area / Locality", 20),
        ("Full Address", 48),
        ("Official Website", 32),
        ("LinkedIn Profile", 32),
        ("Google Maps URL", 24)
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

if __name__ == '__main__':
    clean_dataset()
