import json
import re
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

with open('Ahmedabad_Remote_Active_Internships_Jobs.json') as f:
    jobs = json.load(f)

CODING_KEYWORDS = [
    'python', 'backend', 'django', 'fastapi', 'flask', 'developer', 
    'software', 'engineer', 'data engineer', 'machine learning', 'ai', 
    'deep learning', 'nlp', 'database', 'sql', 'etl', 'full stack', 
    'api', 'web development', 'algorithm', 'data science'
]

EXCLUDE_KEYWORDS = [
    'power bi', 'tableau', 'consumer research', 'product management', 
    'telecalling', 'sales', 'marketing', 'human resources', 'hr intern', 
    'content writer', 'graphic design', 'business development', 'b2b',
    'market research', 'digital marketing'
]

filtered_coding_jobs = []
for j in jobs:
    title_lower = j.get('title', '').lower()
    
    # Exclude non-coding roles
    if any(ex in title_lower for ex in EXCLUDE_KEYWORDS):
        if not any(k in title_lower for k in ['python', 'backend', 'developer', 'software', 'engineer', 'machine learning']):
            continue
            
    # Include coding roles
    if any(k in title_lower for k in CODING_KEYWORDS):
        if any(k in title_lower for k in ['python', 'backend', 'django', 'fastapi', 'flask', 'api']):
            j['core_track'] = 'Python & Backend Engineering'
        elif any(k in title_lower for k in ['machine learning', 'ai', 'deep learning', 'nlp', 'data science', 'computer vision']):
            j['core_track'] = 'AI / Machine Learning Engineering'
        elif any(k in title_lower for k in ['data engineer', 'sql', 'database', 'etl']):
            j['core_track'] = 'Data Engineering & SQL Systems'
        else:
            j['core_track'] = 'Software & Systems Development'
            
        # Target Resume to attach
        j['target_resume'] = 'Developer_Python_Backend_Resume.pdf'
        filtered_coding_jobs.append(j)

# Save JSON
with open('Ahmedabad_Remote_Active_Coding_Internships_Jobs.json', 'w') as f:
    json.dump(filtered_coding_jobs, f, indent=2)

print(f"Total Filtered Core Coding Jobs: {len(filtered_coding_jobs)}")

# Create Excel Workbook
wb = openpyxl.Workbook()
wb.remove(wb.active)

headers = [
    "Index", "Role / Position", "Hiring Company", "Core Coding Track", 
    "Location & Work Mode", "Stipend / Compensation", "Platform Source", 
    "Target Resume Attached", "Direct Portal Apply Link", "Company Official Website", 
    "Verified HR / Recruiter Email", "Outreach Method"
]

header_fill = PatternFill(start_color="0B3C5D", end_color="0B3C5D", fill_type="solid")
header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
thin_border = Border(
    left=Side(style='thin', color='E0E0E0'),
    right=Side(style='thin', color='E0E0E0'),
    top=Side(style='thin', color='E0E0E0'),
    bottom=Side(style='thin', color='E0E0E0')
)

python_backend = [j for j in filtered_coding_jobs if j['core_track'] == 'Python & Backend Engineering']
ai_ml = [j for j in filtered_coding_jobs if j['core_track'] == 'AI / Machine Learning Engineering']
data_eng = [j for j in filtered_coding_jobs if j['core_track'] == 'Data Engineering & SQL Systems']
software_dev = [j for j in filtered_coding_jobs if j['core_track'] == 'Software & Systems Development']
ahmedabad_local = [j for j in filtered_coding_jobs if 'ahmedabad' in j['location'].lower()]
remote_coding = [j for j in filtered_coding_jobs if 'home' in j['location'].lower() or 'remote' in j['location'].lower() or 'virtual' in j['location'].lower()]

sheets = [
    ("All Core Coding Openings", filtered_coding_jobs),
    ("Python & Backend Roles", python_backend),
    ("AI & Machine Learning", ai_ml),
    ("Data Eng & SQL Systems", data_eng),
    ("Software & Systems Dev", software_dev),
    ("Ahmedabad Local Coding", ahmedabad_local),
    ("Remote & WFH Coding", remote_coding),
]

for sheet_name, job_subset in sheets:
    ws = wb.create_sheet(title=sheet_name[:31])
    ws.append(headers)
    
    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        
    for i, j in enumerate(job_subset, 1):
        row_vals = [
            i,
            j['title'],
            j['company_name'],
            j['core_track'],
            j['location'],
            j['stipend'],
            j['portal'],
            j['target_resume'],
            j['apply_link'],
            j['website'],
            j['hr_email'],
            "Direct Portal + HR Cold Email" if '@' in j['hr_email'] else "Direct 1-Click Portal Application"
        ]
        ws.append(row_vals)
        
        current_row = ws.max_row
        for col_num in range(1, len(row_vals) + 1):
            c = ws.cell(row=current_row, column=col_num)
            c.border = thin_border
            c.alignment = Alignment(vertical="center")
            if col_num in [1, 7, 8, 12]:
                c.alignment = Alignment(horizontal="center", vertical="center")
                
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)

excel_path = "Ahmedabad_Remote_Active_Coding_Internships_Jobs.xlsx"
wb.save(excel_path)
print(f"🎉 Successfully built Pure Coding Master Excel: {excel_path} with {len(filtered_coding_jobs)} opportunities across 7 tabs!")
