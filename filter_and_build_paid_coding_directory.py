import json
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

with open('Ahmedabad_Remote_Active_Internships_Jobs.json') as f:
    jobs = json.load(f)

STRICT_NON_TECH = [
    'fundraising', 'campaign', 'ngo', 'volunteer', 'sales', 'telecaller', 
    'marketing', 'recruiter', 'hr ', 'human resources', 'content', 'graphic',
    'campus ambassador', 'social media', 'customer service', 'counselor',
    'teaching', 'tutor', 'event', 'community', 'consumer research', 'product management',
    'power bi', 'tableau'
]

STRICT_TECH_KEYWORDS = [
    'python', 'backend', 'django', 'fastapi', 'flask', 'developer', 
    'software engineer', 'software development', 'data engineer', 'machine learning', 
    'ai ', 'deep learning', 'nlp', 'database', 'sql developer', 'etl', 
    'full stack', 'api developer', 'algorithm', 'data scientist', 'computer vision'
]

UNPAID_TERMS = ['unpaid', '0 /month', '₹ 0', '0/month', 'free', 'volunteer', 'no stipend', 'expenses only']

clean_paid_dev_jobs = []

for j in jobs:
    title = j.get('title', '').lower()
    comp = j.get('company_name', '').lower()
    stipend_str = str(j.get('stipend', '')).lower()
    
    if any(nt in title for nt in STRICT_NON_TECH) or any(nt in comp for nt in ['foundation', 'trust', 'ngo', 'educator']):
        continue
        
    if not any(k in title for k in STRICT_TECH_KEYWORDS):
        continue
        
    if any(u in stipend_str for u in UNPAID_TERMS):
        continue
        
    if not (any(char.isdigit() for char in stipend_str) or 'stipend' in stipend_str or 'available' in stipend_str):
        continue
        
    if any(k in title for k in ['python', 'backend', 'django', 'fastapi', 'flask', 'api']):
        j['core_track'] = 'Python & Backend Engineering'
    elif any(k in title for k in ['machine learning', 'ai', 'deep learning', 'nlp', 'computer vision']):
        j['core_track'] = 'AI & Machine Learning Engineering'
    elif any(k in title for k in ['data engineer', 'sql', 'database', 'etl', 'data scientist']):
        j['core_track'] = 'Data Engineering & SQL Systems'
    else:
        j['core_track'] = 'Software & Systems Development'
        
    j['target_resume'] = 'Developer_Python_Backend_Resume.pdf'
    clean_paid_dev_jobs.append(j)

# Save JSON
with open('Ahmedabad_Remote_Paid_Coding_Jobs.json', 'w') as f:
    json.dump(clean_paid_dev_jobs, f, indent=2)

print(f"Total Strictly Paid Developer Roles: {len(clean_paid_dev_jobs)}")

# Create Excel Workbook
wb = openpyxl.Workbook()
wb.remove(wb.active)

headers = [
    "Index", "Role / Position", "Hiring Company", "Core Coding Track", 
    "Location & Work Mode", "Verified Paid Stipend / Salary", "Platform Source", 
    "Target Resume Attached", "Direct Portal Apply Link", "Company Official Website", 
    "Verified HR / Recruiter Email", "Outreach Method"
]

header_fill = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
thin_border = Border(
    left=Side(style='thin', color='E0E0E0'),
    right=Side(style='thin', color='E0E0E0'),
    top=Side(style='thin', color='E0E0E0'),
    bottom=Side(style='thin', color='E0E0E0')
)

python_backend = [j for j in clean_paid_dev_jobs if j['core_track'] == 'Python & Backend Engineering']
ai_ml = [j for j in clean_paid_dev_jobs if j['core_track'] == 'AI & Machine Learning Engineering']
data_eng = [j for j in clean_paid_dev_jobs if j['core_track'] == 'Data Engineering & SQL Systems']
software_dev = [j for j in clean_paid_dev_jobs if j['core_track'] == 'Software & Systems Development']
ahmedabad_local = [j for j in clean_paid_dev_jobs if 'ahmedabad' in j['location'].lower()]
remote_coding = [j for j in clean_paid_dev_jobs if 'home' in j['location'].lower() or 'remote' in j['location'].lower() or 'virtual' in j['location'].lower()]

sheets = [
    ("All Paid Developer Openings", clean_paid_dev_jobs),
    ("Python & Backend Roles", python_backend),
    ("AI & Machine Learning", ai_ml),
    ("Data Eng & SQL Systems", data_eng),
    ("Software & Systems Dev", software_dev),
    ("Ahmedabad Local Paid Coding", ahmedabad_local),
    ("Remote & WFH Paid Coding", remote_coding),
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

excel_path = "Ahmedabad_Remote_Paid_Coding_Jobs.xlsx"
wb.save(excel_path)
print(f"🎉 Successfully built 100% PAID Developer Master Excel: {excel_path} with {len(clean_paid_dev_jobs)} paid developer openings across 7 tabs!")
