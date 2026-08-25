import os
import re
import json
import openpyxl
from openpyxl.styles import PatternFill

BOUNCED_EMAILS = [
    "info@byteprophecy.com", "info@brainybeam.com", "contact@hexylon.com", 
    "contact@intency.in", "info@royaltechnosoft.com", "contact@riveredgeanalytics.com",
    "info@www.vnurture.in", "info@dataflexanalytics.com", "info@maxgentechnologies.com",
    "info@waytocode.com", "manav@circleback.ai", "noreply@ubicrm.co.in", "info@eccentricbusiness.com"
]

def update_bounces_in_excel():
    red_fill = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
    
    # 1. Update Ahmedabad Tracker
    ahmedabad_file = "Data_Analyst_Companies_Ahmedabad.xlsx"
    if os.path.exists(ahmedabad_file):
        wb = openpyxl.load_workbook(ahmedabad_file)
        ws = wb["Companies Directory"]
        for r in range(4, ws.max_row + 1):
            email_val = str(ws.cell(r, 7).value or "").strip().lower()
            for b in BOUNCED_EMAILS:
                if b.lower() in email_val:
                    status_cell = ws.cell(r, 14, value="Bounced (Inactive Mailbox)")
                    status_cell.fill = red_fill
                    break
        wb.save(ahmedabad_file)
        print("Updated Ahmedabad Excel sheet with bounce statuses.")

    # 2. Update Master Intelligence Directory
    master_file = "Master_HR_Intelligence_Directory.xlsx"
    if os.path.exists(master_file):
        wb = openpyxl.load_workbook(master_file)
        for sname in wb.sheetnames:
            ws = wb[sname]
            for r in range(4, ws.max_row + 1):
                email_val = str(ws.cell(r, 4).value or "").strip().lower()
                for b in BOUNCED_EMAILS:
                    if b.lower() in email_val:
                        ws.cell(r, 10, value="Bounced (Inactive Mailbox)").fill = red_fill
                        break
        wb.save(master_file)
        print("Updated Master Intelligence Excel sheet with bounce statuses.")

if __name__ == "__main__":
    update_bounces_in_excel()
