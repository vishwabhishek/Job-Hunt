import os
import time
import json
import random
import logging
from datetime import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment

import cold_email_engine
from email_templates import get_cold_email_content

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler("leaked_hr_outreach.log", mode="a", encoding="utf-8")
    ]
)

EXCEL_FILE = "Data_Analyst_Companies_Ahmedabad.xlsx"
RESUME_PDF = "Developer_Data_Analyst_Resume.pdf"

# Verified Ahmedabad & Gujarat HR / Hiring Leads extracted from 7500+ Leaked HR list
AHMEDABAD_LEAKED_HRS = [
    {
        "name": "JHS Associates LLP",
        "person_name": "Sonali Saxena",
        "email": "sonali.saxena@jhsassociatesllp.in",
        "role": "Data Analyst Intern",
        "location": "Ahmedabad, Gujarat",
        "notes": "Direct Data Analyst Intern hiring lead from 7500+ HR List"
    },
    {
        "name": "Sodexo",
        "person_name": "Chaitanya Sonavane",
        "email": "Chaitanya.sonavane@sodexo.com",
        "role": "Data Analyst",
        "location": "Ahmedabad, Gujarat",
        "notes": "Direct Data Analyst hiring lead from 7500+ HR List"
    },
    {
        "name": "AllianceTek Inc.",
        "person_name": "Gargi Nathvani / Jesica Martin",
        "email": "hr@alliancetek.com",
        "role": "HR / Talent Acquisition",
        "location": "Ahmedabad, Gujarat",
        "notes": "Ahmedabad IT & Analytics Services"
    },
    {
        "name": "Positiwise Infotech",
        "person_name": "HR Team",
        "email": "hr@positiwise.com",
        "role": "HR / Talent Acquisition",
        "location": "Ahmedabad, Gujarat",
        "notes": "Ahmedabad Software & Analytics Solutions"
    },
    {
        "name": "BoscTechLabs",
        "person_name": "Dhara Acharya",
        "email": "dhara.acharya@bosctechlabs.com",
        "role": "HR & Talent Partner",
        "location": "Gujarat / Ahmedabad",
        "notes": "Tech & Data Services"
    },
    {
        "name": "Gujarat Terce",
        "person_name": "Priyanshi / Kushagra",
        "email": "priyanshi@gujaratterce.com",
        "role": "Corporate HR",
        "location": "Ahmedabad / Gujarat",
        "notes": "Gujarat Corporate HR Lead"
    },
    {
        "name": "Workforce Logiq",
        "person_name": "Jayendra Solanki",
        "email": "jasolanki@workforcelogiq.com",
        "role": "Director - Talent Acquisition",
        "location": "Gujarat / Ahmedabad",
        "notes": "Executive Talent Acquisition Lead"
    },
    {
        "name": "Woyce",
        "person_name": "K Solanki",
        "email": "ksolanki@woyce.io",
        "role": "Talent & Operations",
        "location": "Gujarat / Ahmedabad",
        "notes": "AI & Voice Analytics"
    }
]

def append_to_excel_tracker(leads_status):
    """Appends these verified direct HR leads to the Master Excel Tracker."""
    if not os.path.exists(EXCEL_FILE):
        return

    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb["Companies Directory"]
        
        thin_border = openpyxl.styles.Border(
            left=openpyxl.styles.Side(style='thin', color='D9E2EC'),
            right=openpyxl.styles.Side(style='thin', color='D9E2EC'),
            top=openpyxl.styles.Side(style='thin', color='D9E2EC'),
            bottom=openpyxl.styles.Side(style='thin', color='D9E2EC')
        )
        bold_font = Font(name="Calibri", size=10, bold=True)
        regular_font = Font(name="Calibri", size=10)
        link_font = Font(name="Calibri", size=10, color="0052CC", underline="single")
        green_fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")

        # Check existing emails to prevent duplicates
        existing_emails = set()
        for r in range(4, ws.max_row + 1):
            em = ws.cell(r, 7).value
            if em:
                existing_emails.add(str(em).strip().lower())

        start_row = ws.max_row + 1
        for lead in leads_status:
            if lead["email"].lower() in existing_emails:
                continue

            sr_no = start_row - 3
            ws.row_dimensions[start_row].height = 24
            
            ws.cell(start_row, 1, value=sr_no).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(start_row, 2, value=f"{lead['name']} ({lead['person_name']})").font = bold_font
            ws.cell(start_row, 3, value=lead['role']).font = regular_font
            ws.cell(start_row, 4, value="-").alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(start_row, 5, value=0).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(start_row, 6, value="HR Direct").alignment = Alignment(horizontal="center", vertical="center")
            
            c_email = ws.cell(start_row, 7, value=lead['email'])
            c_email.font = link_font
            c_email.hyperlink = f"mailto:{lead['email']}"
            
            ws.cell(start_row, 8, value=lead['email']).font = regular_font
            ws.cell(start_row, 9, value=lead['location']).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(start_row, 10, value=f"{lead['location']} (Source: 7500+ HR List)").font = regular_font
            ws.cell(start_row, 11, value="HR Database").font = regular_font
            ws.cell(start_row, 12, value="-").alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(start_row, 13, value="-").alignment = Alignment(horizontal="center", vertical="center")

            status_cell = ws.cell(start_row, 14, value=lead.get('status', 'Sent'))
            status_cell.alignment = Alignment(horizontal="center", vertical="center")
            status_cell.fill = green_fill

            for col in range(1, 15):
                ws.cell(start_row, col).border = thin_border

            start_row += 1

        wb.save(EXCEL_FILE)
        logging.info("Master Excel tracker updated with 7500+ Ahmedabad HR leads.")
    except Exception as e:
        logging.warning(f"Could not update Excel: {e}")

def main():
    cfg = cold_email_engine.load_or_create_config()
    sender_email = cfg["sender_email"]
    app_password = cfg["app_password"]

    if not app_password:
        print("ERROR: Gmail App Password is not configured.")
        return

    print(f"\nTargeting {len(AHMEDABAD_LEAKED_HRS)} verified Ahmedabad & Gujarat HR / Hiring Leads...")
    
    server = None
    try:
        import smtplib
        server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
        server.login(sender_email, app_password)
    except Exception as e:
        logging.error(f"Failed to connect to SMTP: {e}")
        return

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    sent_leads = []

    try:
        for idx, lead in enumerate(AHMEDABAD_LEAKED_HRS, 1):
            comp_name = lead["name"]
            person_name = lead["person_name"]
            target_email = lead["email"]
            role = lead.get("role", "Data Analyst")

            logging.info(f"[{idx}/{len(AHMEDABAD_LEAKED_HRS)}] Sending to: {person_name} at {comp_name} ({target_email})...")

            # Personalize greeting using person's first name if available
            first_name = person_name.split()[0] if person_name and '/' not in person_name and 'Team' not in person_name else None
            subject, html, text = get_cold_email_content(comp_name, recipient_name=first_name, role_type="Internship")

            msg = cold_email_engine.create_email_message(sender_email, cfg["sender_name"], target_email, subject, html, text, RESUME_PDF)

            try:
                try:
                    cold_email_engine.send_single_email(server, sender_email, target_email, msg)
                except Exception as send_err:
                    logging.warning(f"SMTP re-connecting ({send_err})...")
                    server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
                    server.login(sender_email, app_password)
                    cold_email_engine.send_single_email(server, sender_email, target_email, msg)

                logging.info(f"✅ Successfully delivered to {person_name} ({target_email})")
                lead["status"] = f"Sent on {now_str}"
                sent_leads.append(lead)
            except Exception as e:
                logging.error(f"❌ Failed to send to {target_email}: {e}")
                lead["status"] = f"Failed: {str(e)[:30]}"

            # Throttling
            if idx < len(AHMEDABAD_LEAKED_HRS):
                delay = random.randint(45, 70)
                logging.info(f"⏳ Throttling for {delay} seconds to protect sender reputation...")
                time.sleep(delay)

    finally:
        if server:
            try:
                server.quit()
            except Exception:
                pass

    append_to_excel_tracker(sent_leads)
    print("\n" + "=" * 70)
    print(f"LEAKED HR OUTREACH COMPLETE! Successfully delivered: {len(sent_leads)} direct HR emails.")
    print("=" * 70 + "\n")

if __name__ == "__main__":
    main()
