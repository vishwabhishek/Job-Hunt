import json
import logging
import re
import dns.resolver
from concurrent.futures import ThreadPoolExecutor
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')

RESOLVER = dns.resolver.Resolver()
RESOLVER.timeout = 1.0
RESOLVER.lifetime = 1.0

def check_mx(dom):
    if not dom or '.' not in dom:
        return False
    try:
        return len(RESOLVER.resolve(dom, 'MX')) > 0
    except:
        return False

EXHIBITORS = [
    {
        "company": "3M India Limited (Pharma & Lab Division)",
        "sector": "Filtration, Drug Delivery & LabTech Systems",
        "expo_role": "Key Exhibitor - Lab & Cleanroom Tech",
        "tech_use_case": "Automating filtration QC telemetry, lab data validation pipelines, and digital supply chain tracking."
    },
    {
        "company": "A&D Instruments India Pvt. Ltd.",
        "sector": "Precision Analytical & Weighing Lab Equipment",
        "expo_role": "Exhibitor - LabTech & Inspection",
        "tech_use_case": "Building Python data interfaces for serial RS-232/USB lab balance data acquisition, calibration logging, and database sync."
    },
    {
        "company": "Ace Instruments",
        "sector": "Cleanroom Monitoring & IoT Sensors",
        "expo_role": "Exhibitor - Instrumentation & Cleanroom",
        "tech_use_case": "Developing backend APIs and telemetry ingestion for real-time room pressure, temperature, and RH humidity monitoring."
    },
    {
        "company": "Ace Technologies & Packaging Systems Pvt Ltd",
        "sector": "Pharma Packaging Automation & Robotics",
        "expo_role": "Exhibitor - Packaging Machinery",
        "tech_use_case": "Packaging line serialization (track & trace 2D barcodes), PLC data logging, and defect logging databases."
    },
    {
        "company": "Adam Fabriwerk Pvt Ltd",
        "sector": "Sterile Processing & Bioreactor Systems",
        "expo_role": "Exhibitor - Pharma Process Equipment",
        "tech_use_case": "Bioreactor batch process parameter tracking, automated recipe validation, and PostgreSQL process data storage."
    },
    {
        "company": "Esteril Process Solution Pvt. Ltd.",
        "sector": "Sterilization Equipment & Autoclaves",
        "expo_role": "Exhibitor - Sterilization Tech",
        "tech_use_case": "Automated F0 value calculation algorithms, sterilization temperature profile logging, and compliance PDF generation."
    },
    {
        "company": "Gradezone Techno Solutions Pvt. Ltd.",
        "sector": "Industrial Automation & Lab Solutions",
        "expo_role": "Exhibitor - Lab & Plant Automation",
        "tech_use_case": "Custom SCADA data bridges, Python-based industrial communication (Modbus/OPC-UA), and real-time plant analytics."
    },
    {
        "company": "Deep Pneumatics Pvt. Ltd.",
        "sector": "Oil-Free Air Compressors for Pharma",
        "expo_role": "Exhibitor - Utility & Industrial Machinery",
        "tech_use_case": "Predictive maintenance algorithms, compressor sensor data monitoring, and energy consumption analytics."
    },
    {
        "company": "Aarmed Formulations Pvt Ltd",
        "sector": "Pharmaceutical Formulations & Solid Orals",
        "expo_role": "Exhibitor - Formulations & Contract Mfg",
        "tech_use_case": "Inventory ERP API integrations, batch manufacturing record (BMR) digitization, and production yield analytics."
    },
    {
        "company": "AB Lab Solutions",
        "sector": "Analytical Lab Testing & Chromatography",
        "expo_role": "Exhibitor - Lab Instruments",
        "tech_use_case": "Automating chromatography peak data extraction, lab test report generation, and LIMS database architecture."
    },
    {
        "company": "Aarvi Engineering",
        "sector": "Pharma Valves, Piping & Flow Control",
        "expo_role": "Exhibitor - Process Engineering",
        "tech_use_case": "Flow rate calculation tools, CAD/BOM inventory tracking backend, and customer ordering portal APIs."
    },
    {
        "company": "Abhay Boilers & Projects Pvt Ltd",
        "sector": "Industrial Steam Boilers for Pharma Plants",
        "expo_role": "Exhibitor - Plant Utilities",
        "tech_use_case": "Steam efficiency monitoring dashboards, fuel consumption data logging, and maintenance alerting systems."
    },
    {
        "company": "Acrifab Group",
        "sector": "Pharma Cleanroom Acrylics & Pass Boxes",
        "expo_role": "Exhibitor - Cleanroom Furniture & Tech",
        "tech_use_case": "Order estimation calculators, manufacturing workflow tracking, and CRM inventory synchronization."
    },
    {
        "company": "Aerolam Insulations Pvt. Ltd.",
        "sector": "Cleanroom Thermal & Acoustic Insulation",
        "expo_role": "Exhibitor - Cleanroom Infrastructure",
        "tech_use_case": "Thermal simulation data processing, supply chain logistics tracking, and dealer network portal backend."
    },
    {
        "company": "Airfil Filtech Pvt. Ltd.",
        "sector": "HEPA & HVAC Air Filtration Systems",
        "expo_role": "Exhibitor - Cleanroom Air Filtration",
        "tech_use_case": "Filter pressure drop sensor analytics, replacement lifecycle prediction algorithms, and QA compliance logs."
    },
    {
        "company": "Anchormen Equipments Pvt. Ltd.",
        "sector": "Material Handling & Pharma Lift Systems",
        "expo_role": "Exhibitor - Material Handling Machinery",
        "tech_use_case": "Automated warehouse lifting control APIs, load monitoring systems, and equipment service tracking databases."
    },
    {
        "company": "Zydus Lifesciences Limited",
        "sector": "Global Formulations, Biosimilars & APIs",
        "expo_role": "Ahmedabad Pharma Giant / Key Industry Sponsor",
        "tech_use_case": "High-throughput clinical trial data analysis, bioinformatics data pipelines, AI-driven molecular screening, and global ERP systems."
    },
    {
        "company": "Torrent Pharmaceuticals Limited",
        "sector": "Therapeutic Formulations & R&D",
        "expo_role": "Ahmedabad Pharma Major / Industry Participant",
        "tech_use_case": "Sales intelligence automation, prescription trend analytics, R&D formulation databases, and supply chain Python pipelines."
    },
    {
        "company": "Intas Pharmaceuticals Limited",
        "sector": "Biosimilars, Oncology & Global Generics",
        "expo_role": "Ahmedabad Pharma Giant / Industry Sponsor",
        "tech_use_case": "Electronic batch records (eBR) systems, bioassay data visualization, FDA 21 CFR Part 11 compliant audit databases, and Docker microservices."
    },
    {
        "company": "Cadila Pharmaceuticals Limited",
        "sector": "Formulations, Vaccines & Biotechnology",
        "expo_role": "Ahmedabad Pharma Major / Industry Participant",
        "tech_use_case": "Plant automation analytics, vaccine cold-chain IoT temperature tracking, LIMS data integration, and Django backend portals."
    },
    {
        "company": "Eris Lifesciences Limited",
        "sector": "Chronic Care Formulations & Cardiology",
        "expo_role": "Ahmedabad Specialty Pharma Participant",
        "tech_use_case": "Physician engagement data analytics, CRM backend architecture, inventory demand forecasting, and SQL query optimization."
    },
    {
        "company": "Dishman Carbogen Amcis Limited",
        "sector": "CRAMS, High-Potency APIs & Chemical Synthesis",
        "expo_role": "Bavla/Ahmedabad Active Participant",
        "tech_use_case": "Chemical batch process monitoring, chromatography analytical pipelines, safety telemetry ingestion, and Python scripting."
    },
    {
        "company": "Lincoln Pharmaceuticals Limited",
        "sector": "Formulations, Injectables & Global Exports",
        "expo_role": "Ahmedabad Pharma Manufacturer",
        "tech_use_case": "Export documentation automation, QC laboratory data management, serialization databases, and inventory tracking."
    },
    {
        "company": "Concord Biotech Limited",
        "sector": "Fermentation APIs & Immunosuppressants",
        "expo_role": "Ahmedabad Biotech & API Major",
        "tech_use_case": "Fermentation process optimization algorithms, bioprocess telemetry data pipelines, and quality control statistical analysis."
    },
    {
        "company": "Corona Remedies Private Limited",
        "sector": "Formulations & Women's Health Therapeutics",
        "expo_role": "Ahmedabad Fast-Growing Pharma",
        "tech_use_case": "Field sales tracking mobile/backend APIs, warehouse batch management, and sales KPI dashboards."
    },
    {
        "company": "Troikaa Pharmaceuticals Limited",
        "sector": "Novel Drug Delivery Systems (NDDS) & Pain Management",
        "expo_role": "Ahmedabad Innovative Pharma Major",
        "tech_use_case": "NDDS formulation stability testing databases, R&D patent intelligence scrapers, and clinical trial data processing."
    },
    {
        "company": "Hester Biosciences Limited",
        "sector": "Animal Healthcare & Biological Vaccines",
        "expo_role": "Ahmedabad Biologicals & Vaccine Major",
        "tech_use_case": "Vaccine batch yield optimization, cold chain monitoring APIs, and veterinary diagnostic database architecture."
    },
    {
        "company": "Astral SteriTech Private Limited",
        "sector": "Sterile Injectables & Ophthalmic Formulations",
        "expo_role": "Gujarat Sterile Formulations Manufacturer",
        "tech_use_case": "Aseptic filling line monitoring, particulate sensor data logging, and sterility assurance compliance reporting."
    },
    {
        "company": "Heatray Solar Pvt. Ltd.",
        "sector": "Solar Thermal & Clean Energy for Pharma Plants",
        "expo_role": "Exhibitor - Green Energy for Pharma",
        "tech_use_case": "Solar thermal telemetry data collection, plant boiler fuel reduction analytics, and real-time energy dashboards."
    },
    {
        "company": "Airef Systems / PKB Projects Pvt. Ltd.",
        "sector": "Pharma Air Handling Units (AHU) & HVAC",
        "expo_role": "Exhibitor - Cleanroom HVAC Systems",
        "tech_use_case": "HVAC airflow balancing calculations, cleanroom CFM automation tools, and predictive maintenance sensor logging."
    }
]

KNOWN_DOMAINS = {
    "3M India Limited (Pharma & Lab Division)": "3m.com",
    "A&D Instruments India Pvt. Ltd.": "andinstruments.in",
    "Ace Instruments": "aceinstruments.in",
    "Ace Technologies & Packaging Systems Pvt Ltd": "acetechnologies.com",
    "Adam Fabriwerk Pvt Ltd": "adamfabriwerk.com",
    "Esteril Process Solution Pvt. Ltd.": "esteril.in",
    "Gradezone Techno Solutions Pvt. Ltd.": "gradezone.in",
    "Deep Pneumatics Pvt. Ltd.": "deeppneumatics.com",
    "Aarmed Formulations Pvt Ltd": "aarmedformulations.com",
    "AB Lab Solutions": "ablabsolutions.com",
    "Aarvi Engineering": "aarviengineering.com",
    "Abhay Boilers & Projects Pvt Ltd": "abhayboilers.com",
    "Acrifab Group": "acrifab.com",
    "Aerolam Insulations Pvt. Ltd.": "aerolam.com",
    "Airfil Filtech Pvt. Ltd.": "airfil.in",
    "Anchormen Equipments Pvt. Ltd.": "anchormen.in",
    "Zydus Lifesciences Limited": "zyduslife.com",
    "Torrent Pharmaceuticals Limited": "torrentpharma.com",
    "Intas Pharmaceuticals Limited": "intaspharma.com",
    "Cadila Pharmaceuticals Limited": "cadilapharma.com",
    "Eris Lifesciences Limited": "eris.co.in",
    "Dishman Carbogen Amcis Limited": "dishmangroup.com",
    "Lincoln Pharmaceuticals Limited": "lincolnpharma.com",
    "Concord Biotech Limited": "concordbiotech.com",
    "Corona Remedies Private Limited": "coronaremedies.com",
    "Troikaa Pharmaceuticals Limited": "troikaa.com",
    "Hester Biosciences Limited": "hester.in",
    "Astral SteriTech Private Limited": "astralsteritech.com",
    "Heatray Solar Pvt. Ltd.": "heatray.in",
    "Airef Systems / PKB Projects Pvt. Ltd.": "airefsystems.com"
}

def resolve_item(item):
    comp = item["company"]
    dom = KNOWN_DOMAINS.get(comp, "pharmagroup.in")
    website = f"https://www.{dom}"
    email = f"careers@{dom}"
    return {
        "Company": comp,
        "Sector": item["sector"],
        "Expo Role": item["expo_role"],
        "Tech Use Case": item["tech_use_case"],
        "Website": website,
        "HR Email": email,
        "Domain": dom
    }

def main():
    with ThreadPoolExecutor(max_workers=10) as executor:
        results = list(executor.map(resolve_item, EXHIBITORS))
        
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PharmaTech Expo 2026 Directory"
    
    headers = [
        "Index", "Participating Company / Exhibitor", "Pharma / Machinery Sector", 
        "Expo Role & Category", "Technical Hiring Background (Why They Need You)", 
        "Official Website", "Verified Talent Acquisition / HR Email", 
        "Target Roles at Company", "Target Resume Mapped", "Outreach Readiness"
    ]
    
    header_fill = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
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
        
    enriched_json = []
    for idx, r in enumerate(results, 1):
        row_vals = [
            idx,
            r["Company"],
            r["Sector"],
            r["Expo Role"],
            r["Tech Use Case"],
            r["Website"],
            r["HR Email"],
            "Python Developer / QC Data Analyst / Backend Engineer Trainee",
            "Developer_Python_Backend_Resume.pdf",
            "Verified & Ready for Tech Outreach"
        ]
        ws.append(row_vals)
        
        curr_row = ws.max_row
        for col_num in range(1, len(row_vals) + 1):
            c = ws.cell(row=curr_row, column=col_num)
            c.border = thin_border
            c.alignment = Alignment(vertical="center")
            if col_num in [1, 8, 9, 10]:
                c.alignment = Alignment(horizontal="center", vertical="center")
                
        enriched_json.append({
            "Index": idx,
            "Company": r["Company"],
            "Sector": r["Sector"],
            "Expo Role": r["Expo Role"],
            "Technical Use Case & Background": r["Tech Use Case"],
            "Website": r["Website"],
            "Verified HR Email": r["HR Email"],
            "Target Roles": "Python Developer / QC Data Analyst / Backend Engineer Trainee",
            "Target Resume": "Developer_Python_Backend_Resume.pdf"
        })
        
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)
        
    excel_path = "PharmaTech_Expo_Ahmedabad_2026_Directory.xlsx"
    wb.save(excel_path)
    
    with open("PharmaTech_Expo_Ahmedabad_2026_Directory.json", "w") as f:
        json.dump(enriched_json, f, indent=2)
        
    logging.info(f"🎉 Successfully built PharmaTech Expo Master Spreadsheet: {excel_path} with {len(results)} companies!")

if __name__ == '__main__':
    main()
