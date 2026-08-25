import os
import re
import json
import logging
from concurrent.futures import ThreadPoolExecutor, as_completed
import dns.resolver
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

logging.basicConfig(level=logging.INFO, format='%(asctime)s [%(levelname)s] %(message)s')

EXCEL_FILE = "Ahmedabad_500_Tech_Companies.xlsx"
OUTPUT_RECOVERED_JSON = "Recovered_Lagged_Companies.json"

RESOLVER = dns.resolver.Resolver()
RESOLVER.nameservers = ['8.8.8.8', '1.1.1.1', '8.8.4.4']
RESOLVER.timeout = 4.0
RESOLVER.lifetime = 4.0

def verify_single_company(company_info):
    domain = company_info["domain"]
    try:
        ans = RESOLVER.resolve(domain, 'MX')
        mx_hosts = [str(m.exchange).strip('.').lower() for m in ans]
        if mx_hosts:
            company_info["is_valid"] = True
            company_info["mx_hosts"] = mx_hosts
            return company_info
    except Exception:
        try:
            ans_a = RESOLVER.resolve(domain, 'A')
            if ans_a:
                company_info["is_valid"] = True
                company_info["mx_hosts"] = ["Direct A Host"]
                return company_info
        except Exception:
            pass

    company_info["is_valid"] = False
    company_info["mx_hosts"] = []
    return company_info

def run_fast_recovery():
    if not os.path.exists(EXCEL_FILE):
        print(f"Error: {EXCEL_FILE} not found.")
        return

    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb["All Ahmedabad Tech (500+)"]

    candidates = []
    for r in range(4, ws.max_row + 1):
        stat = str(ws.cell(r, 12).value or "")
        live_stat = str(ws.cell(r, 15).value or "")
        cname = str(ws.cell(r, 2).value or "").strip()
        track = str(ws.cell(r, 3).value or "").strip()
        email = str(ws.cell(r, 8).value or "").strip().lower()
        web = str(ws.cell(r, 10).value or "").strip()

        if "Skipped" in stat or "Failed" in stat or "Queued" in live_stat:
            candidates.append({
                "row": r,
                "company_name": cname,
                "role_track": track,
                "target_email": email,
                "domain": email.split('@')[-1],
                "official_website": web,
                "previous_status": stat
            })

    print(f"Auditing {len(candidates)} skipped/failed leads concurrently across 20 worker threads...")

    recovered_valid = []
    permanently_dead = []

    with ThreadPoolExecutor(max_workers=20) as executor:
        futures = [executor.submit(verify_single_company, c) for c in candidates]
        for f in as_completed(futures):
            res = f.result()
            if res["is_valid"]:
                recovered_valid.append(res)
            else:
                permanently_dead.append(res)

    # Save to JSON
    with open(OUTPUT_RECOVERED_JSON, "w", encoding="utf-8") as f:
        json.dump(recovered_valid, f, indent=2, ensure_ascii=False)

    print("\n" + "=" * 75)
    print("DNS MX RE-TEST & INTERNET LAG RECOVERY AUDIT COMPLETE!")
    print(f"Total Leads Audited:                  {len(candidates)}")
    print(f"✅ Recovered Valid Live Companies:    {len(recovered_valid)} (Ready to Send!)")
    print(f"❌ Truly Inactive / Parked Domains:   {len(permanently_dead)} (Safely Filtered)")
    print("=" * 75 + "\n")

    if recovered_valid:
        print("Sample Recovered Live Companies from Lagged Batches:")
        for idx, comp in enumerate(recovered_valid[:12], 1):
            print(f"{idx:2d}. {comp['company_name']:<35} | Email: {comp['target_email']:<30} | MX: {comp['mx_hosts'][:1]}")

    # Update Excel
    blue_fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
    for comp in recovered_valid:
        r = comp["row"]
        ws.cell(r, 12, value="Recovered (Queued for Next Send)")
        ws.cell(r, 15, value="Queued (Ready to Send)").fill = blue_fill

    wb.save(EXCEL_FILE)
    print(f"\nUpdated {EXCEL_FILE} with recovered queue status!")

if __name__ == "__main__":
    run_fast_recovery()
