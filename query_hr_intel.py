import os
import sys
import json
import argparse
import pandas as pd

JSON_FILE = "Master_HR_Intelligence_Directory.json"
EXCEL_FILE = "Master_HR_Intelligence_Directory.xlsx"

def search_leads(role=None, location=None, min_score=0, corp_only=False, keyword=None, limit=50):
    if not os.path.exists(JSON_FILE):
        print(f"Error: {JSON_FILE} not found. Please run hr_intelligence_collector.py first.")
        return []

    with open(JSON_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)

    results = []
    for r in data:
        if min_score and r.get("Legitimacy Score", 0) < min_score:
            continue
        if corp_only and "Corporate" not in r.get("Domain Type", ""):
            continue
        if role:
            title = r.get("Designation / Title", "").lower()
            cat = r.get("Category / Focus", "").lower()
            if role.lower() not in title and role.lower() not in cat:
                continue
        if location:
            loc = r.get("Location / City", "").lower()
            if location.lower() not in loc:
                continue
        if keyword:
            blob = f"{r.get('Company Name', '')} {r.get('Contact Person', '')} {r.get('Email Address', '')} {r.get('Designation / Title', '')}".lower()
            if keyword.lower() not in blob:
                continue

        results.append(r)

    return results[:limit] if limit else results

def main():
    parser = argparse.ArgumentParser(description="Query and filter verified HR & Recruiter Intelligence")
    parser.add_argument("--role", type=str, help="Filter by role / title (e.g., 'Data Analyst', 'AI', 'Intern')")
    parser.add_argument("--location", type=str, help="Filter by city/location (e.g., 'Ahmedabad', 'Remote', 'Bengaluru')")
    parser.add_argument("--keyword", type=str, help="Keyword search across company, name, and email")
    parser.add_argument("--min-score", type=int, default=0, help="Minimum legitimacy score (0-100)")
    parser.add_argument("--corp-only", action="store_true", help="Only show corporate domain emails")
    parser.add_argument("--export", type=str, help="Export matched results to an Excel or CSV file")
    parser.add_argument("--limit", type=int, default=30, help="Number of records to display")

    args = parser.parse_args()

    leads = search_leads(
        role=args.role,
        location=args.location,
        min_score=args.min_score,
        corp_only=args.corp_only,
        keyword=args.keyword,
        limit=None if args.export else args.limit
    )

    print("\n" + "=" * 80)
    print(f"🎯 HR INTELLIGENCE QUERY RESULTS (Found: {len(leads)} matching leads)")
    print("=" * 80)

    if not leads:
        print("No matching leads found for the given criteria.")
        return

    df = pd.DataFrame(leads)
    display_cols = ["Company Name", "Contact Person", "Email Address", "Designation / Title", "Location / City", "Legitimacy Score"]
    
    # Print formatted table
    print(df[display_cols].head(args.limit).to_string(index=False))

    if args.export:
        if args.export.endswith(".csv"):
            df.to_csv(args.export, index=False, encoding="utf-8")
        else:
            df.to_excel(args.export, index=False)
        print(f"\n✅ Exported {len(leads)} filtered leads to '{args.export}'")

if __name__ == "__main__":
    main()
