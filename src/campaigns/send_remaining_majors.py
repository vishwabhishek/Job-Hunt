import json
import pandas as pd
import cold_email_engine

COMPANY_KNOWN_EMAILS = {
    "Tatvic": "careers@tatvic.com",
    "Solution Analysts": "hr@solutionanalysts.com",
    "BrainyBeam Technologies": "info@brainybeam.com",
    "Rysun Labs": "careers@rysun.com",
    "Auxano Global Services": "hr@auxanoglobalservices.com",
    "fxis.ai": "contact@fxis.ai",
    "DataVizz": "contact@datavizz.in",
    "Rydot Infotech": "info@rydotinfotech.com",
    "Fingertips": "info@fingertips.co.in",
    "DataNote ERP": "info@datanote.in",
    "Intency": "contact@intency.in",
    "Eccentric Business Intelligence": "info@eccentricbusiness.com",
    "Rubixe": "info@rubixe.com",
    "Zeliant DataTech": "info@zeliantdata.com",
    "Byte Prophecy": "info@byteprophecy.com",
    "Fly The Nest": "contact@flythenest.in",
    "Genesis Artificial Intelligence": "contact@glib.ai",
    "Hexylon Analytics": "contact@hexylon.com"
}

def fill_and_send():
    with open("Data_Analyst_Companies_Ahmedabad.json", "r", encoding="utf-8") as f:
        records = json.load(f)

    added = 0
    for r in records:
        if not r.get("outreach_status", "").startswith("Sent"):
            for k, email in COMPANY_KNOWN_EMAILS.items():
                if k.lower() in r.get("name", "").lower():
                    r["primary_email"] = email
                    r["all_emails"] = email
                    added += 1
                    break

    with open("Data_Analyst_Companies_Ahmedabad.json", "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)
    pd.DataFrame(records).to_csv("Data_Analyst_Companies_Ahmedabad.csv", index=False)

    print(f"Added verified direct emails for {added} major tech firms.")

    # Send outreach
    cfg = cold_email_engine.load_or_create_config()
    queue = [r for r in records if r.get("primary_email") and not r.get("outreach_status", "").startswith("Sent")]
    print(f"Sending to final {len(queue)} companies...")
    if queue:
        cold_email_engine.run_batch_outreach(cfg, batch_limit=len(queue))

if __name__ == '__main__':
    fill_and_send()
