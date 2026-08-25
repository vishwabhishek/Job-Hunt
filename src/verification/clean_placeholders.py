import json
import pandas as pd
import openpyxl

def cleanup_placeholders():
    with open("Data_Analyst_Companies_Ahmedabad.json", "r", encoding="utf-8") as f:
        records = json.load(f)

    placeholder_patterns = ['john@doe.com', 'doe.com', 'example.com', 'user@domain.com']
    
    cleaned_count = 0
    for r in records:
        if any(p in r.get('primary_email', '').lower() for p in placeholder_patterns):
            r['primary_email'] = ''
            r['all_emails'] = ''
            cleaned_count += 1

    with open("Data_Analyst_Companies_Ahmedabad.json", "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)

    pd.DataFrame(records).to_csv("Data_Analyst_Companies_Ahmedabad.csv", index=False)
    print(f"Cleaned {cleaned_count} placeholder emails.")

if __name__ == '__main__':
    cleanup_placeholders()
