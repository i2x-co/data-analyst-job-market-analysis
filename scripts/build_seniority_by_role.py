"""Add a role_category x seniority_level crosstab dataset so the dashboard's
role filter can drive the seniority chart too (not just skills)."""
import csv
import json

CLEAN = "clean"
OUT = "dashboard_data"

MAIN_ROLES = ["Data Analyst / BI", "Data Scientist", "Data Engineer", "ML/AI Engineer"]
SEN_ORDER = ["Junior/Entry", "Mid / Not specified", "Senior", "Lead/Principal/Staff", "Manager/Director/Executive"]

CODE_NOTE = (
    "role_category x seniority_level crosstab computed in build_clean_data.py "
    "from the Kaggle 'Data Science Job Postings & Skills (2024)' dataset (asaniczka), "
    "after filtering 12,217 raw postings down to 10,191 genuinely data/analytics-related "
    "job titles (see change log sheet in the Excel workbook for full methodology)."
)
SOURCE_META = [
    {"label": "Source", "value": "Kaggle: Data Science Job Postings & Skills (2024) by asaniczka"},
    {"label": "Method", "value": CODE_NOTE, "type": "code", "lang": "text"},
]

with open(f"{CLEAN}/seniority_dist.csv", encoding="utf-8") as f:
    r = csv.DictReader(f)
    rows_in = list(r)

role_total = {role: 0 for role in MAIN_ROLES}
for row in rows_in:
    if row["role_category"] in MAIN_ROLES:
        role_total[row["role_category"]] += int(row["n_postings"])

rows = []
for role in MAIN_ROLES:
    for sen in SEN_ORDER:
        n = 0
        for row in rows_in:
            if row["role_category"] == role and row["seniority_level"] == sen:
                n = int(row["n_postings"])
                break
        pct = round(100 * n / role_total[role], 1) if role_total[role] else 0
        rows.append({"role_category": role, "seniority_level": sen, "n_postings": n, "pct_within_role": pct})

json.dump({"rows": rows, "meta": SOURCE_META}, open(f"{OUT}/seniority_by_role.json", "w", encoding="utf-8"), ensure_ascii=False)
print("role totals:", role_total)
print("wrote", len(rows), "rows to seniority_by_role.json")
