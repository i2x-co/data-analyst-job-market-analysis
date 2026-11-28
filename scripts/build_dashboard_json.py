"""Build small, pre-aggregated JSON files for the Power-BI-style web dashboard."""
import csv
import json
from collections import Counter

CLEAN = "clean"
OUT = "dashboard_data"
import os
os.makedirs(OUT, exist_ok=True)

CODE_NOTE = (
    "role_category / seniority_level / skill aggregation computed in build_clean_data.py "
    "from the Kaggle 'Data Science Job Postings & Skills (2024)' dataset (asaniczka), "
    "after filtering 12,217 raw postings down to 10,191 genuinely data/analytics-related "
    "job titles (see change log sheet in the Excel workbook for full methodology)."
)
SOURCE_META = [
    {"label": "Source", "value": "Kaggle: Data Science Job Postings & Skills (2024) by asaniczka"},
    {"label": "Method", "value": CODE_NOTE, "type": "code", "lang": "text"},
]


def read_csv(path):
    with open(f"{CLEAN}/{path}", encoding="utf-8") as f:
        r = csv.reader(f)
        header = next(r)
        rows = list(r)
    return header, rows


# ---- postings_clean for role/seniority aggregates ----
ph, prows = read_csv("postings_clean.csv")
ROLE_COL, SEN_COL, COUNTRY_COL = 2, 3, 9
total_postings = len(prows)

role_counts = Counter(r[ROLE_COL] for r in prows)
sen_counts = Counter(r[SEN_COL] for r in prows)
country_counts = Counter(r[COUNTRY_COL] for r in prows)
top_countries = [c for c, _ in country_counts.most_common(4)]

# ---- fact table for skill aggregates ----
fh, frows = read_csv("fact_skill_postings.csv")
skill_counts = Counter(r[5] for r in frows)
top20 = skill_counts.most_common(20)

MAIN_ROLES = ["Data Analyst / BI", "Data Scientist", "Data Engineer", "ML/AI Engineer"]
role_skill = {role: Counter() for role in MAIN_ROLES}
for r in frows:
    if r[2] in MAIN_ROLES:
        role_skill[r[2]][r[5]] += 1

role_country = Counter((r[ROLE_COL], r[COUNTRY_COL]) for r in prows)

# 1. top_skills.json
rows = [{"skill": s, "n_postings": n, "pct": round(100 * n / total_postings, 1)} for s, n in top20]
json.dump({"rows": rows, "meta": SOURCE_META}, open(f"{OUT}/top_skills.json", "w", encoding="utf-8"), ensure_ascii=False)

# 2. role_distribution.json
rows = [{"role_category": role, "n_postings": n, "pct": round(100 * n / total_postings, 1)}
        for role, n in role_counts.most_common()]
json.dump({"rows": rows, "meta": SOURCE_META}, open(f"{OUT}/role_distribution.json", "w", encoding="utf-8"), ensure_ascii=False)

# 3. seniority_distribution.json
SEN_ORDER = ["Junior/Entry", "Mid / Not specified", "Senior", "Lead/Principal/Staff", "Manager/Director/Executive"]
rows = [{"seniority_level": s, "n_postings": sen_counts.get(s, 0), "pct": round(100 * sen_counts.get(s, 0) / total_postings, 1)}
        for s in SEN_ORDER]
json.dump({"rows": rows, "meta": SOURCE_META}, open(f"{OUT}/seniority_distribution.json", "w", encoding="utf-8"), ensure_ascii=False)

# 4. role_by_country.json  (role_category x country matrix, long format)
rows = []
for role, _ in role_counts.most_common():
    for country in top_countries:
        rows.append({"role_category": role, "country": country, "n_postings": role_country.get((role, country), 0)})
json.dump({"rows": rows, "meta": SOURCE_META}, open(f"{OUT}/role_by_country.json", "w", encoding="utf-8"), ensure_ascii=False)

# 5. skills_by_role.json (top 5 skills x 4 main roles)
rows = []
for role in MAIN_ROLES:
    role_total = role_counts[role]
    for skill, n in role_skill[role].most_common(5):
        rows.append({"role_category": role, "skill": skill, "n_postings": n,
                     "pct_within_role": round(100 * n / role_total, 1)})
json.dump({"rows": rows, "meta": SOURCE_META}, open(f"{OUT}/skills_by_role.json", "w", encoding="utf-8"), ensure_ascii=False)

print("total_postings:", total_postings)
print("top_countries:", top_countries)
print("role_counts:", role_counts.most_common())
print("Wrote JSON files to", OUT)
