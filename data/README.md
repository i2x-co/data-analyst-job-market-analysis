# Data

**License:** ODC Attribution License (ODC-By) v1.0 — as officially stated on the dataset's [Kaggle](https://www.kaggle.com/datasets/asaniczka/data-science-job-postings-and-skills) page. Permits using, modifying, and redistributing the data freely, provided the original source is credited (Kaggle — Data Science Job Postings & Skills (2024) by asaniczka).

## `raw/` — Raw data (exactly as downloaded from Kaggle, no changes)

| File | Description |
|---|---|
| `job_postings.csv` | 12,217 raw job postings, 15 original columns (title, company, location, search country/city, search term, date seen, ...) |
| `job_skills.csv` | A table linked by `job_link` containing the skills mentioned in each posting (before any skill-name consolidation) |

## `clean/` — After cleaning and classification (output of `scripts/build_clean_data.py`)

| File | Description |
|---|---|
| `postings_clean.csv` | 10,191 genuinely relevant jobs (after excluding 16.6% unrelated titles), 12 columns, with two derived columns: `role_category` (8 categories) and `seniority_level` (5 levels) |
| `skills_exploded.csv` | Long format: one row per (job × skill), top 40 skills only |
| `fact_skill_postings.csv` | A denormalized flat table ready for Power BI: one row per (job × skill), with `role_category`/`seniority_level`/`search_country` copied into the same row |
| `skill_name_map.csv` | A map of every raw skill variant to its adopted canonical name — three passes: (1) stripping stray characters ("*" marks, curly quotes, trailing periods) then normalizing letter case (7,245 duplicate variants out of 59,266 raw tokens), (2) merging near-duplicate skills sharing a "Skills"/"skill" suffix such as `Communication`/`Communication Skills` (288 groups), and (3) merging spacing variants such as `Problem Solving`/`Problemsolving` and `Power BI`/`PowerBI` (710 groups, without touching symbols like +/# so that, for example, C, C++, and C# are not mixed together) |
| `top_skills_overall.csv` | Ranking of every skill (50,396 unique skills after all consolidation passes, the full long tail) |
| `top_skills_by_role.csv` | The same ranking, broken down by role category |
| `role_by_country.csv` | Job count by (role category × search country) |
| `seniority_dist.csv` | Job distribution by (role category × seniority level) |
| `change_log.csv` | **The full record of every cleaning decision** (17 entries): what was removed, why, and what limitations remain in the data |

## Key limitations documented in `change_log.csv`

- The `job_type` column is heavily skewed (12,188 Onsite vs. only 18 Remote and 11 Hybrid) — not used as a primary analytical axis.
- `first_seen` covers only 6 days (2024-01-12 to 2024-01-17) — not suitable for building a long-term trend metric.
- The skills analysis in the dashboards focuses on only the top 40 skills to keep the dashboard readable, while the full list remains available in `top_skills_overall.csv`.
