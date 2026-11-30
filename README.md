# Data Analyst / Data Science Job Market — Capstone Project

**By: Hala Al-Harithi** · Data Analytics Bootcamp · November 2026

---

## 📌 Overview

This project is the **capstone** for a data-analytics bootcamp. It analyzes the global data-analyst / data-science job market to answer a single analytical question:

> **Which skills, tools, and job titles are actually most in demand in data-analyst / data-science job postings, and how does that vary by role category, seniority level, and country?**

**Assumed stakeholder:** a training provider (academy / bootcamp) preparing trainees for the job market.
**Target decision:** which skills and tools deserve more weight in the next curriculum, based on actual market demand (not personal impression).

**Tech stack:** this is not a Python-only project — Python powers the data-cleaning/ETL pipeline, while the interactive dashboard and the presentation slides are built directly in HTML/CSS/JS; the final deliverables also include a real Excel workbook and a real Power BI Desktop (.pbix) file.

---

## 🗂️ Data Source

| | |
|---|---|
| **Source** | Kaggle — *Data Science Job Postings & Skills (2024)* by **asaniczka** |
| **Link** | https://www.kaggle.com/datasets/asaniczka/data-science-job-postings-and-skills |
| **License** | **ODC Attribution License (ODC-By) v1.0** — as officially stated on the dataset's Kaggle page. Permits using, modifying, and redistributing the data freely, provided the original source is credited (Kaggle — Data Science Job Postings & Skills (2024) by asaniczka; data originally collected from public LinkedIn postings) |
| **Raw size** | 12,217 job records × 15 columns (`job_postings.csv`) + a linked skills table (`job_skills.csv`) |
| **Size after cleaning** | 10,191 job records genuinely relevant to data analysis/science × 12 columns (2,026 records / 16.6% excluded for unrelated titles — e.g. nurses and lab technicians — that surfaced in the automated crawl) |

The full record of every cleaning decision (why each thing was removed or changed) is documented in `data/clean/change_log.csv` and in the **"Documentation"** sheet inside the Excel file.

> ⚠️ **Scope limitations:** the data covers an entirely short time window (`first_seen` between Jan 12–17, 2024 — just 6 days), and **84.2%** of it is US-based postings (see the country table below). So this project's results reflect a snapshot of the US job market during that specific window, and **should not be generalized to the global job market** or to long-term trends.

---

## 🔑 Headline Insights

**Most in-demand skills** (out of 10,191 postings, after merging near-duplicate and similar variants of each skill, e.g. `Communication`/`Communication Skills` and `Problem Solving`/`Problemsolving` into one skill each):
`Python` 44.9% · `SQL` 43.6% · `Communication` 34.4% · `Data Analysis` 30.3% · `Machine Learning` 24.9% · `Problem Solving` 23.8% · `Data Visualization` 22.0% · `Data Engineering` 16.2%

**Role categories:** Other Data Role 23.8% · Data Analyst/BI 21.0% · Data Engineer 18.8% · ML/AI Engineer 9.8% · Data Scientist 9.7% · Manager/Director 9.4%

**Seniority level requested:** Mid/Not specified 44.6% · Senior 27.1% · Manager/Director 14.4% · Lead/Principal/Staff 12.8% · Junior/Entry only 1.1% — meaning the job market overwhelmingly wants mid-level experience and above.

**Countries:** United States 84.2% · United Kingdom 8.1% · Canada 5.2% · Australia 2.6%.

---

## 📁 Repository Structure

```
data-analyst-job-market-analysis/
├── data/
│   ├── raw/              Raw data exactly as downloaded from Kaggle (no changes)
│   └── clean/            Cleaned data + metric tables + the full change log
├── scripts/               Python code that produced every file in data/clean, the Excel file, and the web dashboard
├── excel/                 Final deliverable: Hala_Alharthi_Data.xlsx (7 sheets, real Excel Tables, totals rows, charts)
├── dashboard/             Full source of the interactive dashboard (HTML) + a Power BI dashboard screenshot
├── presentation/          The presentation (13 slides, including a license & scope-limitation slide) + the final PDF for submission
└── powerbi/               The real Power BI Desktop file: Hala_Alharthi_Dashboard.pbix
```

See the `README.md` inside each folder for further detail.

---

## 🛠️ Methodology

1. **Cleaning & classification** — `scripts/build_clean_data.py`: load the raw data, drop technical metadata columns, handle blank values, clean text, **exclude job titles that aren't actually relevant** (16.6% of the data), build two derived fields (`role_category`, `seniority_level`), then consolidate skill names in three successive passes: (a) strip stray characters ("*" marks, curly quotes, trailing periods) and normalize letter case — affecting 7,245 of 59,266 raw skill tokens; (b) **merge near-duplicate skills** that share a "Skills"/"skill" suffix but mean the same thing, e.g. `Communication`/`Communication Skills` (288 groups); (c) **merge spacing variants** such as `Problem Solving`/`Problemsolving` and `Power BI`/`PowerBI` (710 groups, without touching symbols like +/# so that genuinely distinct skills such as C, C++, and C# stay separate) — bringing the final count to 50,396 unique skills.
2. **Excel file** — `scripts/build_excel.py`: 7 sheets — documentation, pre-cleaning data, metrics (with charts and totals rows), Postings_Clean and Fact_Skill_Postings as real Excel Tables with a totals row, and a complete list of every skill.
3. **Dashboard** — an interactive web version (`dashboard/index.html`) and a real Power BI Desktop file (`powerbi/Hala_Alharthi_Dashboard.pbix`, screenshot in `dashboard/screenshots/`), covering the same metrics: most in-demand skills, breakdown by role category, country, and seniority level.
4. **Presentation** — 13 slides (`presentation/slides/`) summarizing the research question, methodology (including a dedicated license & scope-limitation slide), the key findings, and the final curriculum recommendation.

Every cleaning or exclusion decision is documented in detail in `data/clean/change_log.csv` (17 entries) — including known limitations in the data (such as the strong `job_type` bias toward Onsite, and the narrow `first_seen` time window that rules out building a long-term trend metric).

---

## ▶️ How do I run the scripts myself?

```bash
cd scripts
python3 build_clean_data.py       # produces data/clean/*.csv
python3 build_excel.py            # produces excel/*.xlsx
python3 build_dashboard_json.py   # produces dashboard/*.json
python3 build_seniority_by_role.py
```

Requires: Python 3 + `openpyxl` only (no other external libraries).

---

## Deliverables

- `excel/Hala_Alharthi_Data.xlsx` — 7-sheet documented workbook (real Excel Tables, totals rows, charts, full change log)
- `dashboard/` — interactive HTML dashboard + a real Power BI Desktop dashboard (`powerbi/Hala_Alharthi_Dashboard.pbix`, screenshot included)
- `presentation/` — source of the 13-slide presentation (including a dedicated license/scope-limitation slide) plus the final PDF
- `scripts/` — the Python ETL that produced every output from the raw CSVs, fully reproducible

**Headline findings:** Python (44.9%) and SQL (43.6%) are the two most-requested skills. After consolidating near-duplicate and near-identical skill labels that mean the same thing (e.g. merging `Communication`/`Communication Skills` into one skill, and `Problem Solving`/`Problemsolving`/`Problem Solving Skills` into another — without touching symbols like `+`/`#`, so `C`, `C++`, and `C#` stay distinct), two "soft" skills turn out to outrank most technical tools: "Communication" ranks **#3 overall at 34.4%** and "Problem Solving" ranks **#6 at 23.8%** — both ahead of Data Visualization (22.0%) and Data Engineering (16.2%). 84.2% of postings are US-based. Only 1.1% of postings target junior/entry-level candidates — the market overwhelmingly wants mid-level and above.
