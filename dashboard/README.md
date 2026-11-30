# Dashboard

This folder contains two versions of the same analytical dashboard:

## 1. Interactive web dashboard (HTML)

`index.html` + the accompanying JSON files (`top_skills.json`, `role_distribution.json`, `seniority_distribution.json`, `role_by_country.json`, `skills_by_role.json`, `seniority_by_role.json`) — a web dashboard ready to view directly in any browser, with no external dependencies. Shows the same data as the Power BI version, in simple HTML/JS form.

## 2. Power BI Desktop dashboard

The real `.pbix` file is included in this repository at `../powerbi/Hala_Alharthi_Dashboard.pbix` — built on the same `excel/Hala_Alharthi_Data.xlsx` data, and updated after consolidating similar skill names (see `../powerbi/README.md` for details and how to refresh the data connection).

### Screenshot of the real dashboard

`screenshots/powerbi_dashboard.png` — a real screenshot of the dashboard in action, showing: two KPI cards (10,191 total jobs + 84.2% US-market share), role-category and seniority-level filters, the most-in-demand-skills chart (showing "Problem Solving" near the top after consolidating skill names), a seniority-level donut chart, and a role-category-by-country chart.
