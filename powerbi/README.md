# Power BI

`Hala_Alharthi_Dashboard.pbix` — the real Power BI Desktop file for this project, included here as part of the submission package (not just a screenshot or a description of it).

## Dashboard contents

- Two KPI cards: total job count (10,191) and the US market's share of postings (84.2%).
- An interactive filter (Slicer) by role category (`role_category`) and seniority level (`seniority_level`), linked to every visual.
- A horizontal bar chart of the most in-demand skills, updated to reflect the same consolidation applied to the data elsewhere in the project (e.g. merging Communication with Communication Skills, and Problem Solving with Problemsolving), with "Problem Solving" appearing near the top.
- A donut chart of job distribution by seniority level.
- A bar chart of job count by search country.
- A bar chart of role-category distribution.

## Data source

The file connects to `excel/Hala_Alharthi_Data.xlsx` (the Postings_Clean, Fact_Skill_Postings, and All_Skills_Ranked tabs) via Power Query. To refresh the numbers after any change to the Excel file:

1. Open the file in Power BI Desktop.
2. **Home → Refresh** to reload every query from the current Excel file.
3. Confirm the data source path (Data source settings) points to the version of `excel/Hala_Alharthi_Data.xlsx` you want to use, and change it via **Transform data → Data source settings → Change Source** if needed.

To see the dashboard's contents without opening Power BI, see the real screenshot at `../dashboard/screenshots/powerbi_dashboard.png`, or the interactive web version at `../dashboard/index.html`.
