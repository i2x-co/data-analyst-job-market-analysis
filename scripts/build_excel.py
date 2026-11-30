"""
Build the final, documented Excel deliverable for the project:
"Global Data Analytics / Data Science Job Market"

Sheets:
  1. Documentation        - project metadata + full change log
  2. Raw Data (Before Cleaning) - raw job_postings.csv, untouched (before/after pair)
  3. Metrics              - indicator tables (Excel formulas) + charts, with
                            pivot-style grand-total rows
  4. Postings_Clean       - cleaned postings, as a real Excel Table with a
                            calculated column + totals row (after cleaning)
  5. Fact_Skill_Postings  - denormalized fact table (job x skill), as a real
                            Excel Table with a totals row, Power-BI-ready
  6. All_Skills_Ranked    - full ranked list of every skill (long tail included)
  7. Skill_Name_Map       - documents which raw skill-text variants were merged
"""
import csv
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo, TableColumn

ROOT = Path(__file__).resolve().parent.parent
CLEAN = str(ROOT / "data" / "clean")
RAW = str(ROOT / "data" / "raw")
OUT_PATH = str(ROOT / "excel" / "Hala_Alharthi_Data.xlsx")

FONT_NAME = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name=FONT_NAME, bold=True, size=16, color="1F4E78")
SUBTITLE_FONT = Font(name=FONT_NAME, bold=True, size=12, color="1F4E78")
NORMAL_FONT = Font(name=FONT_NAME, size=10)
BOLD_FONT = Font(name=FONT_NAME, bold=True, size=10)
NOTE_FONT = Font(name=FONT_NAME, italic=True, size=9, color="555555")
THIN = Side(style="thin", color="CCCCCC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def read_csv(path):
    with open(f"{CLEAN}/{path}", encoding="utf-8") as f:
        r = csv.reader(f)
        header = next(r)
        rows = list(r)
    return header, rows


def read_raw_csv(path):
    with open(f"{RAW}/{path}", encoding="utf-8") as f:
        r = csv.reader(f)
        header = next(r)
        rows = list(r)
    return header, rows


def style_header_row(ws, row_idx, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def autosize(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


wb = Workbook()

# ===========================================================================
# 1. Documentation
# ===========================================================================
ws = wb.active
ws.title = "Documentation"
ws.sheet_view.rightToLeft = False

ws["B2"] = "Project Documentation: Global Data Analytics and Data Science Job Market"
ws["B2"].font = TITLE_FONT

meta = [
    ("Topic", "Global data analytics and data science job market"),
    ("Research question", "Which skills, tools, and job titles are actually most in demand in "
                          "data analytics/data science job postings, and how does this vary by role category, seniority level, and country?"),
    ("Stakeholder", "A training provider (academy / bootcamp) preparing trainees for the data analytics job market"),
    ("Target decision", "Which skills and tools deserve greater weight in the upcoming training curriculum, based on actual demand in the job market"),
    ("Data source", "Kaggle - Data Science Job Postings & Skills (2024) - by asaniczka"),
    ("Source link", "https://www.kaggle.com/datasets/asaniczka/data-science-job-postings-and-skills"),
    ("License/availability", "ODC Attribution License (ODC-By) v1.0 as officially stated on the Kaggle dataset page; "
                        "permits free use, modification, and sharing provided the original source is credited (Kaggle — Data Science "
                        "Job Postings & Skills (2024) by asaniczka)"),
    ("Scope limitations", "The data was collected over a very short window (first_seen between Jan 12-17, 2024, only 6 days) and 84.2% "
                      "of it is US-based postings, so results should not be generalized to the global job market or to long-term trends"),
    ("Raw data size", "12,217 job records x 15 columns (job_postings.csv) + a linked skills table (job_skills.csv)"),
    ("Cleaned data size", "10,191 relevant job records x 12 columns, + a detailed skills table of 61,455 rows (top 40 skills)"),
    ("Before/after cleaning comparison", "The \"Raw Data (Before Cleaning)\" sheet shows the raw data as-is, for direct comparison with the cleaned Postings_Clean sheet"),
    ("Real Excel tables", "Postings_Clean and Fact_Skill_Postings are both real Excel Tables with a calculated column and a totals row at the bottom of each table"),
    ("Grand total in Metrics", "A \"Grand Total\" row was added to the role-category, seniority, and country distribution tables; it was deliberately omitted from the skill-ranking table because skill data is multi-valued (a single job can list several skills), so summing that column would not be a meaningful number"),
    ("File preparation date", "November 29, 2026"),
]

r = 4
for label, value in meta:
    ws.cell(row=r, column=2, value=label).font = BOLD_FONT
    ws.cell(row=r, column=2).alignment = Alignment(horizontal="left", vertical="top")
    vcell = ws.cell(row=r, column=3, value=value)
    vcell.font = NORMAL_FONT
    vcell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 30
    r += 1

r += 1
ws.cell(row=r, column=2, value="Change, Review, and Cleaning Log (Change Log)").font = SUBTITLE_FONT
r += 1
log_header_row = r
headers = ["#", "Area", "Description"]
for i, h in enumerate(headers, start=2):
    ws.cell(row=r, column=i, value=h)
style_header_row(ws, r, 0)
for c in range(2, 5):
    cell = ws.cell(row=r, column=c)
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = BORDER
r += 1

_, log_rows = read_csv("change_log.csv")
for row in log_rows:
    ws.cell(row=r, column=2, value=int(row[0])).alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=3, value=row[1]).alignment = Alignment(horizontal="left", wrap_text=True)
    desc_cell = ws.cell(row=r, column=4, value=row[2])
    desc_cell.alignment = Alignment(horizontal="left", wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
    for c in (2, 3, 4):
        ws.cell(row=r, column=c).font = NORMAL_FONT
        ws.cell(row=r, column=c).border = BORDER
    ws.row_dimensions[r].height = 45
    r += 1

ws.column_dimensions["A"].width = 2
ws.column_dimensions["B"].width = 20
ws.column_dimensions["C"].width = 28
for col in "DEFGH":
    ws.column_dimensions[col].width = 16
ws.freeze_panes = "B4"

# ===========================================================================
# 2. Raw Data (Before Cleaning) (raw data, untouched -- "before" half of the pair)
# ===========================================================================
ws_raw = wb.create_sheet("Raw Data (Before Cleaning)", 1)
ws_raw.sheet_view.rightToLeft = False
raw_header, raw_rows = read_raw_csv("job_postings.csv")
ws_raw.append(raw_header)
style_header_row(ws_raw, 1, len(raw_header))
for row in raw_rows:
    ws_raw.append(row)
ws_raw.freeze_panes = "A2"
autosize(ws_raw, [48, 22, 16, 10, 10, 12, 30, 22, 22, 14, 16, 16, 24, 14, 12])
ws_raw["Q1"] = ("This is the raw data exactly as it came from the source, before any column removal, filtering, or cleaning "
                "(12,217 records x 15 columns). Compare with the Postings_Clean sheet to see the effect of each cleaning step.")
ws_raw["Q1"].font = NOTE_FONT
ws_raw["Q1"].alignment = Alignment(wrap_text=True, horizontal="left")
print("Raw Data (Before Cleaning) rows:", len(raw_rows))

# ===========================================================================
# 3. Postings_Clean -- real Excel Table ("after cleaning"), calculated column
#    + totals row
# ===========================================================================
ws2 = wb.create_sheet("Postings_Clean")
header, rows = read_csv("postings_clean.csv")
CALC_COL_NAME = "Is_US_Market"
full_header = header + [CALC_COL_NAME]
ws2.append(full_header)
style_header_row(ws2, 1, len(full_header))
for row in rows:
    ws2.append(row)
ws2.freeze_panes = "A2"
autosize(ws2, [48, 30, 16, 20, 14, 10, 24, 22, 16, 16, 22, 12, 18])
N_POSTINGS = len(rows)
POSTINGS_LAST_ROW = N_POSTINGS + 1
COUNTRY_LETTER = get_column_letter(header.index("search_country") + 1)  # J
CALC_COL_LETTER = get_column_letter(len(full_header))  # M

# calculated column: plain per-row formula (no structured refs -- keeps the
# workbook recalculable by any spreadsheet engine), flags US-market postings
for r in range(2, POSTINGS_LAST_ROW + 1):
    ws2.cell(row=r, column=len(full_header),
              value=f'=IF({COUNTRY_LETTER}{r}="United States","Yes","No")').font = NORMAL_FONT

# totals row: label in column A, the one meaningful aggregate (count of
# US-market postings) in the calculated column
TOTALS_ROW = POSTINGS_LAST_ROW + 1
ws2.cell(row=TOTALS_ROW, column=1, value="Total").font = BOLD_FONT
ws2.cell(row=TOTALS_ROW, column=len(full_header),
          value=f'=COUNTIF({CALC_COL_LETTER}2:{CALC_COL_LETTER}{POSTINGS_LAST_ROW},"Yes")').font = BOLD_FONT

postings_cols = [TableColumn(id=i + 1, name=h) for i, h in enumerate(full_header)]
postings_cols[0].totalsRowLabel = "Total"
postings_cols[-1].totalsRowFunction = "custom"
postings_table = Table(
    displayName="Postings_Clean_Tbl",
    ref=f"A1:{CALC_COL_LETTER}{TOTALS_ROW}",
    tableColumns=postings_cols,
    totalsRowCount=1,
    tableStyleInfo=TableStyleInfo(name="TableStyleMedium9", showRowStripes=True, showFirstColumn=False, showLastColumn=False, showColumnStripes=False),
)
ws2.add_table(postings_table)
print("Postings_Clean rows:", N_POSTINGS)

# ===========================================================================
# 4. Fact_Skill_Postings -- real Excel Table with a totals row
# ===========================================================================
ws3 = wb.create_sheet("Fact_Skill_Postings")
header3, rows3 = read_csv("fact_skill_postings.csv")
ws3.append(header3)
style_header_row(ws3, 1, len(header3))
for row in rows3:
    ws3.append(row)
ws3.freeze_panes = "A2"
autosize(ws3, [48, 30, 18, 20, 16, 20])
N_FACT = len(rows3)
FACT_LAST_ROW = N_FACT + 1

FACT_TOTALS_ROW = FACT_LAST_ROW + 1
ws3.cell(row=FACT_TOTALS_ROW, column=1, value="Total").font = BOLD_FONT
ws3.cell(row=FACT_TOTALS_ROW, column=len(header3),
          value=f"=SUBTOTAL(103,{get_column_letter(len(header3))}2:{get_column_letter(len(header3))}{FACT_LAST_ROW})").font = BOLD_FONT
fact_cols = [TableColumn(id=i + 1, name=h) for i, h in enumerate(header3)]
fact_cols[0].totalsRowLabel = "Total"
fact_cols[-1].totalsRowFunction = "custom"
fact_table = Table(
    displayName="Fact_Skill_Postings_Tbl",
    ref=f"A1:{get_column_letter(len(header3))}{FACT_TOTALS_ROW}",
    tableColumns=fact_cols,
    totalsRowCount=1,
    tableStyleInfo=TableStyleInfo(name="TableStyleMedium9", showRowStripes=True, showFirstColumn=False, showLastColumn=False, showColumnStripes=False),
)
ws3.add_table(fact_table)
print("Fact_Skill_Postings rows:", N_FACT)

# ===========================================================================
# 5. All_Skills_Ranked (full long tail)
# ===========================================================================
ws4 = wb.create_sheet("All_Skills_Ranked")
header, rows = read_csv("top_skills_overall.csv")
ws4.append(header)
style_header_row(ws4, 1, len(header))
for row in rows:
    ws4.append(row)
ws4.freeze_panes = "A2"
autosize(ws4, [34, 16, 16])
ws4["E1"] = "Note: the complete list of every skill (full long tail included); the Power BI dashboard and Metrics sheet focus on the top 40 only."
ws4["E1"].font = NOTE_FONT

# ===========================================================================
# 6. Skill_Name_Map
# ===========================================================================
ws5 = wb.create_sheet("Skill_Name_Map")
header, rows = read_csv("skill_name_map.csv")
ws5.append(header)
style_header_row(ws5, 1, len(header))
for row in rows:
    ws5.append(row)
ws5.freeze_panes = "A2"
autosize(ws5, [30, 30, 20])
ws5["E1"] = "This table documents which raw skill-text variants were merged together (case normalization) to form each final skill."
ws5["E1"].font = NOTE_FONT

print("All_Skills_Ranked rows:", len(rows) if False else "see above")

# ===========================================================================
# 2. Metrics (Indicators) -- formulas + charts, inserted right after Documentation
# ===========================================================================
from collections import Counter

ph, prows = read_csv("postings_clean.csv")
# postings_clean columns: job_link,job_title,role_category,seniority_level,job_level,
#                         job_type,company,job_location,search_city,search_country,
#                         search_position,first_seen
ROLE_COL, SEN_COL, COUNTRY_COL = 2, 3, 9
role_counts = Counter(r[ROLE_COL] for r in prows)
sen_counts = Counter(r[SEN_COL] for r in prows)
country_counts = Counter(r[COUNTRY_COL] for r in prows)
top_countries = [c for c, _ in country_counts.most_common(4)]

fh, frows = read_csv("fact_skill_postings.csv")
# fact columns: job_link,job_title,role_category,seniority_level,search_country,skill
skill_counts = Counter(r[5] for r in frows)
top20_skills = [s for s, _ in skill_counts.most_common(20)]

MAIN_ROLES = ["Data Analyst / BI", "Data Scientist", "Data Engineer", "ML/AI Engineer"]
role_skill_counts = {role: Counter() for role in MAIN_ROLES}
for r in frows:
    role = r[2]
    if role in MAIN_ROLES:
        role_skill_counts[role][r[5]] += 1
top5_by_role = {role: [s for s, _ in c.most_common(5)] for role, c in role_skill_counts.items()}

wsI = wb.create_sheet("Metrics", 3)
wsI.sheet_view.rightToLeft = False
wsI["B1"] = "Key Metrics - Data Analytics/Data Science Job Market"
wsI["B1"].font = TITLE_FONT

wsI["B3"] = "Total relevant jobs (after filtering)"
wsI["B3"].font = BOLD_FONT
wsI["D3"] = f"=COUNTA(Postings_Clean!A2:A{POSTINGS_LAST_ROW})"
wsI["B4"] = "Total rows in the skills table (top 40 skills)"
wsI["B4"].font = BOLD_FONT
wsI["D4"] = f"=COUNTA(Fact_Skill_Postings!A2:A{FACT_LAST_ROW})"
for cell in ("D3", "D4"):
    wsI[cell].font = NORMAL_FONT
    wsI[cell].alignment = Alignment(horizontal="center")

r = 6
wsI.cell(row=r, column=2, value="Top 20 Most In-Demand Skills in Job Postings").font = SUBTITLE_FONT
r += 1
SKILLS_HDR_ROW = r
for i, h in enumerate(["Skill", "Job Count", "% of total jobs"], start=2):
    wsI.cell(row=r, column=i, value=h)
style_header_row(wsI, r, 0)
for c in (2, 3, 4):
    wsI.cell(row=r, column=c).font = HEADER_FONT
    wsI.cell(row=r, column=c).fill = HEADER_FILL
    wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center")
r += 1
SKILLS_FIRST_DATA_ROW = r
for skill in top20_skills:
    wsI.cell(row=r, column=2, value=skill).font = NORMAL_FONT
    wsI.cell(row=r, column=3, value=f"=COUNTIF(Fact_Skill_Postings!$F$2:$F${FACT_LAST_ROW},B{r})").font = NORMAL_FONT
    wsI.cell(row=r, column=4, value=f"=C{r}/$D$3").font = NORMAL_FONT
    wsI.cell(row=r, column=4).number_format = "0.0%"
    for c in (2, 3, 4):
        wsI.cell(row=r, column=c).border = BORDER
        wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c > 2 else "left")
    r += 1
SKILLS_LAST_DATA_ROW = r - 1
wsI.cell(row=r, column=2,
          value="Note: there is no \"Grand Total\" for this table because each job may list several skills together "
                "(multi-valued data), so summing the column would not be a meaningful number.").font = NOTE_FONT
wsI.cell(row=r, column=2).alignment = Alignment(horizontal="left", wrap_text=True)
wsI.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
r += 1

r += 1
wsI.cell(row=r, column=2, value="Role Category Distribution (role_category)").font = SUBTITLE_FONT
r += 1
for i, h in enumerate(["Role Category", "Job Count", "%"], start=2):
    wsI.cell(row=r, column=i, value=h)
for c in (2, 3, 4):
    wsI.cell(row=r, column=c).font = HEADER_FONT
    wsI.cell(row=r, column=c).fill = HEADER_FILL
    wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center")
r += 1
ROLE_FIRST_DATA_ROW = r
for role, _ in role_counts.most_common():
    wsI.cell(row=r, column=2, value=role).font = NORMAL_FONT
    wsI.cell(row=r, column=3, value=f"=COUNTIF(Postings_Clean!$C$2:$C${POSTINGS_LAST_ROW},B{r})").font = NORMAL_FONT
    wsI.cell(row=r, column=4, value=f"=C{r}/$D$3").font = NORMAL_FONT
    wsI.cell(row=r, column=4).number_format = "0.0%"
    for c in (2, 3, 4):
        wsI.cell(row=r, column=c).border = BORDER
        wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c > 2 else "left")
    r += 1
ROLE_LAST_DATA_ROW = r - 1
wsI.cell(row=r, column=2, value="Grand Total").font = BOLD_FONT
wsI.cell(row=r, column=3, value=f"=SUM(C{ROLE_FIRST_DATA_ROW}:C{ROLE_LAST_DATA_ROW})").font = BOLD_FONT
wsI.cell(row=r, column=4, value=f"=SUM(D{ROLE_FIRST_DATA_ROW}:D{ROLE_LAST_DATA_ROW})").font = BOLD_FONT
wsI.cell(row=r, column=4).number_format = "0.0%"
for c in (2, 3, 4):
    wsI.cell(row=r, column=c).border = BORDER
    wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c > 2 else "left")
r += 1

r += 1
wsI.cell(row=r, column=2, value="Seniority Level Distribution (seniority_level)").font = SUBTITLE_FONT
r += 1
for i, h in enumerate(["Level", "Job Count", "%"], start=2):
    wsI.cell(row=r, column=i, value=h)
for c in (2, 3, 4):
    wsI.cell(row=r, column=c).font = HEADER_FONT
    wsI.cell(row=r, column=c).fill = HEADER_FILL
    wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center")
r += 1
SEN_FIRST_DATA_ROW = r
for sen, _ in sen_counts.most_common():
    wsI.cell(row=r, column=2, value=sen).font = NORMAL_FONT
    wsI.cell(row=r, column=3, value=f"=COUNTIF(Postings_Clean!$D$2:$D${POSTINGS_LAST_ROW},B{r})").font = NORMAL_FONT
    wsI.cell(row=r, column=4, value=f"=C{r}/$D$3").font = NORMAL_FONT
    wsI.cell(row=r, column=4).number_format = "0.0%"
    for c in (2, 3, 4):
        wsI.cell(row=r, column=c).border = BORDER
        wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c > 2 else "left")
    r += 1
SEN_LAST_DATA_ROW = r - 1
wsI.cell(row=r, column=2, value="Grand Total").font = BOLD_FONT
wsI.cell(row=r, column=3, value=f"=SUM(C{SEN_FIRST_DATA_ROW}:C{SEN_LAST_DATA_ROW})").font = BOLD_FONT
wsI.cell(row=r, column=4, value=f"=SUM(D{SEN_FIRST_DATA_ROW}:D{SEN_LAST_DATA_ROW})").font = BOLD_FONT
wsI.cell(row=r, column=4).number_format = "0.0%"
for c in (2, 3, 4):
    wsI.cell(row=r, column=c).border = BORDER
    wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c > 2 else "left")
r += 1

r += 1
wsI.cell(row=r, column=2, value="Role Categories by Country (Top 4 Countries)").font = SUBTITLE_FONT
r += 1
for i, h in enumerate(["Role Category"] + top_countries, start=2):
    wsI.cell(row=r, column=i, value=h)
for c in range(2, 3 + len(top_countries)):
    wsI.cell(row=r, column=c).font = HEADER_FONT
    wsI.cell(row=r, column=c).fill = HEADER_FILL
    wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center")
r += 1
COUNTRY_FIRST_DATA_ROW = r
for role, _ in role_counts.most_common():
    wsI.cell(row=r, column=2, value=role).font = NORMAL_FONT
    wsI.cell(row=r, column=2).border = BORDER
    for j, country in enumerate(top_countries, start=3):
        f = (f"=COUNTIFS(Postings_Clean!$C$2:$C${POSTINGS_LAST_ROW},$B{r},"
             f"Postings_Clean!$J$2:$J${POSTINGS_LAST_ROW},{get_column_letter(j)}${COUNTRY_FIRST_DATA_ROW-1})")
        wsI.cell(row=r, column=j, value=f).font = NORMAL_FONT
        wsI.cell(row=r, column=j).border = BORDER
        wsI.cell(row=r, column=j).alignment = Alignment(horizontal="center")
    r += 1
COUNTRY_LAST_DATA_ROW = r - 1
wsI.cell(row=r, column=2, value="Grand Total").font = BOLD_FONT
wsI.cell(row=r, column=2).border = BORDER
for j, country in enumerate(top_countries, start=3):
    col_letter = get_column_letter(j)
    wsI.cell(row=r, column=j, value=f"=SUM({col_letter}{COUNTRY_FIRST_DATA_ROW}:{col_letter}{COUNTRY_LAST_DATA_ROW})").font = BOLD_FONT
    wsI.cell(row=r, column=j).border = BORDER
    wsI.cell(row=r, column=j).alignment = Alignment(horizontal="center")
r += 1

r += 1
wsI.cell(row=r, column=2, value="Top 5 Skills per Main Role Category").font = SUBTITLE_FONT
r += 1
for i, h in enumerate(["Skill", "Job Count", "Role Category"], start=2):
    wsI.cell(row=r, column=i, value=h)
for c in (2, 3, 4):
    wsI.cell(row=r, column=c).font = HEADER_FONT
    wsI.cell(row=r, column=c).fill = HEADER_FILL
    wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center")
r += 1
for role in MAIN_ROLES:
    for skill in top5_by_role[role]:
        wsI.cell(row=r, column=2, value=skill).font = NORMAL_FONT
        f = (f'=COUNTIFS(Fact_Skill_Postings!$F$2:$F${FACT_LAST_ROW},B{r},'
             f'Fact_Skill_Postings!$C$2:$C${FACT_LAST_ROW},D{r})')
        wsI.cell(row=r, column=3, value=f).font = NORMAL_FONT
        wsI.cell(row=r, column=4, value=role).font = NORMAL_FONT
        for c in (2, 3, 4):
            wsI.cell(row=r, column=c).border = BORDER
            wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c == 3 else "left")
        r += 1

wsI.column_dimensions["A"].width = 2
wsI.column_dimensions["B"].width = 30
for col in "CDEFGH":
    wsI.column_dimensions[col].width = 16
wsI.freeze_panes = "B6"

# ---- Charts ----
chart1 = BarChart()
chart1.type = "bar"
chart1.style = 10
chart1.title = "Top 20 Most In-Demand Skills"
chart1.y_axis.title = "Skill"
chart1.x_axis.title = "Job Count"
chart1.roundedCorners = False
data = Reference(wsI, min_col=3, min_row=SKILLS_HDR_ROW, max_row=SKILLS_LAST_DATA_ROW)
cats = Reference(wsI, min_col=2, min_row=SKILLS_FIRST_DATA_ROW, max_row=SKILLS_LAST_DATA_ROW)
chart1.add_data(data, titles_from_data=True)
chart1.set_categories(cats)
chart1.legend = None
chart1.x_axis.delete = False
chart1.y_axis.delete = False
chart1.height = 14
chart1.width = 20
wsI.add_chart(chart1, f"F{SKILLS_HDR_ROW}")

chart2 = PieChart()
chart2.title = "Role Category Distribution"
chart2.roundedCorners = False
data2 = Reference(wsI, min_col=3, min_row=ROLE_FIRST_DATA_ROW - 1, max_row=ROLE_LAST_DATA_ROW)
cats2 = Reference(wsI, min_col=2, min_row=ROLE_FIRST_DATA_ROW, max_row=ROLE_LAST_DATA_ROW)
chart2.add_data(data2, titles_from_data=True)
chart2.set_categories(cats2)
chart2.legend.overlay = False
chart2.height = 10
chart2.width = 14
wsI.add_chart(chart2, f"F{ROLE_FIRST_DATA_ROW}")

chart3 = BarChart()
chart3.type = "col"
chart3.grouping = "clustered"
chart3.style = 12
chart3.title = "Role Categories by Country"
chart3.y_axis.title = "Job Count"
chart3.roundedCorners = False
data3 = Reference(wsI, min_col=3, max_col=2 + len(top_countries),
                   min_row=COUNTRY_FIRST_DATA_ROW - 1, max_row=COUNTRY_LAST_DATA_ROW)
cats3 = Reference(wsI, min_col=2, min_row=COUNTRY_FIRST_DATA_ROW, max_row=COUNTRY_LAST_DATA_ROW)
chart3.add_data(data3, titles_from_data=True)
chart3.set_categories(cats3)
chart3.legend.overlay = False
chart3.x_axis.delete = False
chart3.y_axis.delete = False
chart3.height = 10
chart3.width = 20
wsI.add_chart(chart3, f"F{COUNTRY_FIRST_DATA_ROW + 18}")

wb.save(OUT_PATH)
print("Saved full workbook (with indicators + charts) to", OUT_PATH)
print("SKILLS rows:", SKILLS_FIRST_DATA_ROW, "-", SKILLS_LAST_DATA_ROW)
print("ROLE rows:", ROLE_FIRST_DATA_ROW, "-", ROLE_LAST_DATA_ROW)
print("SEN rows:", SEN_FIRST_DATA_ROW, "-", SEN_LAST_DATA_ROW)
print("COUNTRY rows:", COUNTRY_FIRST_DATA_ROW, "-", COUNTRY_LAST_DATA_ROW)
print("top_countries:", top_countries)
