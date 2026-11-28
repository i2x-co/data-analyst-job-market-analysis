"""
Build the final, documented Excel deliverable for the project:
"سوق وظائف تحليل البيانات/علم البيانات عالمياً"

Sheets:
  1. التوثيق              - project metadata + full change log
  2. بيانات قبل التنظيف    - raw job_postings.csv, untouched (before/after pair)
  3. المؤشرات             - indicator tables (Excel formulas) + charts, with
                            pivot-style grand-total rows
  4. Postings_Clean       - cleaned postings, as a real Excel Table with a
                            calculated column + totals row (after cleaning)
  5. Fact_Skill_Postings  - denormalized fact table (job x skill), as a real
                            Excel Table with a totals row, Power-BI-ready
  6. All_Skills_Ranked    - full ranked list of every skill (long tail included)
  7. Skill_Name_Map       - documents which raw skill-text variants were merged
"""
import csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo, TableColumn

CLEAN = "clean"
RAW = "raw/job_postings"
OUT_PATH = "output/Data_Jobs_Market_Project.xlsx"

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
# 1. التوثيق (Documentation)
# ===========================================================================
ws = wb.active
ws.title = "التوثيق"
ws.sheet_view.rightToLeft = True

ws["B2"] = "توثيق المشروع: سوق وظائف تحليل البيانات وعلم البيانات عالميًا"
ws["B2"].font = TITLE_FONT

meta = [
    ("الموضوع", "سوق وظائف تحليل البيانات وعلم البيانات عالميًا"),
    ("السؤال التحليلي", "ما المهارات والأدوات والمسميات الوظيفية الأكثر طلبًا فعليًا في إعلانات وظائف "
                          "تحليل/علم البيانات، وكيف يختلف ذلك حسب الفئة الوظيفية ومستوى الخبرة والدولة؟"),
    ("الجهة المستفيدة", "جهة تدريبية (أكاديمية / معسكر تدريبي) تُعِدّ متدربين لسوق العمل في تحليل البيانات"),
    ("القرار المستهدف", "أي المهارات والأدوات تستحق وزناً أكبر في المنهج التدريبي القادم، بناءً على الطلب الفعلي في سوق العمل"),
    ("مصدر البيانات", "Kaggle - Data Science Job Postings & Skills (2024) - by asaniczka"),
    ("رابط المصدر", "https://www.kaggle.com/datasets/asaniczka/data-science-job-postings-and-skills"),
    ("الترخيص/الإتاحة", "بيانات عامة منشورة على Kaggle لإعلانات وظائف عامة (لا تحتوي بيانات شخصية حساسة عن أفراد)"),
    ("حجم البيانات الخام", "12,217 سجل وظيفة × 15 عمود (job_postings.csv) + جدول مهارات مرتبط (job_skills.csv)"),
    ("حجم البيانات بعد التنظيف", "10,191 سجل وظيفة ذو صلة × 12 عمود، + جدول مهارات مفصّل 58,719 صف (أعلى 40 مهارة)"),
    ("مقارنة قبل/بعد التنظيف", "ورقة \"بيانات قبل التنظيف\" تعرض البيانات الخام كما هي، لمقارنتها مباشرة بورقة Postings_Clean بعد التنظيف"),
    ("جداول Excel الحقيقية", "Postings_Clean وFact_Skill_Postings جدولا Excel حقيقيان (Table) بعمود محسوب وصف إجمالي (Totals Row) في أسفل كل جدول"),
    ("الإجمالي الكلي في المؤشرات", "أُضيف صف \"الإجمالي الكلي\" لجداول توزيع المسمى الوظيفي والخبرة والدولة؛ وتم تجاوزه عمدًا في جدول ترتيب المهارات لأن بيانات المهارات متعددة القيم (وظيفة واحدة قد تضم عدة مهارات) فلا يمثل مجموعها رقمًا ذا معنى"),
    ("تاريخ إعداد الملف", "27 نوفمبر 2026"),
]

r = 4
for label, value in meta:
    ws.cell(row=r, column=2, value=label).font = BOLD_FONT
    ws.cell(row=r, column=2).alignment = Alignment(horizontal="right", vertical="top")
    vcell = ws.cell(row=r, column=3, value=value)
    vcell.font = NORMAL_FONT
    vcell.alignment = Alignment(horizontal="right", vertical="top", wrap_text=True)
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    ws.row_dimensions[r].height = 30
    r += 1

r += 1
ws.cell(row=r, column=2, value="سجل التعديلات والفحص والتنظيف (Change Log)").font = SUBTITLE_FONT
r += 1
log_header_row = r
headers = ["#", "المجال", "الوصف"]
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
    ws.cell(row=r, column=3, value=row[1]).alignment = Alignment(horizontal="right", wrap_text=True)
    desc_cell = ws.cell(row=r, column=4, value=row[2])
    desc_cell.alignment = Alignment(horizontal="right", wrap_text=True, vertical="top")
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
# 2. بيانات قبل التنظيف (raw data, untouched -- "before" half of the pair)
# ===========================================================================
ws_raw = wb.create_sheet("بيانات قبل التنظيف", 1)
ws_raw.sheet_view.rightToLeft = True
raw_header, raw_rows = read_raw_csv("job_postings.csv")
ws_raw.append(raw_header)
style_header_row(ws_raw, 1, len(raw_header))
for row in raw_rows:
    ws_raw.append(row)
ws_raw.freeze_panes = "A2"
autosize(ws_raw, [48, 22, 16, 10, 10, 12, 30, 22, 22, 14, 16, 16, 24, 14, 12])
ws_raw["Q1"] = ("هذه هي البيانات الخام كما وردت من المصدر، قبل أي حذف أعمدة أو تصفية أو تنظيف "
                "(12,217 سجلًا × 15 عمودًا). قارن بورقة Postings_Clean لرؤية أثر كل خطوة تنظيف.")
ws_raw["Q1"].font = NOTE_FONT
ws_raw["Q1"].alignment = Alignment(wrap_text=True, horizontal="right")
print("بيانات قبل التنظيف rows:", len(raw_rows))

# ===========================================================================
# 3. Postings_Clean -- real Excel Table ("after cleaning"), calculated column
#    + totals row
# ===========================================================================
ws2 = wb.create_sheet("Postings_Clean")
header, rows = read_csv("postings_clean.csv")
CALC_COL_NAME = "ضمن_السوق_الأمريكي"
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
              value=f'=IF({COUNTRY_LETTER}{r}="United States","نعم","لا")').font = NORMAL_FONT

# totals row: label in column A, the one meaningful aggregate (count of
# US-market postings) in the calculated column
TOTALS_ROW = POSTINGS_LAST_ROW + 1
ws2.cell(row=TOTALS_ROW, column=1, value="الإجمالي").font = BOLD_FONT
ws2.cell(row=TOTALS_ROW, column=len(full_header),
          value=f'=COUNTIF({CALC_COL_LETTER}2:{CALC_COL_LETTER}{POSTINGS_LAST_ROW},"نعم")').font = BOLD_FONT

postings_cols = [TableColumn(id=i + 1, name=h) for i, h in enumerate(full_header)]
postings_cols[0].totalsRowLabel = "الإجمالي"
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
ws3.cell(row=FACT_TOTALS_ROW, column=1, value="الإجمالي").font = BOLD_FONT
ws3.cell(row=FACT_TOTALS_ROW, column=len(header3),
          value=f"=SUBTOTAL(103,{get_column_letter(len(header3))}2:{get_column_letter(len(header3))}{FACT_LAST_ROW})").font = BOLD_FONT
fact_cols = [TableColumn(id=i + 1, name=h) for i, h in enumerate(header3)]
fact_cols[0].totalsRowLabel = "الإجمالي"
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
ws4["E1"] = "ملاحظة: القائمة الكاملة لكل المهارات (long tail شامل)؛ لوحة Power BI والمؤشرات تركز على أعلى 40 فقط."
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
ws5["E1"] = "يوثّق هذا الجدول الصيغ النصية الخام التي تم دمجها مع بعضها (توحيد حالة الأحرف) لتكوين كل مهارة نهائية."
ws5["E1"].font = NOTE_FONT

print("All_Skills_Ranked rows:", len(rows) if False else "see above")

# ===========================================================================
# 2. المؤشرات (Indicators) -- formulas + charts, inserted right after التوثيق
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

wsI = wb.create_sheet("المؤشرات", 3)
wsI.sheet_view.rightToLeft = True
wsI["B1"] = "المؤشرات الرئيسية - سوق وظائف تحليل/علم البيانات"
wsI["B1"].font = TITLE_FONT

wsI["B3"] = "إجمالي الوظائف ذات الصلة (بعد الفلترة)"
wsI["B3"].font = BOLD_FONT
wsI["D3"] = f"=COUNTA(Postings_Clean!A2:A{POSTINGS_LAST_ROW})"
wsI["B4"] = "إجمالي صفوف جدول المهارات (أعلى 40 مهارة)"
wsI["B4"].font = BOLD_FONT
wsI["D4"] = f"=COUNTA(Fact_Skill_Postings!A2:A{FACT_LAST_ROW})"
for cell in ("D3", "D4"):
    wsI[cell].font = NORMAL_FONT
    wsI[cell].alignment = Alignment(horizontal="center")

r = 6
wsI.cell(row=r, column=2, value="أعلى 20 مهارة طلبًا في إعلانات الوظائف").font = SUBTITLE_FONT
r += 1
SKILLS_HDR_ROW = r
for i, h in enumerate(["المهارة", "عدد الوظائف", "% من إجمالي الوظائف"], start=2):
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
        wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c > 2 else "right")
    r += 1
SKILLS_LAST_DATA_ROW = r - 1
wsI.cell(row=r, column=2,
          value="ملاحظة: لا يوجد \"إجمالي كلي\" لهذا الجدول لأن كل وظيفة قد تذكر عدة مهارات معًا "
                "(بيانات متعددة القيم)، فجمع الأعمدة لا يمثل عددًا ذا معنى.").font = NOTE_FONT
wsI.cell(row=r, column=2).alignment = Alignment(horizontal="right", wrap_text=True)
wsI.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
r += 1

r += 1
wsI.cell(row=r, column=2, value="توزيع الفئات الوظيفية (role_category)").font = SUBTITLE_FONT
r += 1
for i, h in enumerate(["الفئة الوظيفية", "عدد الوظائف", "%"], start=2):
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
        wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c > 2 else "right")
    r += 1
ROLE_LAST_DATA_ROW = r - 1
wsI.cell(row=r, column=2, value="الإجمالي الكلي").font = BOLD_FONT
wsI.cell(row=r, column=3, value=f"=SUM(C{ROLE_FIRST_DATA_ROW}:C{ROLE_LAST_DATA_ROW})").font = BOLD_FONT
wsI.cell(row=r, column=4, value=f"=SUM(D{ROLE_FIRST_DATA_ROW}:D{ROLE_LAST_DATA_ROW})").font = BOLD_FONT
wsI.cell(row=r, column=4).number_format = "0.0%"
for c in (2, 3, 4):
    wsI.cell(row=r, column=c).border = BORDER
    wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c > 2 else "right")
r += 1

r += 1
wsI.cell(row=r, column=2, value="توزيع مستوى الخبرة (seniority_level)").font = SUBTITLE_FONT
r += 1
for i, h in enumerate(["المستوى", "عدد الوظائف", "%"], start=2):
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
        wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c > 2 else "right")
    r += 1
SEN_LAST_DATA_ROW = r - 1
wsI.cell(row=r, column=2, value="الإجمالي الكلي").font = BOLD_FONT
wsI.cell(row=r, column=3, value=f"=SUM(C{SEN_FIRST_DATA_ROW}:C{SEN_LAST_DATA_ROW})").font = BOLD_FONT
wsI.cell(row=r, column=4, value=f"=SUM(D{SEN_FIRST_DATA_ROW}:D{SEN_LAST_DATA_ROW})").font = BOLD_FONT
wsI.cell(row=r, column=4).number_format = "0.0%"
for c in (2, 3, 4):
    wsI.cell(row=r, column=c).border = BORDER
    wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c > 2 else "right")
r += 1

r += 1
wsI.cell(row=r, column=2, value="الفئات الوظيفية حسب الدولة (أعلى 4 دول)").font = SUBTITLE_FONT
r += 1
for i, h in enumerate(["الفئة الوظيفية"] + top_countries, start=2):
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
wsI.cell(row=r, column=2, value="الإجمالي الكلي").font = BOLD_FONT
wsI.cell(row=r, column=2).border = BORDER
for j, country in enumerate(top_countries, start=3):
    col_letter = get_column_letter(j)
    wsI.cell(row=r, column=j, value=f"=SUM({col_letter}{COUNTRY_FIRST_DATA_ROW}:{col_letter}{COUNTRY_LAST_DATA_ROW})").font = BOLD_FONT
    wsI.cell(row=r, column=j).border = BORDER
    wsI.cell(row=r, column=j).alignment = Alignment(horizontal="center")
r += 1

r += 1
wsI.cell(row=r, column=2, value="أعلى 5 مهارات لكل فئة وظيفية رئيسية").font = SUBTITLE_FONT
r += 1
for i, h in enumerate(["المهارة", "عدد الوظائف", "الفئة الوظيفية"], start=2):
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
            wsI.cell(row=r, column=c).alignment = Alignment(horizontal="center" if c == 3 else "right")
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
chart1.title = "أعلى 20 مهارة طلبًا"
chart1.y_axis.title = "المهارة"
chart1.x_axis.title = "عدد الوظائف"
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
chart2.title = "توزيع الفئات الوظيفية"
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
chart3.title = "الفئات الوظيفية حسب الدولة"
chart3.y_axis.title = "عدد الوظائف"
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
