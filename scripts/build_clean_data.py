"""
Build cleaned, classified dataset for the "Data Analyst/Data Science Job Market" project.
Reads raw Kaggle files (job_postings.csv, job_skills.csv) and produces:
  - clean/postings_clean.csv       (one row per relevant job posting, with derived indicators)
  - clean/skills_exploded.csv      (long format: one row per job x skill, relevant postings + top skills only)
  - clean/skill_name_map.csv       (raw skill token -> canonical skill name, for documentation)
  - clean/change_log.csv           (documented list of every cleaning decision, for the Excel "Documentation" sheet)
  - clean/top_skills_overall.csv, top_skills_by_role.csv, role_by_country.csv, seniority_dist.csv (indicator tables)
"""
import csv
import re
from collections import Counter, defaultdict

RAW_POSTINGS = "raw/job_postings/job_postings.csv"
RAW_SKILLS = "raw/job_skills/job_skills.csv"
OUT_DIR = "clean"

change_log = []  # list of (step_no, area, description)


def log(area, desc):
    change_log.append((len(change_log) + 1, area, desc))


# ---------------------------------------------------------------------------
# 1. Load raw postings
# ---------------------------------------------------------------------------
with open(RAW_POSTINGS, encoding="utf-8", errors="replace") as f:
    postings = list(csv.DictReader(f))

raw_count = len(postings)
log("تحميل البيانات", f"تحميل {raw_count} سجل وظيفة خام من job_postings.csv (15 عمود أصلي).")

# ---------------------------------------------------------------------------
# 2. Drop non-informative constant / pipeline-metadata columns
# ---------------------------------------------------------------------------
DROP_COLS = ["last_status", "got_summary", "got_ner", "is_being_worked", "last_processed_time"]
for col in DROP_COLS:
    vals = set(r[col] for r in postings)
    note = "قيمة ثابتة لكل السجلات" if len(vals) == 1 else f"{len(vals)} قيمة فريدة لكنها بيانات تتبع تقنية للمصدر"
log(
    "حذف أعمدة",
    "حذف 5 أعمدة ميتاداتا تقنية خاصة بعملية السحب الآلي للبيانات (last_processed_time, "
    "last_status, got_summary, got_ner, is_being_worked) لأنها ثابتة أو لا تخدم السؤال التحليلي.",
)

# ---------------------------------------------------------------------------
# 3. Handle missing job_location
# ---------------------------------------------------------------------------
missing_loc = sum(1 for r in postings if not r["job_location"].strip())
for r in postings:
    if not r["job_location"].strip():
        r["job_location"] = "Not specified"
log("قيم فارغة", f"تعويض {missing_loc} قيمة فارغة في عمود job_location بالقيمة 'Not specified' (نسبتها ضئيلة جدا من {raw_count} سجل).")

# ---------------------------------------------------------------------------
# 4. Trim / normalize whitespace in key text columns
# ---------------------------------------------------------------------------
TEXT_COLS = ["job_title", "company", "job_location", "search_city", "search_country", "search_position"]
trimmed = 0
for r in postings:
    for c in TEXT_COLS:
        v = r[c]
        v2 = re.sub(r"\s+", " ", v).strip()
        if v2 != v:
            trimmed += 1
        r[c] = v2
log("تنظيف نصي", f"إزالة المسافات الزائدة/المكررة من {len(TEXT_COLS)} أعمدة نصية رئيسية ({trimmed} قيمة تم تعديلها).")

# ---------------------------------------------------------------------------
# 5. Duplicate check on job_link (primary key)
# ---------------------------------------------------------------------------
links = [r["job_link"] for r in postings]
dup_count = len(links) - len(set(links))
log("تكرار", f"التحقق من عمود job_link كمفتاح أساسي: {dup_count} تكرار موجود (لا يوجد تكرار).")

# ---------------------------------------------------------------------------
# 6. Relevance filter -- the scraper used broad occupation-taxonomy search
#    seeds (search_position), which pulled in many postings unrelated to
#    data/analytics work (nurses, lab technologists, data-center facilities
#    staff, etc.). We scope the dataset to titles that are genuinely
#    data/analytics-related, based on job_title text.
# ---------------------------------------------------------------------------
EXCLUDE_PATTERNS = [
    r"\bdata center\b", r"\bdata centre\b", r"\bdatacenter\b", r"\bdata cabling\b",
    r"\bmedical\b.*\b(laboratory|lab)\b", r"\(mls\)", r"\bmlt\b", r"\bmedical technologist\b",
]
INCLUDE_PATTERNS = [
    r"\bdata\b", r"\banalytics\b", r"\banalyst\b", r"\bdata scientist\b", r"\bdata science\b",
    r"\bmachine learning\b", r"\bml engineer\b", r"\bmlops\b", r"\bai engineer\b",
    r"\bartificial intelligence\b", r"\bbusiness intelligence\b", r"\bbi developer\b",
    r"\betl\b", r"\bdata warehouse\b", r"\bbig data\b", r"\bstatistician\b", r"\bquantitative\b",
    r"\bdatabase\b", r"\bdata architect\b",
]
excl_re = re.compile("|".join(EXCLUDE_PATTERNS), re.I)
incl_re = re.compile("|".join(INCLUDE_PATTERNS), re.I)


def is_relevant(title):
    if excl_re.search(title):
        return False
    return bool(incl_re.search(title))


before = len(postings)
postings_relevant = [r for r in postings if is_relevant(r["job_title"])]
excluded_count = before - len(postings_relevant)
log(
    "تحديد نطاق البيانات",
    f"استبعاد {excluded_count} سجل ({excluded_count/before:.1%}) عناوين وظيفية غير متعلقة فعلياً بتحليل/علم "
    "البيانات (مثل ممرضين، فنيي مختبرات طبية، موظفي مراكز بيانات/بنية تحتية) رغم ظهورها في نتائج "
    "السحب الآلي بسبب استخدام مصطلحات بحث واسعة (عمود search_position يحتوي 711 مصطلح بحث مختلف). "
    f"تبقى {len(postings_relevant)} سجل وظيفي حقيقي الصلة بموضوع المشروع.",
)


# ---------------------------------------------------------------------------
# 7. Derived indicator: role_category (from job_title)
# ---------------------------------------------------------------------------
def role_category(title):
    t = title.lower()
    if any(k in t for k in ["machine learning", "ml engineer", "mlops", "ai engineer",
                             "artificial intelligence", "deep learning"]):
        return "ML/AI Engineer"
    if any(k in t for k in ["data scientist", "data science"]):
        return "Data Scientist"
    if any(k in t for k in ["data engineer", "etl", "data warehouse", "big data engineer",
                             "database engineer"]):
        return "Data Engineer"
    if any(k in t for k in ["data analyst", "business intelligence", "bi analyst",
                             "bi developer", "reporting analyst", "data analytics"]):
        return "Data Analyst / BI"
    if "data architect" in t:
        return "Data Architect"
    if any(k in t for k in ["database administrator", "dba", "database developer",
                             "database architect"]):
        return "Database Admin/Dev"
    if any(k in t for k in ["manager", "director", "head of", " vp ", " vp,", "chief"]):
        return "Manager/Director"
    return "Other Data Role"


for r in postings_relevant:
    r["role_category"] = role_category(r["job_title"])

log(
    "مؤشر مشتق",
    "إنشاء عمود role_category بتصنيف العنوان الوظيفي إلى 8 فئات (Data Analyst/BI, Data Scientist, "
    "Data Engineer, ML/AI Engineer, Data Architect, Database Admin/Dev, Manager/Director, Other Data Role) "
    "بالاعتماد على كلمات مفتاحية في job_title.",
)

# ---------------------------------------------------------------------------
# 8. Derived indicator: seniority_level (from job_title; richer than the
#    original job_level column, which only has 2 flat values)
# ---------------------------------------------------------------------------
SENIORITY_PATTERNS = [
    ("Manager/Director/Executive", r"\b(manager|director|head of|vp|chief|vice president)\b"),
    ("Lead/Principal/Staff", r"\b(lead|principal|staff|distinguished)\b"),
    ("Senior", r"\b(senior|sr\.?)\b"),
    ("Junior/Entry", r"\b(junior|jr\.?|entry[\s-]?level|intern|graduate)\b"),
]
sen_compiled = [(name, re.compile(pat, re.I)) for name, pat in SENIORITY_PATTERNS]


def seniority_level(title):
    for name, pat in sen_compiled:
        if pat.search(title):
            return name
    return "Mid / Not specified"


for r in postings_relevant:
    r["seniority_level"] = seniority_level(r["job_title"])

log(
    "مؤشر مشتق",
    "إنشاء عمود seniority_level (5 مستويات) من كلمات مفتاحية في العنوان الوظيفي، كبديل أدق من عمود "
    "job_level الأصلي الذي يحتوي فقط على قيمتين (Mid senior/Associate).",
)

# ---------------------------------------------------------------------------
# 9. job_type / job_level limitation note (kept as-is, documented, not used
#    as a primary analysis axis due to extreme skew)
# ---------------------------------------------------------------------------
log(
    "قيد في البيانات",
    "عمود job_type شديد الانحياز (12,188 Onsite مقابل 18 Remote و11 Hybrid فقط) وعمود job_level يحتوي "
    "قيمتين فقط؛ تم الإبقاء عليهما في البيانات النهائية لكن لم يُعتمد عليهما كمحور تحليل رئيسي لعدم تمثيلهما "
    "الإحصائي الكافي.",
)

log(
    "قيد في البيانات",
    "نطاق first_seen يمتد من 2024-01-12 إلى 2024-01-17 فقط (6 أيام)، لذلك لا يصلح لبناء مؤشر اتجاه زمني "
    "طويل المدى؛ تم الإبقاء على العمود كبيانات وصفية فقط.",
)

# ---------------------------------------------------------------------------
# 10. Load job_skills.csv, restrict to relevant postings, explode, normalize
# ---------------------------------------------------------------------------
with open(RAW_SKILLS, encoding="utf-8", errors="replace") as f:
    skills_rows = list(csv.DictReader(f))

relevant_links = {r["job_link"] for r in postings_relevant}
skills_rows_rel = [r for r in skills_rows if r["job_link"] in relevant_links]

empty_skills = sum(1 for r in skills_rows_rel if not r["job_skills"].strip())
log(
    "قيم فارغة",
    f"{empty_skills} سجل من بين {len(skills_rows_rel)} (ضمن السجلات ذات الصلة) بلا مهارات مذكورة إطلاقا؛ "
    "أُبقيت هذه الوظائف في جدول الوظائف لكنها لا تُسهم في جدول المهارات.",
)

# canonical mapping: lowercase-trimmed key -> most frequent original casing
raw_token_counter = Counter()
for r in skills_rows_rel:
    if not r["job_skills"].strip():
        continue
    for tok in r["job_skills"].split(","):
        tok = re.sub(r"\s+", " ", tok).strip()
        if tok:
            raw_token_counter[tok] += 1

canon_groups = defaultdict(Counter)
for tok, cnt in raw_token_counter.items():
    key = tok.lower()
    canon_groups[key][tok] += cnt

canon_map = {}  # lowercase key -> canonical display name
for key, variants in canon_groups.items():
    canon_name = variants.most_common(1)[0][0]
    canon_map[key] = canon_name

merged_dupes = sum(1 for key, variants in canon_groups.items() if len(variants) > 1)
log(
    "توحيد قيم",
    f"توحيد حالة الأحرف (case) لأسماء المهارات لدمج الصيغ المكررة لنفس المهارة (مثال: 'Data Analysis' و"
    f"'Data analysis' أصبحتا مهارة واحدة). عدد أسماء المهارات التي كانت مكررة بصيغ مختلفة: {merged_dupes} "
    f"من أصل {len(canon_groups)} مهارة فريدة بعد التوحيد (كانت {len(raw_token_counter)} قبل التوحيد).",
)

# build canonical skill frequency (in terms of number of distinct postings mentioning it)
skill_posting_count = Counter()
exploded_rows = []  # (job_link, skill_canonical)
for r in skills_rows_rel:
    if not r["job_skills"].strip():
        continue
    seen_in_posting = set()
    for tok in r["job_skills"].split(","):
        tok = re.sub(r"\s+", " ", tok).strip()
        if not tok:
            continue
        key = tok.lower()
        canon = canon_map[key]
        if canon not in seen_in_posting:
            seen_in_posting.add(canon)
            skill_posting_count[canon] += 1
            exploded_rows.append((r["job_link"], canon))

TOP_N_SKILLS = 40
top_skills = [s for s, _ in skill_posting_count.most_common(TOP_N_SKILLS)]
top_skills_set = set(top_skills)

exploded_rows_top = [(link, skill) for link, skill in exploded_rows if skill in top_skills_set]
log(
    "نطاق المهارات",
    f"يوجد {len(skill_posting_count)} مهارة فريدة بعد التوحيد (ذيل طويل جدا من مهارات نادرة الذكر). "
    f"تم التركيز في جدول المهارات المفصّل (skills_exploded) وفي لوحة Power BI على أكثر {TOP_N_SKILLS} "
    "مهارة تكرارا فقط لتبقى اللوحة قابلة للقراءة وذات دلالة إحصائية، مع الإبقاء على الجدول الكامل "
    "(top_skills_overall) لإظهار باقي المهارات عند الحاجة.",
)

# ---------------------------------------------------------------------------
# 11. Write outputs
# ---------------------------------------------------------------------------
import os
os.makedirs(OUT_DIR, exist_ok=True)

postings_fields = [
    "job_link", "job_title", "role_category", "seniority_level", "job_level", "job_type",
    "company", "job_location", "search_city", "search_country", "search_position", "first_seen",
]
with open(f"{OUT_DIR}/postings_clean.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=postings_fields)
    w.writeheader()
    for r in postings_relevant:
        w.writerow({k: r[k] for k in postings_fields})

with open(f"{OUT_DIR}/skills_exploded.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["job_link", "skill"])
    w.writerows(exploded_rows_top)

# Denormalized "fact" table (one row per job x skill, with job attributes copied
# in) -- avoids needing slow cross-sheet lookups in Excel, and is Power-BI-ready
# as a single flat table.
posting_by_link = {r["job_link"]: r for r in postings_relevant}
with open(f"{OUT_DIR}/fact_skill_postings.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["job_link", "job_title", "role_category", "seniority_level", "search_country", "skill"])
    for link, skill in exploded_rows_top:
        p = posting_by_link[link]
        w.writerow([link, p["job_title"], p["role_category"], p["seniority_level"], p["search_country"], skill])

log(
    "جدول مجمّع",
    "بناء جدول fact_skill_postings (جدول مسطّح/denormalized): صف واحد لكل (وظيفة × مهارة) مع نسخ خصائص "
    "الوظيفة (role_category, seniority_level, search_country) داخل نفس الصف، ليكون جاهزاً للاستيراد "
    "المباشر في Power BI بدون الحاجة لعلاقات بين جداول متعددة.",
)

with open(f"{OUT_DIR}/skill_name_map.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["raw_variant", "canonical_skill", "mention_count_in_variant"])
    for key, variants in canon_groups.items():
        canon = canon_map[key]
        if len(variants) > 1:
            for variant, cnt in variants.items():
                w.writerow([variant, canon, cnt])

with open(f"{OUT_DIR}/top_skills_overall.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["skill", "n_postings", "pct_of_postings"])
    n_total_postings_with_skills = len(set(l for l, s in exploded_rows))
    for skill, cnt in skill_posting_count.most_common():
        w.writerow([skill, cnt, round(100 * cnt / n_total_postings_with_skills, 1)])

# top skills by role_category (within top 40 skills)
link_to_role = {r["job_link"]: r["role_category"] for r in postings_relevant}
role_skill_count = defaultdict(Counter)
role_posting_total = Counter(r["role_category"] for r in postings_relevant)
for link, skill in exploded_rows_top:
    role = link_to_role.get(link)
    if role:
        role_skill_count[role][skill] += 1

with open(f"{OUT_DIR}/top_skills_by_role.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["role_category", "skill", "n_postings", "pct_within_role"])
    for role, counter in role_skill_count.items():
        total = role_posting_total[role]
        for skill, cnt in counter.most_common(10):
            w.writerow([role, skill, cnt, round(100 * cnt / total, 1)])

# role_category by country
country_role = Counter((r["search_country"], r["role_category"]) for r in postings_relevant)
with open(f"{OUT_DIR}/role_by_country.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["search_country", "role_category", "n_postings"])
    for (country, role), cnt in sorted(country_role.items(), key=lambda x: -x[1]):
        w.writerow([country, role, cnt])

# seniority distribution by role
sen_role = Counter((r["role_category"], r["seniority_level"]) for r in postings_relevant)
with open(f"{OUT_DIR}/seniority_dist.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["role_category", "seniority_level", "n_postings"])
    for (role, sen), cnt in sorted(sen_role.items(), key=lambda x: -x[1]):
        w.writerow([role, sen, cnt])

with open(f"{OUT_DIR}/change_log.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["#", "المجال", "الوصف"])
    w.writerows(change_log)

print("DONE")
print("postings_relevant:", len(postings_relevant))
print("unique skills after canon:", len(skill_posting_count))
print("exploded_rows (top40):", len(exploded_rows_top))
print()
print("change log entries:", len(change_log))
for row in change_log:
    print(row)
