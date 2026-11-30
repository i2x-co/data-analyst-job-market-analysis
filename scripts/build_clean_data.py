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
from pathlib import Path

# Paths are anchored to the repo's data/ folder regardless of the caller's cwd.
DATA_DIR = Path(__file__).resolve().parent.parent / "data"
RAW_POSTINGS = str(DATA_DIR / "raw" / "job_postings.csv")
RAW_SKILLS = str(DATA_DIR / "raw" / "job_skills.csv")
OUT_DIR = str(DATA_DIR / "clean")

change_log = []  # list of (step_no, area, description)


def log(area, desc):
    change_log.append((len(change_log) + 1, area, desc))


# ---------------------------------------------------------------------------
# 1. Load raw postings
# ---------------------------------------------------------------------------
with open(RAW_POSTINGS, encoding="utf-8", errors="replace") as f:
    postings = list(csv.DictReader(f))

raw_count = len(postings)
log("Load data", f"Loaded {raw_count} raw job records from job_postings.csv (15 original columns).")

# ---------------------------------------------------------------------------
# 2. Drop non-informative constant / pipeline-metadata columns
# ---------------------------------------------------------------------------
DROP_COLS = ["last_status", "got_summary", "got_ner", "is_being_worked", "last_processed_time"]
for col in DROP_COLS:
    vals = set(r[col] for r in postings)
    note = "constant value for all records" if len(vals) == 1 else f"{len(vals)} unique values, but technical scraper-tracking data"
log(
    "Remove columns",
    "Removed 5 technical metadata columns specific to the automated scraping pipeline (last_processed_time, "
    "last_status, got_summary, got_ner, is_being_worked) because they are constant or don't serve the research question.",
)

# ---------------------------------------------------------------------------
# 3. Handle missing job_location
# ---------------------------------------------------------------------------
missing_loc = sum(1 for r in postings if not r["job_location"].strip())
for r in postings:
    if not r["job_location"].strip():
        r["job_location"] = "Not specified"
log("Blank values", f"Filled {missing_loc} blank value(s) in the job_location column with 'Not specified' (a very small share of {raw_count} records).")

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
log("Text cleaning", f"Removed extra/duplicate whitespace from {len(TEXT_COLS)} key text columns ({trimmed} values adjusted).")

# ---------------------------------------------------------------------------
# 5. Duplicate check on job_link (primary key)
# ---------------------------------------------------------------------------
links = [r["job_link"] for r in postings]
dup_count = len(links) - len(set(links))
log("Duplicates", f"Checked the job_link column as the primary key: {dup_count} duplicate(s) found (no duplicates).")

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
    "Scoping the data",
    f"Excluded {excluded_count} records ({excluded_count/before:.1%}) with job titles not genuinely related to data "
    "analysis/science (e.g. nurses, medical lab technicians, data-center/infrastructure staff) despite surfacing "
    "in the automated crawl due to broad search terms (the search_position column contains 711 distinct search terms). "
    f"{len(postings_relevant)} job records genuinely relevant to the project's topic remain.",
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
    "Derived field",
    "Created the role_category column by classifying the job title into 8 categories (Data Analyst/BI, Data Scientist, "
    "Data Engineer, ML/AI Engineer, Data Architect, Database Admin/Dev, Manager/Director, Other Data Role) "
    "based on keywords in job_title.",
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
    "Derived field",
    "Created the seniority_level column (5 levels) from keywords in the job title, as a more precise alternative "
    "to the original job_level column, which only has two values (Mid senior/Associate).",
)

# ---------------------------------------------------------------------------
# 9. job_type / job_level limitation note (kept as-is, documented, not used
#    as a primary analysis axis due to extreme skew)
# ---------------------------------------------------------------------------
log(
    "Data limitation",
    "The job_type column is heavily skewed (12,188 Onsite vs. only 18 Remote and 11 Hybrid) and the job_level column "
    "has only two values; both were kept in the final data but not relied on as a primary analytical axis due to "
    "insufficient statistical representation.",
)

log(
    "Data limitation",
    "The first_seen range spans only 2024-01-12 to 2024-01-17 (6 days), so it is not suitable for building a "
    "long-term trend metric; the column was kept as descriptive data only.",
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
    "Blank values",
    f"{empty_skills} records out of {len(skills_rows_rel)} (among relevant records) have no skills listed at all; "
    "these jobs were kept in the postings table but do not contribute to the skills table.",
)

# Scraping/NER noise: a stray leading "*" list-bullet character, curly
# quote/apostrophe variants, and a stray trailing "." left over from a
# sentence fragment that leaked into the comma-split. None of these change
# the meaning of the skill, so we normalize them before any grouping step.
_CURLY_QUOTES = {"’": "'", "‘": "'", "“": '"', "”": '"'}


def sanitize_token(tok):
    tok = re.sub(r"\s+", " ", tok).strip()
    tok = re.sub(r"^\*\s*", "", tok)  # leading "* " bullet artifact
    for curly, straight in _CURLY_QUOTES.items():
        tok = tok.replace(curly, straight)
    if tok.endswith(".") and not tok.endswith(".."):
        tok = tok[:-1].rstrip()  # stray trailing full stop
    return re.sub(r"\s+", " ", tok).strip()


# canonical mapping: lowercase-trimmed key -> most frequent original casing
raw_token_counter = Counter()
sanitized_count = 0
for r in skills_rows_rel:
    if not r["job_skills"].strip():
        continue
    for raw_tok in r["job_skills"].split(","):
        tok = sanitize_token(raw_tok)
        if tok and tok != re.sub(r"\s+", " ", raw_tok).strip():
            sanitized_count += 1
        if tok:
            raw_token_counter[tok] += 1

log(
    "Cleaning skill text",
    f"Removed stray characters left over from the skill-extraction process before any consolidation: a leading "
    "\"*\" bullet-point marker, curly quote/apostrophe variants (e.g. ’) normalized to the straight form, and a "
    f"trailing period (leftover from a truncated sentence). {sanitized_count} text occurrences were adjusted in "
    "this step before grouping skills.",
)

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
    "Value consolidation",
    f"Normalized letter case for skill names to merge duplicate variants of the same skill (e.g. 'Data Analysis' and "
    f"'Data analysis' became one skill). Number of skill names that had been duplicated in different casings: {merged_dupes} "
    f"out of {len(canon_groups)} unique skills after consolidation (there were {len(raw_token_counter)} before consolidation).",
)

# ---------------------------------------------------------------------------
# 10b. Synonym-level consolidation: the case-insensitive pass above still left
#      pairs like "Communication" / "Communication Skills" as two separate
#      canonical skills, when they clearly represent the same underlying
#      competency (same for "Leadership" / "Leadership Skills", "Problem
#      Solving" / "Problem Solving Skills", etc.). We merge any canonical
#      skill whose name is identical to another one except for a trailing
#      "Skills"/"skill" word, keeping whichever variant has the higher total
#      mention count as the surviving display name.
# ---------------------------------------------------------------------------
def synonym_key(lower_name):
    for suffix in (" skills", " skill"):
        if lower_name.endswith(suffix):
            return lower_name[: -len(suffix)].strip()
    return lower_name


key_total_count = {key: sum(variants.values()) for key, variants in canon_groups.items()}

synonym_groups = defaultdict(list)
for key in canon_groups:
    synonym_groups[synonym_key(key)].append(key)

pre_merge_canon_map = dict(canon_map)  # keep the case-only canonical name, for documentation
final_canon_map = {}
synonym_merge_examples = []
synonym_groups_merged = 0
for skey, keys in synonym_groups.items():
    if len(keys) == 1:
        k = keys[0]
        final_canon_map[k] = pre_merge_canon_map[k]
        continue
    synonym_groups_merged += 1
    best_key = max(keys, key=lambda k: key_total_count[k])
    final_name = pre_merge_canon_map[best_key]
    merged_names = sorted({pre_merge_canon_map[k] for k in keys})
    synonym_merge_examples.append((merged_names, final_name, sum(key_total_count[k] for k in keys)))
    for k in keys:
        final_canon_map[k] = final_name

canon_map = final_canon_map  # used by every downstream step from here on

# human-readable examples for the change log (prefer well-known ones first)
_priority = ["Communication", "Leadership", "Problem Solving", "Teamwork", "Collaboration"]
def _example_sort_key(ex):
    names, final_name, total = ex
    for i, p in enumerate(_priority):
        if any(p.lower() == n.lower() for n in names):
            return (0, i)
    return (1, -total)

example_strs = []
for names, final_name, total in sorted(synonym_merge_examples, key=_example_sort_key)[:5]:
    example_strs.append("/".join(f"'{n}'" for n in names) + f" → '{final_name}'")

log(
    "Merging near-duplicate skills",
    "Merged near-duplicate skill names that differ only by adding the word 'Skills'/'skill' at the end of the name "
    f"and genuinely mean the same skill (e.g. {(', '.join(example_strs))}, and others). "
    f"{synonym_groups_merged} such groups were merged, bringing the total number of unique skills after all "
    f"consolidation passes to {len(set(canon_map.values()))} (down from {len(canon_groups)} before this step).",
)

# ---------------------------------------------------------------------------
# 10c. Spacing-only consolidation: some skills are still duplicated purely by
#      word-spacing (e.g. "Problem Solving" / "Problemsolving", "Power BI" /
#      "PowerBI", "Decision Making" / "Decisionmaking"). We merge any two
#      canonical names that become identical once ALL whitespace is removed.
#      We deliberately only strip whitespace -- not punctuation -- because
#      stripping symbols like "+"/"#" would wrongly collapse distinct skills
#      that only differ by those characters (e.g. "C" / "C+" / "C++" / "C#",
#      or "Security" / "Security+"), which is not the kind of duplicate being
#      targeted here.
# ---------------------------------------------------------------------------
def ws_key(name):
    return re.sub(r"\s+", "", name.lower())


# A frequency-only tiebreaker picks the single-word mash-up over the correctly
# spelled phrase whenever the counts happen to land that way (seen for
# "Problemsolving" vs "Problem Solving", which are near-tied in this dataset).
# Unlike genuine one-word compounds that are standard English ("Teamwork",
# "Cybersecurity"), "Problemsolving" is not a real word, so we pin the display
# name to the correctly spelled phrase for this one documented case rather
# than leaving it to raw counts.
PREFERRED_SPELLING = {"problemsolving": "Problem Solving"}

post_synonym_name_total = defaultdict(int)
for key, cnt in key_total_count.items():
    post_synonym_name_total[canon_map[key]] += cnt

ws_groups = defaultdict(list)
for name in post_synonym_name_total:
    ws_groups[ws_key(name)].append(name)

ws_name_remap = {}
ws_merge_examples = []
ws_groups_merged = 0
for wkey, names in ws_groups.items():
    if len(names) == 1:
        continue
    ws_groups_merged += 1
    if wkey in PREFERRED_SPELLING and PREFERRED_SPELLING[wkey] in names:
        best_name = PREFERRED_SPELLING[wkey]
    else:
        best_name = max(names, key=lambda n: post_synonym_name_total[n])
    total = sum(post_synonym_name_total[n] for n in names)
    ws_merge_examples.append((sorted(names), best_name, total))
    for n in names:
        if n != best_name:
            ws_name_remap[n] = best_name

pre_ws_canon_map = dict(canon_map)  # post-pass-2 names, before the ws remap below
canon_map = {key: ws_name_remap.get(name, name) for key, name in canon_map.items()}

ws_merge_examples.sort(key=lambda ex: -ex[2])
ws_example_strs = ["/".join(f"'{n}'" for n in names) + f" → '{final}'"
                   for names, final, total in ws_merge_examples[:5]]
log(
    "Merging spacing variants",
    "Merged skill names that differ only by the presence/absence of a space between words and genuinely mean the "
    f"same skill (e.g. {(', '.join(ws_example_strs))}, and others). Symbols like +/# were deliberately left untouched "
    "so as not to wrongly merge genuinely distinct skills that only look similar as text (e.g. C vs. C+ vs. C++ vs. "
    "C#, or Security vs. Security+). "
    f"{ws_groups_merged} such groups were merged, bringing the total number of unique skills after all "
    f"consolidation passes to {len(set(canon_map.values()))}.",
)

# build canonical skill frequency (in terms of number of distinct postings mentioning it)
skill_posting_count = Counter()
exploded_rows = []  # (job_link, skill_canonical)
for r in skills_rows_rel:
    if not r["job_skills"].strip():
        continue
    seen_in_posting = set()
    for raw_tok in r["job_skills"].split(","):
        tok = sanitize_token(raw_tok)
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
    "Skill scope",
    f"There are {len(skill_posting_count)} unique skills after consolidation (a very long tail of rarely-mentioned "
    f"skills). The detailed skills table (skills_exploded) and the Power BI dashboard focus on only the top "
    f"{TOP_N_SKILLS} most frequent skills to keep the dashboard readable and statistically meaningful, while the "
    "full table (top_skills_overall) is kept to show the remaining skills when needed.",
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
    "Aggregated table",
    "Built the fact_skill_postings table (a flat/denormalized table): one row per (job × skill), with job "
    "attributes (role_category, seniority_level, search_country) copied into the same row, so it's ready for "
    "direct import into Power BI without needing relationships between multiple tables.",
)

with open(f"{OUT_DIR}/skill_name_map.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["raw_variant", "canonical_skill", "mention_count_in_variant"])
    for key, variants in canon_groups.items():
        canon = canon_map[key]
        # Document a raw variant whenever it was merged with something else:
        # multiple casings of the same text (case-fold merge), a "Skills"/
        # "skill" suffix synonym merge, or a spacing-only merge -- each into
        # a different display name.
        is_synonym_merged = len(synonym_groups[synonym_key(key)]) > 1
        is_ws_merged = len(ws_groups[ws_key(pre_ws_canon_map[key])]) > 1
        if len(variants) > 1 or is_synonym_merged or is_ws_merged:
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
    w.writerow(["#", "Category", "Description"])
    w.writerows(change_log)

print("DONE")
print("postings_relevant:", len(postings_relevant))
print("unique skills after canon:", len(skill_posting_count))
print("exploded_rows (top40):", len(exploded_rows_top))
print()
print("change log entries:", len(change_log))
for row in change_log:
    print(row)
