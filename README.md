#  سوق وظائف تحليل البيانات وعلم البيانات عالميًا
### Global Data Analyst / Data Science Job Market — Capstone Project

**إعداد: حلا الحارثي (Hala Al-Harithi)** · معسكر تحليل البيانات · نوفمبر 2026

---

## 📌 نظرة عامة

هذا المشروع هو **مشروع التخرّج (Capstone)** لمعسكر تحليل البيانات، ويهدف لتحليل سوق وظائف تحليل/علم البيانات عالميًا للإجابة على سؤال تحليلي واحد:

> **ما المهارات والأدوات والمسميات الوظيفية الأكثر طلبًا فعليًا في إعلانات وظائف تحليل/علم البيانات، وكيف يختلف ذلك حسب الفئة الوظيفية ومستوى الخبرة والدولة؟**

**الجهة المستفيدة المفترَضة:** جهة تدريبية (أكاديمية / معسكر تدريبي) تُعِدّ متدربين لسوق العمل.
**القرار المستهدف:** أي المهارات والأدوات تستحق وزنًا أكبر في المنهج التدريبي القادم، بناءً على الطلب الفعلي في سوق العمل (وليس الانطباع الشخصي).

---

## 🗂️ مصدر البيانات

| | |
|---|---|
| **المصدر** | Kaggle — *Data Science Job Postings & Skills (2024)* by **asaniczka** |
| **الرابط** | https://www.kaggle.com/datasets/asaniczka/data-science-job-postings-and-skills |
| **الترخيص** | بيانات عامة منشورة على Kaggle لإعلانات وظائف عامة (لا تحتوي بيانات شخصية حساسة عن أفراد) |
| **الحجم الخام** | 12,217 سجل وظيفة × 15 عمودًا (`job_postings.csv`) + جدول مهارات مرتبط (`job_skills.csv`) |
| **الحجم بعد التنظيف** | 10,191 سجل وظيفة ذو صلة فعلية بتحليل/علم البيانات × 12 عمودًا (تم استبعاد 2,026 سجل/16.6% لعناوين غير متعلقة مثل ممرضين وفنيي مختبرات، رغم ظهورها في نتائج السحب الآلي) |

السجل الكامل بكل قرار تنظيف (لماذا حُذف أو عُدِّل كل شيء) موثّق في `data/clean/change_log.csv` وفي ورقة **"التوثيق"** داخل ملف الإكسل.

---

## 🔑 أبرز النتائج (Headline Insights)

**أكثر المهارات طلبًا** (من إجمالي 10,191 وظيفة):
`Python` 44.9% · `SQL` 43.5% · `Data Analysis` 30.2% · `Machine Learning` 24.8% · `Data Visualization` 22.0% · `Communication` 20.7% · `Data Engineering` 16.2% · `Tableau` 16.1%

**الفئات الوظيفية:** Other Data Role 23.8% · Data Analyst/BI 21.0% · Data Engineer 18.8% · ML/AI Engineer 9.8% · Data Scientist 9.7% · Manager/Director 9.4%

**مستوى الخبرة المطلوب:** Mid/Not specified 44.6% · Senior 27.1% · Manager/Director 14.4% · Lead/Principal/Staff 12.8% · Junior/Entry 1.1% فقط — أي أن سوق العمل يطلب خبرة متوسطة فأعلى في الغالب.

**الدول:** الولايات المتحدة 84.2% · المملكة المتحدة 8.1% · كندا 5.2% · أستراليا 2.6%.

---

## 📁 هيكل المستودع

```
data-analyst-job-market-analysis/
├── data/
│   ├── raw/              البيانات الخام كما حُمِّلت من Kaggle (قبل أي تعديل)
│   └── clean/            البيانات بعد التنظيف + جداول المؤشرات + سجل التعديلات الكامل
├── scripts/               أكواد بايثون التي أنتجت كل ملفات data/clean وملف الإكسل ولوحة الويب
├── excel/                 الملف النهائي: Hala_Alharthi_Data.xlsx (7 أوراق، جداول Excel حقيقية، صفوف إجمالي، رسوم بيانية)
├── dashboard/             المصدر الكامل للوحة المؤشرات التفاعلية (HTML) + لقطة من لوحة Power BI
├── presentation/          مصدر العرض التقديمي (12 شريحة) المستخدم لبناء عرضي Claude وCanva
└── powerbi/               ملاحظات حول ملف Power BI Desktop (.pbix) — أضيفيه هنا من جهازك
```

راجعي ملف `README.md` داخل كل مجلد لتفاصيل إضافية.

---

## 🖥️ الروابط الحيّة (Live Demos)

| العنصر | الرابط |
|---|---|
| 📊 لوحة المؤشرات (Claude Artifact) | https://claude.ai/artifact/Fm31EAzMd3t8qRS5bgK38t |
| 📽️ العرض التقديمي (Claude Slides) | https://claude.ai/artifact/J9vacoWWZtc3UYw2cT33fz |
| 🎨 العرض التقديمي (Canva) | https://www.canva.com/d/SOMSrv5VI_01-mC |

---

## 🛠️ منهجية العمل (Methodology)

1. **التنظيف والتصنيف** — `scripts/build_clean_data.py`: تحميل البيانات الخام، حذف أعمدة الميتاداتا التقنية، معالجة القيم الفارغة، تنظيف نصي، **استبعاد العناوين الوظيفية غير ذات الصلة فعليًا** (16.6% من البيانات)، بناء مؤشرين مشتقين (`role_category`, `seniority_level`)، وتوحيد أسماء المهارات المكررة (7,239 صيغة مكررة من أصل 59,478).
2. **ملف الإكسل** — `scripts/build_excel.py`: 7 أوراق — توثيق، بيانات قبل التنظيف، مؤشرات (برسوم بيانية وصفوف إجمالي)، Postings_Clean وFact_Skill_Postings كجداول Excel حقيقية بصف إجمالي، وقائمة كاملة بكل المهارات.
3. **لوحة المؤشرات** — نُسخة تفاعلية (`dashboard/index.html`) ونسخة Power BI Desktop حقيقية (لقطتها في `dashboard/screenshots/`)، لنفس المؤشرات: المهارات الأكثر طلبًا، التوزيع حسب الفئة الوظيفية والدولة ومستوى الخبرة.
4. **العرض التقديمي** — 12 شريحة (`presentation/slides/`) تلخّص السؤال التحليلي والمنهجية وأهم النتائج والتوصية النهائية للمنهج التدريبي.

كل قرار تنظيف أو استبعاد موثّق بالتفصيل في `data/clean/change_log.csv` (14 بندًا) — بما في ذلك القيود المعروفة في البيانات (مثل تحيّز `job_type` الشديد نحو Onsite، ونطاق `first_seen` الزمني الضيّق الذي يمنع بناء مؤشر اتجاه زمني طويل).

---

## ▶️ كيف أشغّل السكربتات بنفسي؟

```bash
cd scripts
python3 build_clean_data.py       # ينتج ملفات data/clean/*.csv
python3 build_excel.py            # ينتج excel/*.xlsx
python3 build_dashboard_json.py   # ينتج dashboard/*.json
python3 build_seniority_by_role.py
```

يتطلب: Python 3 + `openpyxl` فقط (بدون مكتبات خارجية أخرى).

---

<br>

## English Summary

**Capstone project** for a Saudi data-analytics bootcamp, analyzing the global data-analyst / data-science job market from the Kaggle dataset **["Data Science Job Postings & Skills (2024)"](https://www.kaggle.com/datasets/asaniczka/data-science-job-postings-and-skills)** by *asaniczka* (12,217 raw postings → 10,191 relevant postings after filtering out unrelated job titles that surfaced from broad search terms).

**Research question:** Which skills, tools and job titles are actually most in demand in data/data-science job postings, and how does that vary by role category, seniority level and country — to inform which skills a training curriculum should weight more heavily.

**Deliverables:**
- `excel/Hala_Alharthi_Data.xlsx` — 7-sheet documented workbook (real Excel Tables, totals rows, charts, full change log)
- `dashboard/` — interactive HTML dashboard + a real Power BI Desktop dashboard (screenshot included; add the `.pbix` file to `powerbi/`)
- `presentation/` — source of the 12-slide presentation ([Claude Slides](https://claude.ai/artifact/J9vacoWWZtc3UYw2cT33fz) · [Canva version](https://www.canva.com/d/SOMSrv5VI_01-mC))
- `scripts/` — the Python ETL that produced every output from the raw CSVs, fully reproducible

**Headline findings:** Python (44.9%) and SQL (43.5%) are the two most-requested skills, followed by Data Analysis (30.2%) and Machine Learning (24.8%). 84.2% of postings are US-based. Only 1.1% of postings target junior/entry-level candidates — the market overwhelmingly wants mid-level and above.

See the Arabic section above for the full write-up, methodology and repository structure.
