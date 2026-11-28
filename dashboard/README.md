# لوحة المؤشرات | Dashboard

يحتوي هذا المجلد على نسختين من نفس اللوحة التحليلية:

## 1. لوحة ويب تفاعلية (HTML)

`index.html` + ملفات JSON المرفقة (`top_skills.json`, `role_distribution.json`, `seniority_distribution.json`, `role_by_country.json`, `skills_by_role.json`, `seniority_by_role.json`) — لوحة مؤشرات ويب جاهزة للعرض مباشرة في أي متصفح، بدون أي تبعيات خارجية. نفس البيانات المعروضة في Power BI، لكن بصيغة HTML/JS بسيطة.

**نسخة حيّة:** https://claude.ai/artifact/Fm31EAzMd3t8qRS5bgK38t

## 2. لوحة Power BI Desktop

ملف `.pbix` الفعلي **غير موجود في هذا المستودع بعد** — هو موجود فقط على جهازك المحلي (Power BI Desktop). لإكمال المستودع:

1. افتحي Power BI Desktop.
2. من القائمة **ملف → حفظ باسم**، احفظي الملف باسم `Hala_Alharthi_Dashboard.pbix`.
3. انسخيه إلى هذا المجلد (`dashboard/`) قبل رفع المستودع، أو أضيفيه لاحقًا عبر GitHub مباشرة (Add file → Upload files).

### لقطة من اللوحة الفعلية

`screenshots/powerbi_dashboard.png` — لقطة حقيقية من اللوحة أثناء عملها، تحتوي: بطاقتي مؤشر (عدد الوظائف 10,191 + نسبة السوق الأمريكي 84.2%)، فلاتر الفئة الوظيفية ومستوى الخبرة، رسم المهارات الأكثر طلبًا، رسم دائري لمستوى الخبرة، ورسم توزيع الفئة الوظيفية حسب الدولة.
