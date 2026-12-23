# sard-slides — سرد · عروض تقديمية عربية

موقع ثابت (HTML + CSS + JS بدون أدوات بناء) يبني عرض PowerPoint عربي RTL في المتصفح.
النسخة اللايف: https://sard-slides.netlify.app

## الملفات
- `index.html` — صفحة دخول تختار العربي أو الإنجليزي
- `ar/index.html`, `en/index.html` — صفحات الهبوط
- `ar/maker.html`, `en/maker.html` — المولّد (الفورم + التنزيل)
- `ar/samples.html`, `en/samples.html` — النماذج
- `assets/sard.js` — محرّك بناء العرض (هيكل الشرائح + اختيار النوع التلقائي)
- `assets/sard-render.js` — تحويل الهيكل إلى شرائح DrawingML
- `assets/sard-pack.js` — تجميع ملف pptx
- `assets/tpl.js`, `assets/widths.js` — القوالب وقياسات الحروف
- `assets/style.css` — التنسيقات
- `samples/` — 4 نماذج pptx + pdf + صور معاينة

## التشغيل محليًا
المسارات مطلقة (`/assets/...`, `/ar/...`)، فالمطلوب سيرفر على جذر المجلد:

```
python3 -m http.server 8000
# ثم افتح http://localhost:8000/ar/maker.html
```

## اختيار نوع العرض التلقائي
`autoType(text)` في `assets/sard.js` بتحسب نقاط لكل نوع: كل عبارة (phrase) بتساوي 3 نقاط وبتتشال من النص
قبل عدّ الكلمات، وكل كلمة (word) بنقطة. الأعلى يفوز، ولو مفيش أي كلمة مفتاحية بيرجع `profile`.
المفاتيح مطابقة لقيم `<select id="kind">`: `report`, `profile`, `pitch`, `plan`, `lesson`, `event`.

الحالات الستة المرجعية (لازم كلها تعدي):
| الموضوع | النوع المتوقع |
| --- | --- |
| أثر الذكاء الاصطناعي على الوظائف في مصر | report |
| من نحن — شركة النور للمقاولات | profile |
| عرض استثماري لمنصة تعليمية | pitch |
| دراسة جدوى لمشروع توصيل طلبات | plan |
| نتائج الربع الرابع وتحليل الأداء | report |
| دورة تدريبية: أساسيات الإكسل | lesson |

## النشر
المشروع على Netlify باسم `sard-slides` (رفع يدوي: اسحب المجلد أو zip في صفحة المشروع).
