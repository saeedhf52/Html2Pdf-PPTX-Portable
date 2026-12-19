<div dir="rtl">

<div align="center">

<img src="assets/logo.png" alt="شعار Html2Pdf & PPTX Portable" width="110" />

# Html2Pdf & PPTX Portable

**أداة ويندوز خفيفة ومحمولة لتحويل العروض التقديمية والمقالات المكتوبة بلغة HTML إلى ملفات PDF و PowerPoint (`.pptx`) بدقة مطابقة للمتصفح — بدون تنزيل متصفح إضافي.**

[📱 تطبيق الويب للجوال وماك (PWA)](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/?lang=ar) · [🌐 صفحة الهبوط التفاعلية](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/?lang=ar) · [🇬🇧 English README](README.md) · [🇮🇷 مستندات فارسی](README.fa.md)

</div>

---

## ✨ أبرز المزايا

- **لا حاجة لتنزيل Chromium:** تتصل الأداة تلقائياً بمتصفح `Google Chrome` أو `Microsoft Edge` المثبت مسبقاً على ويندوز عبر بروتوكول CDP.
- **واجهة متعددة اللغات (العربية / الإنجليزية / الفارسية):** دعم كامل للاتجاهين RTL و LTR مع زر تبديل فوري للغة ونافذة **حول (About)** مفصلة.
- **دعم متكامل للخطوط العربية وخطوط الويب:** تنتظر الأداة اكتمال تحميل الخطوط (`document.fonts.ready`) وجميع الصور قبل التصيير.
- **كشف تلقائي للشرائح والمستندات:** تحول العروض التقديمية (`.slide`) إلى شرائح مستقلة، وتنسق المقالات وفق قواعد `@page` مثل A4.
- **وضعان لتصدير PDF:**
  - **متجهي (`vector`):** نص قابل للتحديد والبحث مع روابط نشطة.
  - **لقطة شاشة (`screenshot`):** صور عالية الدقة `2x`.
- **وضعان لتصدير PowerPoint (`.pptx`) بمحرك OOXML نقي:**
  - **`pptx-exact`:** مظهر مطابق 100% للمتصفح + استخراج تلقائي لملاحظات المحاضر (Speaker Notes) + مناطق روابط قابلة للنقر.
  - **`pptx-editable`:** أشكال وخلفيات متدرجة وصور مقصوصة (`object-fit: cover`) ومربعات نصية ثنائية الاتجاه قابلة للتعديل.
- **ثلاث طرق للتشغيل:** واجهة رسومية حديثة، السحب والإفلات على ملف `Html2Pdf.exe`، أو سطر الأوامر (CLI).

<div align="center">
  <img src="assets/demo.gif" alt="عرض توضيحي لأداة Html2Pdf & PPTX Portable" width="680" />
</div>

---

## 🚀 البدء السريع

### 1. استخدام الملف التنفيذي المحمول (`.exe`)
1. قم بتنزيل `Html2Pdf.exe` من صفحة [Releases](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases).
2. انقر نقراً مزدوجاً لفتح الواجهة الرسومية، أو اسحب أي ملف `.html` / `.htm` وأفلته مباشرة على `Html2Pdf.exe`.

### 2. التشغيل من الكود المصدري
```powershell
git clone https://github.com/saeedhf52/Html2Pdf-PPTX-Portable.git
cd Html2Pdf-PPTX-Portable
pip install -r requirements.txt
python src/html2pdf_pptx/app.py --lang ar
```

---

## ⌨️ أمثلة سطر الأوامر (CLI)

```powershell
# تحويل العرض التقديمي إلى PDF متجهي
Html2Pdf.exe examples/sample_slides.html -o presentation.pdf --cli

# تحويل العرض التقديمي إلى PowerPoint مطابق 1:1 مع ملاحظات المحاضر
Html2Pdf.exe examples/sample_slides.html -o presentation.pptx --format pptx-exact --cli

# تحويل العرض التقديمي إلى PowerPoint قابل للتعديل
Html2Pdf.exe examples/sample_slides.html -o presentation_edit.pptx --format pptx-editable --cli

# تحويل مقالة HTML إلى PDF مقاس A4
Html2Pdf.exe examples/sample_article.html -o article.pdf --cli
```

---

## 📄 الرخصة

هذا المشروع مرخص تحت رخصة [MIT License](LICENSE).

</div>
