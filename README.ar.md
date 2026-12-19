<div align="center">

<img src="assets/logo.png" alt="شعار Html2Pdf & PPTX Portable" width="112" />

# Html2Pdf & PPTX Portable

**محرك محلي لتصيير وتدقيق وتصدير HTML لمستندات وعروض الذكاء الاصطناعي**

*PDF متجهي دقيق. PowerPoint قابل للتعديل. وضع هجين Hybrid عندما تحتاج كليهما. دعم RTL أصلي. محلي بالكامل.*

*قابل للتعديل حيثما أمكن، ومطابق للمتصفح حيثما لزم.*

[![Windows x64](https://img.shields.io/badge/Platform-Windows%2010%2F11%20x64-0E2533?style=flat-square&logo=windows)](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases)
[![Version 1.2.0](https://img.shields.io/badge/Version-1.2.0-1D7880?style=flat-square)](CHANGELOG.md)
[![License: MIT](https://img.shields.io/badge/License-MIT-C69A50?style=flat-square)](LICENSE)

[🌐 صفحة المشروع](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/) · [📱 تطبيق الويب (PWA)](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/) · [🇬🇧 English](README.md) · [🇮🇷 فارسی](README.fa.md) · [📐 مواصفات HTML](docs/HTML_AUTHORING_SPEC.md) · [🧭 اختبار RTL](docs/RTL_BENCHMARK.md) · [🤖 مهارة الوكيل](skills/html2pdf-pptx/SKILL.md)

</div>

---

## لماذا Html2Pdf & PPTX Portable؟

يتصل **Html2Pdf & PPTX Portable** مباشرةً بمتصفح **Google Chrome أو Microsoft Edge** المثبت على ويندوز عبر بروتوكول CDP دون تنزيل متصفح مدمج (بحجم ~15–20 ميجابايت):

- **محلي بالكامل مع الوضع الصارم دون اتصال (`--offline-strict`):** تبقى ملفات HTML والبيانات الحساسة على جهازك مع حظر طلبات `http/https` الخارجية وتسجيلها في التقرير.
- **ثلاث استراتيجيات PowerPoint:** **مطابق 1:1 (`pptx-exact`)**، **قابل للتعديل (`pptx-editable`)**، والوضع الرائد **الهجين (`pptx-hybrid`)**.
- **الفحص المسبق (Preflight) وملاءمة التجاوز (`--auto-fit`):** اكتشاف التجاوز الرأسي والأفقي والصور التالفة والخطوط غير المحمّلة قبل التصدير.
- **تدقيق الدقة (`*.fidelity.json`):** تقرير JSON يوضح نسبة التغطية الأصلية مقابل الصور البديلة مع فصل واضح بين **درجة قابلية التعديل البنيوية** والمقارنة البصرية (`pixel_similarity_score: null`).
- **دعم القوالب المؤسسية (`.pptx` Templates):** حقن الشرائح في قالب الشركة (`--template corporate.pptx`).
- **مجموعة اختبارات RTL من 15 سيناريو:** تغطي العربية والفارسية والنصوص ثنائية الاتجاه عبر PDF و Exact و Editable و Hybrid.
- **جاهز لوكلاء الذكاء الاصطناعي:** سطر أوامر حتمي (`--json` ورموز خروج `0/1/2/3`) + خادم **MCP** محلي (`--mcp`) + ملف `skills/html2pdf-pptx/SKILL.md`.

---

## مقارنة أوضاع التصدير

| الوضع | الخيار | الدقة البصرية | قابلية التعديل | الأنسب لـ |
| :--- | :--- | :--- | :--- | :--- |
| **Vector PDF** | `--format pdf --render vector` | عالية (متجهي) | نص وروابط قابلة للتحديد | الأوراق العلمية والتقارير |
| **Screenshot PDF** | `--format pdf --render screenshot` | مطابقة 100% | صور 2x | العروض الغنية بـ Canvas/WebGL |
| **PowerPoint Exact** | `--format pptx-exact` | مطابقة 100% | ملاحظات المحاضر + روابط | العروض النهائية الحساسة |
| **PowerPoint Editable** | `--format pptx-editable` | جيدة | نصوص وأشكال وجداول و SVG أصلية | التحرير الكامل في PowerPoint |
| **PowerPoint Hybrid ★** | `--format pptx-hybrid` | عالية جداً (خلفية مفصولة) | نصوص وجداول و SVG بسيطة أصلية | العروض الحديثة (Glassmorphism/تدرجات) |

---

## أمثلة سطر الأوامر (CLI)

```powershell
Html2Pdf.exe examples/sample_slides.html -o deck.pptx --format pptx-hybrid --validate --json --cli
Html2Pdf.exe deck.html --preflight-only --strict --json --cli
Html2Pdf.exe deck.html -o out.pptx --format pptx-hybrid --offline-strict --font-fallback "Tahoma" --slides 1,3-6 --auto-fit --cli
Html2Pdf.exe deck.html -o branded.pptx --format pptx-hybrid --template corporate.pptx --cli
Html2Pdf.exe ./decks -o ./out --batch --format pptx-hybrid --json --cli
Html2Pdf.exe deck.html -o deck.pdf --watch --cli
Html2Pdf.exe --mcp
```

---

## حدود تقنية شفافة («ما الذي يبقى كصورة بديلة؟»)

في الوضع `pptx-hybrid`، يتم حفظ المؤثرات غير المدعومة مباشرة في OOXML كطبقات PNG عالية الدقة (2x) بدلاً من فقدانها:

- مشاهد WebGL ورسوم `<canvas>` البيانية
- مؤثرات CSS مثل `filter` و `backdrop-filter` و `mix-blend-mode`
- أقنعة `mask` و `clip-path` المعقدة والتدرجات الشعاعية/المخروطية متعددة الطبقات
- عناصر `<svg>` المعقدة التي تحتوي على مرشحات أو حركات أو `<foreignObject>` أو أكثر من 120 عنصراً
- **تضمين الخطوط:** غير مدمج لتفادي تضخم الحجم؛ استخدم `--font-fallback` في البيئات غير المتصلة.
- **PDF الأرشيفي:** يضيف `--pdf-archival` بيانات XMP وصفية عبر `pypdf` ولا يُعد شهادة PDF/A-2b رسمية.

## الترخيص

مشروع مفتوح المصدر بموجب رخصة [MIT](LICENSE).
