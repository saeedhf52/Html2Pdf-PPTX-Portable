<div align="center">

<img src="assets/logo.png" alt="شعار Html2Pdf & PPTX Portable" width="112" />

# Html2Pdf & PPTX Portable

**محرك محلي لتصيير وتدقيق وتصدير HTML لمستندات وعروض الذكاء الاصطناعي**

*PDF متجهي دقيق. PowerPoint قابل للتعديل. وضع هجين Hybrid عندما تحتاج كليهما. دعم RTL أصلي. محلي بالكامل.*

*قابل للتعديل حيثما أمكن، ومطابق للمتصفح حيثما لزم.*

[![Windows x64](https://img.shields.io/badge/Platform-Windows%2010%2F11%20x64-0E2533?style=flat-square&logo=windows)](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases)
[![Version 1.2.0](https://img.shields.io/badge/Version-1.2.0-1D7880?style=flat-square)](CHANGELOG.md)
[![Portable Size](https://img.shields.io/badge/CI%20EXE-14.4%20MB-29B6BF?style=flat-square)](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases/tag/v1.2.0)
[![License: MIT](https://img.shields.io/badge/License-MIT-C69A50?style=flat-square)](LICENSE)
[![CI & Release](https://img.shields.io/github/actions/workflow/status/saeedhf52/Html2Pdf-PPTX-Portable/release.yml?style=flat-square&label=Build)](.github/workflows/release.yml)

[English](README.md) · [فارسی](README.fa.md) · **العربية** | [🌐 صفحة المشروع](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/) · [📱 تطبيق الويب (PWA)](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/) · [📐 مواصفات HTML](docs/HTML_AUTHORING_SPEC.md) · [🧭 اختبار RTL](docs/RTL_BENCHMARK.md) · [🤖 مهارة الوكيل](skills/html2pdf-pptx/SKILL.md)

</div>

---

## لماذا Html2Pdf & PPTX Portable؟

ابنِ مستندك أو عرضك التقديمي بلغة HTML/CSS — **وافحصه وصدّره محلياً** إلى ملفات PDF و PowerPoint احترافية دون رفع ملفاتك إلى السحابة أو إرفاق متصفح إضافي:

- **محلي أولاً مع الوضع الصارم دون اتصال (`--offline-strict`):** تبقى ملفات HTML والتقارير المالية والمؤسسية على جهازك مع حظر طلبات `http://` و `https://` الخارجية عبر CDP وتسجيل كل رابط محظور.
- **بدون متصفح مدمج (`14.4 MB` في بناء CI):** يتصل مباشرةً بمتصفح Google Chrome أو Microsoft Edge أو Brave المثبت لديك عبر بروتوكول CDP مع محرك OOXML نقي بلغة Python.
- **محرك مزدوج للشرائح والمستندات:** يكتشف تلقائياً العروض التقديمية (`.slide`) والمستندات المتصلة (`@page` بمقاسات A4/Letter/A3)، مع دعم خفيف لملفات `.md` / `.markdown`.
- **ثلاث استراتيجيات PowerPoint:** **مطابق 1:1** (`pptx-exact`)، **قابل للتعديل** (`pptx-editable`)، والوضع الرائد **الهجين** (`pptx-hybrid`).
- **الفحص المسبق (Preflight) وملاءمة التجاوز (`--auto-fit`):** يرصد التجاوز الرأسي والأفقي والصور التالفة والخطوط غير المحمّلة قبل التصدير، مع إمكانية التصغير الآمن عند الطلب.
- **تدقيق الدقة الصادق (`*.fidelity.json`):** تقرير JSON يوضح نسبة التغطية الأصلية مقابل الصور البديلة مع فصل واضح بين **درجة قابلية التعديل البنيوية** والمقارنة البصرية (`pixel_similarity_score: null`).
- **دعم القوالب المؤسسية (`.pptx`):** حقن الشرائح المولدة في الشريحة الرئيسية وتخطيط قالب الشركة (`--template corporate.pptx`).
- **مختبر لدعم RTL:** مجموعة اختبارات تلقائية من **15 سيناريو للعربية والفارسية والنصوص المختلطة** عبر PDF و Exact و Editable و Hybrid.
- **بيئة جاهزة لوكلاء الذكاء الاصطناعي:** رموز خروج حتمية (`0/1/2/3`)، `--json`، `--batch`، `--watch`، خادم **stdio MCP** محلي (`--mcp` / `html2pdf-mcp`)، `skills/html2pdf-pptx/SKILL.md` و `docs/HTML_AUTHORING_SPEC.md`.

---

## مقارنة استراتيجيات التصدير

| الوضع | الخيار | الدقة البصرية | قابلية التعديل | الأنسب لـ |
| :--- | :--- | :--- | :--- | :--- |
| **Vector PDF** | `--format pdf --render vector` | عالية (متجهي وخطوط أصلية) | نص وروابط قابلة للتحديد والبحث | الأبحاث العلمية والتقارير المطبوعة و `@page A4` |
| **2× Screenshot PDF** | `--format pdf --render screenshot` | مطابقة 100% (2× HiDPI) | صور | العروض الغنية بـ Canvas/WebGL والمرشحات |
| **PowerPoint Exact** | `--format pptx-exact` | مطابقة 100% (2× HiDPI) | ملاحظات المحاضر + روابط نشطة | العروض النهائية المغلقة الحساسة للتنسيق |
| **PowerPoint Editable** | `--format pptx-editable` | جيدة (أشكال وتدرجات أصلية) | نصوص وأشكال وجداول و SVG وصور أصلية | التحرير الكامل وإعادة التنسيق في PowerPoint |
| **PowerPoint Hybrid ★** | `--format pptx-hybrid` | عالية جداً (خلفية مفصولة) | نصوص وجداول و SVG بسيطة وروابط أصلية | عروض الذكاء الاصطناعي الحديثة (Glassmorphism/مخططات) |

---

## خط معالجة المحرك

```text
HTML/CSS أو Markdown
  ← التصيير عبر Chrome/Edge CDP (+ حظر اختياري --offline-strict)
  ← الفحص المسبق Preflight (التجاوز، الصور، الخطوط، --auto-fit اختياري)
  ← استخراج عام لـ DOM و Computed CSS (مستقل عن الفئات الثابتة) → RenderNode IR
  ← مصنف القدرات CapabilityAnalyzer (أصلي / صورة بديلة / خلفية)
  ← التنفيذ:
      أ) عناصر أصلية + بديل PNG انتقائي للتأثيرات غير المدعومة
      ب) فصل الخلفية البصرية بذكاء (إخفاء النصوص والجداول الأصلية مؤقتاً،
         التقاط خلفية PNG عالية الدقة، ثم وضع العناصر القابلة للتحرير فوقها)
  ← منشئ OOXML نقي (+ حقن اختياري في قالب .pptx مؤسسي)
  ← تدقيق الدقة الاختياري (*.fidelity.json)
```

---

## البدء السريع

### الخيار 1: النسخة المحمولة لويندوز (`14.4 MB` في CI — دون الحاجة إلى Python)
1. حمّل `Html2Pdf.exe` من [صفحة الإصدارات](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases/tag/v1.2.0).
2. انقر مرتين لفتح الواجهة ثلاثية اللغات (**العربية / الإنجليزية / الفارسية**)، أو اسحب أي ملف `.html`/`.htm` وأفلته على `Html2Pdf.exe`.

### الخيار 2: التشغيل من الشيفرة المصدرية
```powershell
git clone https://github.com/saeedhf52/Html2Pdf-PPTX-Portable.git
cd Html2Pdf-PPTX-Portable
pip install -r requirements.txt
python src/html2pdf_pptx/app.py
```

### الخيار 3: تطبيق الويب (PWA — macOS / Linux / الجوال)
افتح [saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/). يعمل بالكامل داخل المتصفح لتصدير PDF المباشر، PDF المتجهي للطباعة، PPTX Exact، و PPTX Editable. *(الميزات المعتمدة على CDP مثل `pptx-hybrid` و `--offline-strict` و Preflight/Fidelity Audit والقوالب المؤسسية و `--batch`/`--watch` وخادم MCP تتطلب نسخة سطح المكتب أو CLI.)*

---

## مرجع سطر الأوامر (CLI) ورموز الخروج

```powershell
# الوضع الهجين Hybrid مع تقرير التحقق ومخرجات JSON
Html2Pdf.exe examples/sample_slides.html -o deck.pptx --format pptx-hybrid --validate --json --cli

# فحص مسبق فقط (يعيد رمز الخروج 3 عند وجود أخطاء مع --strict)
Html2Pdf.exe deck.html --preflight-only --strict --json --cli

# وضع صارم دون اتصال + خط بديل عربي + تحديد شرائح + Auto-Fit
Html2Pdf.exe deck.html -o subset.pptx --format pptx-hybrid --offline-strict --font-fallback "Tahoma" --slides 1,3-6 --auto-fit --cli

# استخدام قالب PowerPoint مؤسسي
Html2Pdf.exe deck.html -o branded.pptx --format pptx-hybrid --template corporate.pptx --cli

# معالجة دفعية لمجلد ومراقبة التغييرات المباشرة
Html2Pdf.exe ./decks -o ./out --batch --format pptx-hybrid --json --cli
Html2Pdf.exe deck.html -o deck.pdf --watch --cli

# تحويل ملف Markdown مباشرةً
Html2Pdf.exe slides.md -o slides.pdf --cli
```

| الخيار | القيم / النوع | الافتراضي | الوصف |
| :--- | :--- | :--- | :--- |
| `-o`, `--output` | مسار | `<input>.pdf/.pptx` | مسار ملف الإخراج (أو المجلد مع `--batch`) |
| `--format` | `pdf`, `pptx-exact`, `pptx-editable`, `pptx-hybrid` | تلقائي من `-o` أو `pdf` | صيغة واستراتيجية الإخراج |
| `--mode` | `auto`, `slides`, `document` | `auto` | وضع الشرائح مقابل المستند المتصل `@page` |
| `--render` | `vector`, `screenshot` | `vector` | طريقة تصيير شرائح PDF |
| `--slide-ratio` | `16:9`, `16:10`, `4:3` | `16:9` | نسبة أبعاد الشرائح |
| `--framed` | علم | `false` | الاحتفاظ بالإطار والهوامش الخارجية |
| `--keep-controls` | علم | `false` | إبقاء أزرار التحكم وشريط التقدم |
| `--paper` | `css`, `a4`, `letter`, `a3` | `css` | مقاس الورق في وضع مستند PDF |
| `--margin` | `css`, `default`, `minimal`, `none` | `css` | هوامش الصفحة في وضع مستند PDF |
| `--landscape` | علم | `false` | اتجاه أفقي للمستندات |
| `--scale` | رقم عشري | `2.0` | معامل الدقة للقطات الشاشة و `pptx-exact` |
| `--slides` | نص (مثل `1,3-6,9`) | الكل | مجموعة فرعية من الشرائح (تبدأ من 1) |
| `--auto-fit` | علم | `false` | تصغير آمن للشرائح المتجاوزة |
| `--offline-strict` | علم | `false` | حظر روابط `http/https` الخارجية عبر CDP |
| `--font-fallback` | اسم خط | بدون | خط محلي بديل عند تعذّر خطوط الويب |
| `--template` | مسار `.pptx` | بدون | قالب PowerPoint مؤسسي |
| `--validate` | علم | `false` | إجراء الفحص وحفظ `*.fidelity.json` |
| `--report` | مسار | `<out>.fidelity.json` | مسار مخصص لتقرير JSON |
| `--strict` | علم | `false` | الخروج برمز `3` عند وجود أخطاء فحص |
| `--preflight-only` | علم | `false` | فحص مسبق فقط دون تصدير |
| `--pdf-archival` | علم | `false` | إرفاق بيانات XMP وصفية بملفات PDF |
| `--json` | علم | `false` | طباعة JSON فقط على stdout |
| `--batch` | علم | `false` | تحويل دفعي لمجلد أو نمط glob |
| `--watch` | علم | `false` | مراقبة الملف وإعادة البناء تلقائياً |
| `--mcp` | علم | `false` | تشغيل خادم stdio MCP محلي |
| `--browser` | مسار | تلقائي | مسار مخصص لـ `chrome.exe` أو `msedge.exe` |
| `--lang` | `en`, `fa`, `ar` | لغة النظام / `en` | لغة الواجهة الرسومية |
| `--cli` | علم | `false` | تشغيل صامت عبر سطر الأوامر |

| رمز الخروج | المعنى |
| :--- | :--- |
| `0` | نجاح |
| `1` | خطأ تشغيل أو متصفح أو تحويل |
| `2` | معاملات غير صالحة أو ملف مفقود أو نطاق `--slides` خاطئ |
| `3` | أخطاء فحص/تحقق عند تفعيل `--strict` |

---

## بيئة وكلاء الذكاء الاصطناعي (خادم MCP محلي + `SKILL.md`)

شغّل خادم stdio MCP عبر `Html2Pdf.exe --mcp` أو `python src/html2pdf_pptx/mcp_server.py`.

مثال إعداد JSON لعملاء MCP (مثل Claude Desktop و Cursor و Antigravity):

```json
{
  "mcpServers": {
    "html2pdf-pptx": {
      "command": "C:\\Path\\To\\Html2Pdf.exe",
      "args": ["--mcp"]
    }
  }
}
```

الأدوات المتاحة:
- `preflight_html(html_path, slide_size, offline_strict)` — تشخيص التجاوزات والصور التالفة والخطوط والروابط المحظورة.
- `convert_html(html_path, output_path, format, mode, template, auto_fit, offline_strict, validate, slides, font_fallback)` — التصدير وإرجاع مسار الملف وملخص الدقة.
- `inspect_fidelity(report_path)` — قراءة `*.fidelity.json` لدورة التصحيح الذاتي.

راجع [`skills/html2pdf-pptx/SKILL.md`](skills/html2pdf-pptx/SKILL.md) و [`docs/HTML_AUTHORING_SPEC.md`](docs/HTML_AUTHORING_SPEC.md).

*ملاحظة توافق: تعمل الأداة بشكل مستقل مع مخرجات HTML المولدة عبر ChatGPT و Claude و Gemini و Antigravity و Cursor و GitHub Copilot دون شراكة رسمية ضمنية.*

---

## مجموعة اختبارات RTL التلقائية (15 سيناريو)

راجع [`docs/RTL_BENCHMARK.md`](docs/RTL_BENCHMARK.md). يختبر `tests/test_rtl_benchmark.py` خمسة عشر سيناريو للعربية والفارسية والنصوص المختلطة عبر أوضاع `pdf` و `pptx-exact` و `pptx-editable` و `pptx-hybrid` مع التحقق من بنية XML و `rtl="1"` و `<a:cs>` والجداول `<a:tblPr ... rtl="1"/>` والروابط.

```powershell
python -m unittest discover -s tests -p "test_*.py" -v
```

---

## الأمان والخصوصية والوضع الصارم دون اتصال

يتم التصيير بالكامل محلياً باستخدام ملف تعريف مؤقت لمتصفح Chrome/Edge. لا تُرفع ملفات HTML أو الصور أو البيانات المالية إطلاقاً. عند تفعيل `--offline-strict`، يحظر CDP `Fetch.enable` جميع طلبات `http://` و `https://` الخارجية مع الإبقاء على `file://` و `data:` و `blob:` ويسجل الروابط المحظورة في التقرير.

---

## حدود تقنية شفافة («ما الذي يبقى كصورة بديلة؟»)

في الوضع `pptx-hybrid`، يتم حفظ التأثيرات غير المدعومة مباشرةً في OOXML كطبقات PNG عالية الدقة (2×) أو خلفية مفصولة بدلاً من إسقاطها بصمت:

- مشاهد WebGL ورسوم `<canvas>` البيانية
- مرشحات CSS مثل `filter` و `backdrop-filter` (الزجاج الضبابي)
- أقنعة `mask` / `mask-image` و `clip-path` المعقدة و `mix-blend-mode`
- التدرجات الشعاعية والمخروطية ومتعددة الطبقات
- عناصر `<svg>` المعقدة التي تحتوي على `<filter>` أو `<mask>` أو حركات أو `<foreignObject>` أو أكثر من 120 عنصراً
- تأثيرات الطباعة المتقدمة (`background-clip: text` و `-webkit-text-stroke` وأوضاع الكتابة العمودية)
- **مقياس التشابه البصري:** يُبلّغ عن `pixel_similarity_score` بصدق كقيمة `null` في `*.fidelity.json` لأن PowerPoint المكتبي لا يُشغّل في الخلفية.
- **تضمين الخطوط:** غير مدمج للحفاظ على الحجم الصغير (`14.4 MB`) والتوافق؛ استخدم `--font-fallback` في البيئات غير المتصلة.
- **PDF الأرشيفي:** يضيف `--pdf-archival` بيانات XMP Dublin Core عبر `pypdf` ولا يُعد شهادة PDF/A-2b رسمية.

---

## بنية المستودع

```text
Html2Pdf-PPTX-Portable/
├── src/html2pdf_pptx/
│   ├── app.py                  # واجهة EN/FA/AR والتلميحات ونافذة About و CLI
│   ├── i18n.py                 # حزم الترجمة الإنجليزية والفارسية والعربية
│   ├── cdp_engine.py           # عميل CDP والحظر الصارم دون اتصال
│   ├── render_model.py         # نموذج RenderNode IR المستقل
│   ├── capability_analyzer.py  # مصنف قدرات CSS/SVG/DOM الحتمي
│   ├── dom_extractor.py        # مستخرج DOM و Computed CSS العام
│   ├── hybrid_engine.py        # منسّق الاستراتيجيتين A و B الهجينتين
│   ├── preflight.py            # كشف التجاوزات والصور والخطوط و Auto-Fit
│   ├── pptx_builder.py         # منشئ OOXML نقي (جداول، svgBlip، BiDi)
│   ├── template_loader.py      # حقن قوالب .pptx المؤسسية
│   ├── fidelity.py             # تقارير *.fidelity.json
│   ├── markdown_input.py       # محول Markdown خفيف إلى HTML
│   └── mcp_server.py           # خادم stdio MCP محلي دون تبعيات ثقيلة
├── skills/html2pdf-pptx/       # مهارة جاهزة لوكلاء الذكاء الاصطناعي
├── docs/                       # صفحة المشروع و PWA (/app/) والمواصفات واختبار RTL
├── packaging/                  # ملفات Scoop و Winget
├── tests/                      # اختبارات الوحدة و 11 نموذجاً واختبار RTL
└── build.ps1                   # سكربت بناء الملف المحمول EXE
```

## الترخيص

مشروع مفتوح المصدر بموجب رخصة [MIT](LICENSE).
