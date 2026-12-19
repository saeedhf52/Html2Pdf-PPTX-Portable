<div align="center">

<img src="assets/logo.png" alt="لوگوی Html2Pdf & PPTX Portable" width="112" />

# Html2Pdf & PPTX Portable

**موتور محلی رندر، اعتبارسنجی و خروجی HTML برای اسناد و ارائه‌های هوش مصنوعی**

*PDF برداری و دقیق. PowerPoint قابل ویرایش. حالت ترکیبی Hybrid وقتی هر دو را می‌خواهید. پشتیبانی بومی RTL. کاملاً محلی.*

*تا جای ممکن قابل ویرایش؛ هر جا لازم باشد دقیقاً مطابق مرورگر.*

[![Windows x64](https://img.shields.io/badge/Platform-Windows%2010%2F11%20x64-0E2533?style=flat-square&logo=windows)](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases)
[![Version 1.2.0](https://img.shields.io/badge/Version-1.2.0-1D7880?style=flat-square)](CHANGELOG.md)
[![Portable Size](https://img.shields.io/badge/CI%20EXE-14.4%20MB-29B6BF?style=flat-square)](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases/tag/v1.2.0)
[![License: MIT](https://img.shields.io/badge/License-MIT-C69A50?style=flat-square)](LICENSE)
[![CI & Release](https://img.shields.io/github/actions/workflow/status/saeedhf52/Html2Pdf-PPTX-Portable/release.yml?style=flat-square&label=Build)](.github/workflows/release.yml)

[English](README.md) · **فارسی** · [العربية](README.ar.md) | [🌐 صفحه معرفی](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/) · [📱 نسخه وب (PWA)](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/) · [📐 مشخصات HTML](docs/HTML_AUTHORING_SPEC.md) · [🧭 بنچمارک RTL](docs/RTL_BENCHMARK.md) · [🤖 Skill ایجنت](skills/html2pdf-pptx/SKILL.md)

</div>

---

## چرا Html2Pdf & PPTX Portable؟

به‌جای درگیری با مرورگرهای همراه سنگین یا ارسال فایل‌های حساس به سرویس‌های ابری، سند یا ارائه خود را با HTML/CSS بسازید و **به‌صورت کاملاً محلی** پیش‌پرواز، اعتبارسنجی و به PDF یا PowerPoint حرفه‌ای تبدیل کنید:

- **محلی‌محور با حالت آفلاین سخت‌گیرانه (`--offline-strict`):** فایل HTML و گزارش‌های مالی یا سازمانی از سیستم خارج نمی‌شوند. در این حالت، درخواست‌های خارجی `http://` و `https://` در سطح CDP مسدود و در گزارش ثبت می‌شوند.
- **بدون مرورگر همراه (`14.4 MB` در بیلد CI):** مستقیماً به Google Chrome، Microsoft Edge یا Brave نصب‌شده روی سیستم وصل می‌شود و خروجی OOXML را با پایتون خالص می‌سازد.
- **موتور دوگانه اسلاید و سند:** تشخیص خودکار ارائه‌های اسلایدی (`.slide`) و اسناد پیوسته (`@page` در ابعاد A4/Letter/A3)، به‌همراه ورودی سبک `.md` / `.markdown`.
- **سه استراتژی خروجی PowerPoint:** **دقیق ۱:۱** (`pptx-exact`)، **لایه‌باز** (`pptx-editable`) و حالت پرچمدار **ترکیبی** (`pptx-hybrid`).
- **بررسی پیش‌پرواز (Preflight) و Auto-Fit:** شناسایی سرریز اسلاید، تصاویر خراب و فونت‌های بارگذاری‌نشده قبل از خروجی، همراه با مقیاس‌بندی کنترل‌شده با `--auto-fit`.
- **گزارش ممیزی وفاداری (`*.fidelity.json`):** آمار دقیق پوشش بومی و رستر، فهرست هشدارها و امتیاز شفاف **Structural Editability Score** (با `pixel_similarity_score: null`).
- **قالب سازمانی `.pptx`:** تزریق تمیز اسلایدهای تولیدشده روی Slide Master و Layout قالب شرکتی (`--template corporate.pptx`).
- **تست‌شده برای فارسی و عربی:** بنچمارک خودکار **۱۵ سناریویی RTL/BiDi** روی هر چهار حالت خروجی با بررسی ساختاری XML.
- **اکوسیستم آماده برای ایجنت‌های هوش مصنوعی:** کدهای خروج قطعی (`0/1/2/3`)، `--json`، `--batch`، `--watch`، سرور محلی **stdio MCP** (`--mcp` / `html2pdf-mcp`)، `skills/html2pdf-pptx/SKILL.md` و `docs/HTML_AUTHORING_SPEC.md`.

---

## مقایسه حالت‌های خروجی

| حالت خروجی | فلگ CLI | وفاداری بصری | ویرایش‌پذیری | مناسب برای |
| :--- | :--- | :--- | :--- | :--- |
| **Vector PDF** | `--format pdf --render vector` | بالا (برداری و فونت اصلی) | متن و پیوند قابل انتخاب و جست‌وجو | مقالات علمی، پایان‌نامه و گزارش‌های چاپی |
| **2× Screenshot PDF** | `--format pdf --render screenshot` | ۱۰۰٪ مطابق مرورگر (2×) | تصویری (رستر) | اسلایدهای سنگین با Canvas/WebGL/فیلتر |
| **PowerPoint دقیق ۱:۱** | `--format pptx-exact` | ۱۰۰٪ مطابق مرورگر (2×) | یادداشت سخنران + پیوندهای فعال | ارائه‌های نهایی حساس به چیدمان |
| **PowerPoint لایه‌باز** | `--format pptx-editable` | خوب (اشکال و گرادیان بومی) | متن، شکل، جدول، SVG و تصویر بومی | فایل‌هایی که باید دستی بازطراحی شوند |
| **PowerPoint ترکیبی ★** | `--format pptx-hybrid` | بسیار بالا (پس‌زمینه جداشده) | متن، جدول، SVG ساده و پیوند بومی | ارائه‌های مدرن هوش مصنوعی (Glassmorphism و نمودار) |

---

## معماری موتور

```text
HTML/CSS یا Markdown
  ← رندر با Chrome/Edge CDP (+ مسدودسازی اختیاری --offline-strict)
  ← بررسی Preflight (سرریز، تصاویر خراب، فونت‌ها، --auto-fit اختیاری)
  ← استخراج عمومی DOM و Computed CSS (مستقل از کلاس‌های ثابت) → RenderNode IR
  ← طبقه‌بندی قطعی CapabilityAnalyzer (بومی / رستر / لایه پس‌زمینه)
  ← اجرای استراتژی:
      الف) اشیای بومی + رستر انتخابی برای افکت‌های پشتیبانی‌نشده
      ب) جداسازی هوشمند پس‌زمینه بصری (مخفی‌سازی موقت متن و جداول بومی،
         تصویربرداری دقیق PNG از پس‌زمینه و قرار دادن اشیای قابل ویرایش روی آن)
  ← سازنده خالص OOXML (+ تزریق اختیاری در قالب .pptx سازمانی)
  ← گزارش اختیاری ممیزی وفاداری (*.fidelity.json)
```

---

## شروع سریع

### روش ۱: فایل اجرایی پرتابل ویندوز (`14.4 MB` در CI — بدون نیاز به پایتون)
1. فایل `Html2Pdf.exe` را از [صفحه Releases](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases/tag/v1.2.0) دانلود کنید.
2. برای اجرای رابط گرافیکی سه‌زبانه (**فارسی / انگلیسی / عربی**) دو بار کلیک کنید، یا فایل `.html`/`.htm` را مستقیماً روی `Html2Pdf.exe` بکشید و رها کنید.

### روش ۲: اجرا از سورس
```powershell
git clone https://github.com/saeedhf52/Html2Pdf-PPTX-Portable.git
cd Html2Pdf-PPTX-Portable
pip install -r requirements.txt
python src/html2pdf_pptx/app.py
```

### روش ۳: نسخه وب (PWA — مک، لینوکس و موبایل)
آدرس [saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/) را باز کنید. تبدیل PDF مستقیم، PDF برداری، PPTX دقیق و PPTX لایه‌باز کاملاً درون مرورگر انجام می‌شود. *(قابلیت‌های مبتنی بر CDP مثل `pptx-hybrid`، `--offline-strict`، Preflight/Fidelity Audit، قالب `.pptx`، `--batch`/`--watch` و MCP نیازمند نسخه دسکتاپ/CLI هستند.)*

---

## مرجع کامل خط فرمان (CLI) و کدهای خروج

```powershell
# خروجی ترکیبی Hybrid همراه با گزارش اعتبارسنجی و JSON
Html2Pdf.exe examples/sample_slides.html -o deck.pptx --format pptx-hybrid --validate --json --cli

# فقط بررسی پیش‌پرواز (در حالت --strict با خطا کد خروج 3 می‌دهد)
Html2Pdf.exe deck.html --preflight-only --strict --json --cli

# حالت آفلاین سخت‌گیرانه + فونت جایگزین فارسی + انتخاب اسلاید + Auto-Fit
Html2Pdf.exe deck.html -o subset.pptx --format pptx-hybrid --offline-strict --font-fallback "Tahoma" --slides 1,3-6 --auto-fit --cli

# تزریق در قالب پاورپوینت سازمانی
Html2Pdf.exe deck.html -o branded.pptx --format pptx-hybrid --template corporate.pptx --cli

# تبدیل گروهی پوشه و حالت Watch زنده
Html2Pdf.exe ./decks -o ./out --batch --format pptx-hybrid --json --cli
Html2Pdf.exe deck.html -o deck.pdf --watch --cli

# تبدیل مستقیم فایل Markdown
Html2Pdf.exe slides.md -o slides.pdf --cli
```

| فلگ | مقادیر / نوع | پیش‌فرض | توضیح |
| :--- | :--- | :--- | :--- |
| `-o`, `--output` | مسیر | `<input>.pdf/.pptx` | مسیر فایل خروجی (یا پوشه خروجی در `--batch`) |
| `--format` | `pdf`, `pptx-exact`, `pptx-editable`, `pptx-hybrid` | از پسوند `-o` یا `pdf` | فرمت و استراتژی خروجی |
| `--mode` | `auto`, `slides`, `document` | `auto` | تشخیص ارائه اسلایدی یا سند پیوسته `@page` |
| `--render` | `vector`, `screenshot` | `vector` | روش رندر اسلاید در حالت PDF |
| `--slide-ratio` | `16:9`, `16:10`, `4:3` | `16:9` | نسبت تصویر اسلایدها |
| `--framed` | فلگ | `false` | حفظ حاشیه و کادر بیرونی اسلاید |
| `--keep-controls` | فلگ | `false` | نگه‌داشتن دکمه‌های کنترل و نوار پیشرفت |
| `--paper` | `css`, `a4`, `letter`, `a3` | `css` | اندازه کاغذ در حالت سند PDF |
| `--margin` | `css`, `default`, `minimal`, `none` | `css` | حاشیه صفحه در حالت سند PDF |
| `--landscape` | فلگ | `false` | صفحه‌بندی افقی برای اسناد |
| `--scale` | عدد اعشاری | `2.0` | ضریب مقیاس برای اسکرین‌شات و `pptx-exact` |
| `--slides` | رشته (مثل `1,3-6,9`) | همه | انتخاب زیرمجموعه‌ای از اسلایدها |
| `--auto-fit` | فلگ | `false` | کوچک‌سازی ایمن اسلایدهای دارای سرریز |
| `--offline-strict` | فلگ | `false` | مسدودسازی `http/https` خارجی در سطح CDP |
| `--font-fallback` | نام فونت | ندارد | فونت جایگزین محلی برای متون RTL آفلاین |
| `--template` | مسیر `.pptx` | ندارد | قالب سازمانی برای Slide Master و Layout |
| `--validate` | فلگ | `false` | بررسی پیش‌پرواز و ذخیره `*.fidelity.json` |
| `--report` | مسیر | `<out>.fidelity.json` | مسیر دلخواه فایل گزارش JSON |
| `--strict` | فلگ | `false` | خروج با کد `3` در صورت وجود خطای Preflight |
| `--preflight-only` | فلگ | `false` | فقط بررسی پیش‌پرواز بدون تولید خروجی |
| `--pdf-archival` | فلگ | `false` | افزودن فراداده XMP به فایل PDF |
| `--json` | فلگ | `false` | چاپ خروجی JSON خالص روی stdout |
| `--batch` | فلگ | `false` | تبدیل گروهی پوشه یا الگوی glob |
| `--watch` | فلگ | `false` | پایش تغییر فایل و بازسازی خودکار |
| `--mcp` | فلگ | `false` | اجرای سرور محلی stdio MCP |
| `--browser` | مسیر | خودکار | مسیر سفارشی `chrome.exe` یا `msedge.exe` |
| `--lang` | `en`, `fa`, `ar` | زبان سیستم / `en` | زبان رابط گرافیکی |
| `--cli` | فلگ | `false` | اجرا در حالت خط فرمان بدون پنجره |

| کد خروج | معنی |
| :--- | :--- |
| `0` | موفقیت |
| `1` | خطای زمان اجرا، مرورگر یا تبدیل |
| `2` | آرگومان نامعتبر، فایل ناموجود یا بازه `--slides` نادرست |
| `3` | وجود خطای Preflight یا اعتبارسنجی همراه با `--strict` |

---

## اکوسیستم ایجنت‌های هوش مصنوعی (MCP محلی و `SKILL.md`)

سرور سبک stdio MCP را با `Html2Pdf.exe --mcp` یا `python src/html2pdf_pptx/mcp_server.py` اجرا کنید.

نمونه پیکربندی JSON برای کلاینت‌های MCP (مانند Claude Desktop، Cursor یا Antigravity):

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

ابزارهای ارائه‌شده:
- `preflight_html(html_path, slide_size, offline_strict)` — گزارش سرریز، تصاویر خراب، فونت‌ها و URLهای مسدودشده.
- `convert_html(html_path, output_path, format, mode, template, auto_fit, offline_strict, validate, slides, font_fallback)` — تبدیل و برگرداندن مسیر فایل + خلاصه وفاداری.
- `inspect_fidelity(report_path)` — خواندن `*.fidelity.json` برای اصلاح خودکار HTML توسط ایجنت.

مستندات مرتبط: [`skills/html2pdf-pptx/SKILL.md`](skills/html2pdf-pptx/SKILL.md) و [`docs/HTML_AUTHORING_SPEC.md`](docs/HTML_AUTHORING_SPEC.md).

*نکته سازگاری: این ابزار به‌طور مستقل با خروجی‌های HTML تولیدشده توسط ChatGPT، Claude، Gemini، Antigravity، Cursor و GitHub Copilot سازگار است و به معنای همکاری رسمی با این شرکت‌ها نیست.*

---

## بنچمارک خودکار ۱۵ سناریویی RTL

جزئیات کامل در [`docs/RTL_BENCHMARK.md`](docs/RTL_BENCHMARK.md) ثبت شده است. تست `tests/test_rtl_benchmark.py` هر ۱۵ سناریوی فارسی، عربی و متن ترکیبی دوجهته را روی چهار حالت `pdf` (برداری)، `pptx-exact`، `pptx-editable` و `pptx-hybrid` اجرا و از نظر ساختار XML، ویژگی `rtl="1"`، اتصال `<a:cs>`، جداول `<a:tblPr ... rtl="1"/>` و لینک‌ها بررسی می‌کند.

```powershell
python -m unittest discover -s tests -p "test_*.py" -v
```

---

## امنیت، حریم خصوصی و حالت آفلاین سخت‌گیرانه

تمام مراحل رندر به‌صورت محلی روی دستگاه شما و داخل پروفایل موقت Chrome/Edge انجام می‌شود. هیچ فایل HTML، تصویر یا داده حساسی به بیرون ارسال نمی‌شود. با فعال‌کردن `--offline-strict`، درخواست‌های خارجی `http://` و `https://` در سطح CDP مسدود می‌شوند و تنها منابع `file://`، `data:` و `blob:` مجاز می‌مانند.

---

## محدودیت‌های شفاف («چه مواردی رستر باقی می‌مانند؟»)

به‌جای ادعای غیرواقعی «ویرایش‌پذیری ۱۰۰٪ برای هر HTML»، در حالت `pptx-hybrid` افکت‌هایی که در OOXML پاورپوینت قابل بازنمایی دقیق نیستند به‌صورت PNG باکیفیت 2× یا لایه پس‌زمینه جداشده حفظ می‌شوند:

- صحنه‌های WebGL و نمودارهای مبتنی بر `<canvas>`
- افکت‌های CSS مانند `filter` و `backdrop-filter` (حالت شیشه‌ای)
- `mask` / `mask-image`، `clip-path`های پیچیده و `mix-blend-mode`
- گرادیان‌های `radial-gradient`، `conic-gradient` و پس‌زمینه‌های چندلایه
- فایل‌های `<svg>` پیچیده دارای `<filter>`، `<mask>`، انیمیشن، `<foreignObject>` یا بیش از ۱۲۰ المان
- افکت‌های تایپوگرافی خاص (`background-clip: text`، `-webkit-text-stroke` و حالت نوشتاری عمودی)
- **امتیاز تشابه پیکسلی:** مقدار `pixel_similarity_score` در گزارش `*.fidelity.json` صادقانه `null` است، چون پاورپوینت دسکتاپ برای رندر مجدد در پس‌زمینه اجرا نمی‌شود.
- **تعبیه فونت:** برای حفظ حجم کم (`14.4 MB`) و سازگاری با آفیس، تعبیه باینری فونت انجام نمی‌شود؛ برای محیط آفلاین از `--font-fallback` استفاده کنید.
- **PDF آرشیوی:** گزینه `--pdf-archival` فقط فراداده XMP Dublin Core را از طریق `pypdf` اضافه می‌کند و گواهی رسمی PDF/A-2b نیست.

---

## ساختار مخزن

```text
Html2Pdf-PPTX-Portable/
├── src/html2pdf_pptx/
│   ├── app.py                  # رابط گرافیکی EN/FA/AR، تولتیپ، About و خط فرمان
│   ├── i18n.py                 # بسته‌های ترجمه انگلیسی، فارسی و عربی
│   ├── cdp_engine.py           # کلاینت CDP، مسدودسازی آفلاین و خط لوله تبدیل
│   ├── render_model.py         # مدل میانی مستقل RenderNode IR
│   ├── capability_analyzer.py  # طبقه‌بند قطعی قابلیت‌های CSS/SVG/DOM
│   ├── dom_extractor.py        # استخراج‌کننده عمومی DOM و Computed CSS
│   ├── hybrid_engine.py        # ارکستراتور استراتژی A و B (پس‌زمینه جداشده)
│   ├── preflight.py            # تشخیص سرریز، تصویر خراب، فونت و Auto-Fit
│   ├── pptx_builder.py         # سازنده خالص OOXML (جداول، svgBlip، BiDi)
│   ├── template_loader.py      # تزریق قالب سازمانی .pptx و Slide Master
│   ├── fidelity.py             # تولید و خواندن گزارش *.fidelity.json
│   ├── markdown_input.py       # مبدل سبک Markdown به HTML
│   └── mcp_server.py           # سرور محلی stdio MCP بدون وابستگی اضافه
├── skills/html2pdf-pptx/       # مهارت آماده برای ایجنت‌های هوش مصنوعی
├── docs/                       # صفحه معرفی، PWA (/app/)، مشخصات HTML و بنچمارک RTL
├── packaging/                  # مانیفست‌های Scoop و Winget
├── tests/                      # تست‌های واحد، ۱۱ Fixture و بنچمارک ۱۵ سناریویی RTL
└── build.ps1                   # اسکریپت بیلد فایل پرتابل EXE
```

## مجوز

منتشرشده تحت مجوز [MIT](LICENSE).
