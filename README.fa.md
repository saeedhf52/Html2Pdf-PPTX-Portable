<div align="center">

<img src="assets/logo.png" alt="لوگوی Html2Pdf & PPTX Portable" width="112" />

# Html2Pdf & PPTX Portable

**موتور محلی رندر، اعتبارسنجی و خروجی HTML برای اسناد و ارائه‌های هوش مصنوعی**

*PDF دقیق و برداری. PowerPoint قابل ویرایش. حالت ترکیبی Hybrid وقتی هر دو را می‌خواهید. پشتیبانی بومی از RTL. کاملاً محلی.*

*تا جای ممکن قابل ویرایش؛ هر جا لازم باشد دقیقاً مطابق مرورگر.*

[![Windows x64](https://img.shields.io/badge/Platform-Windows%2010%2F11%20x64-0E2533?style=flat-square&logo=windows)](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases)
[![Version 1.2.0](https://img.shields.io/badge/Version-1.2.0-1D7880?style=flat-square)](CHANGELOG.md)
[![License: MIT](https://img.shields.io/badge/License-MIT-C69A50?style=flat-square)](LICENSE)

[🌐 صفحه معرفی](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/) · [📱 نسخه وب (PWA)](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/) · [🇬🇧 English](README.md) · [🇸🇦 العربية](README.ar.md) · [📐 مشخصات HTML](docs/HTML_AUTHORING_SPEC.md) · [🧭 بنچمارک RTL](docs/RTL_BENCHMARK.md) · [🤖 Skill ایجنت](skills/html2pdf-pptx/SKILL.md)

</div>

---

## چرا Html2Pdf & PPTX Portable؟

بسیاری از ابزارهای تبدیل HTML به PDF یا پاورپوینت یا یک مرورگر سنگین همراه خود دارند، یا فایل‌های شما را به سرورهای ابری می‌فرستند، یا در فارسی، عربی و متون دوجهته (RTL/LTR) به مشکل می‌خورند.

**Html2Pdf & PPTX Portable** مستقیماً با **Chrome یا Microsoft Edge نصب‌شده روی سیستم** از طریق پروتکل CDP کار می‌کند و بدون وابستگی سنگین، یک فایل اجرایی سبک و قابل حمل (~۱۵ تا ۲۰ مگابایت) ارائه می‌دهد:

- **محلی‌محور با حالت آفلاین سخت‌گیرانه (`--offline-strict`):** فایل HTML و داده‌های حساس مالی یا سازمانی از سیستم خارج نمی‌شوند. در حالت آفلاین سخت‌گیرانه، درخواست‌های خارجی `http/https` در سطح CDP مسدود و در گزارش ثبت می‌شوند.
- **موتور دوگانه اسلاید و سند:** تشخیص خودکار ارائه‌های اسلایدی (`.slide`) و اسناد/مقالات پیوسته (`@page` A4/Letter/A3)، به‌همراه پشتیبانی سبک از ورودی `.md` (Markdown).
- **سه استراتژی خروجی پاورپوینت:** حالت **دقیق ۱:۱ (`pptx-exact`)**، **لایه‌باز (`pptx-editable`)** و حالت پرچمدار **ترکیبی (`pptx-hybrid`)**.
- **بررسی پیش‌پرواز (Preflight) و Auto-Fit:** پیش از خروجی، سرریز عمودی/افقی، تصاویر خراب و فونت‌های لودنشده را شناسایی می‌کند و در صورت نیاز با `--auto-fit` به‌صورت کنترل‌شده مقیاس را تنظیم می‌کند.
- **گزارش ممیزی وفاداری (`*.fidelity.json`):** پوشش بومی در برابر رستر، فهرست هشدارها و امتیاز شفاف **Structural Editability Score** (بدون ادعای ساختگی مقایسه پیکسلی با پاورپوینت دسکتاپ).
- **پشتیبانی از قالب سازمانی (`.pptx` Template):** تزریق اسلایدهای تولیدشده روی Slide Master و Layout قالب شرکتی (`--template corporate.pptx`).
- **تست‌شده برای فارسی و عربی:** بنچمارک خودکار **۱۵ سناریویی RTL/BiDi** روی هر چهار حالت خروجی با بررسی ساختاری XML.
- **آماده برای ایجنت‌های هوش مصنوعی:** خروجی `--json`، کدهای خروج قطعی (`0/1/2/3`)، سرور محلی **MCP** (`--mcp` / `html2pdf-mcp`) و فایل آماده `skills/html2pdf-pptx/SKILL.md`.

---

## مقایسه حالت‌های خروجی

| حالت خروجی | فلگ CLI | وفاداری بصری | ویرایش‌پذیری | مناسب برای |
| :--- | :--- | :--- | :--- | :--- |
| **Vector PDF** | `--format pdf --render vector` | بالا (برداری و فونت اصلی) | متن و لینک قابل انتخاب | مقالات علمی، گزارش‌های چاپی |
| **Screenshot PDF (2x)** | `--format pdf --render screenshot` | ۱۰۰٪ مطابق مرورگر | تصویری (رستر) | اسلایدهای سنگین با Canvas/WebGL |
| **PowerPoint دقیق ۱:۱** | `--format pptx-exact` | ۱۰۰٪ مطابق مرورگر | یادداشت سخنران + لینک فعال | ارائه‌های نهایی حساس به چیدمان |
| **PowerPoint لایه‌باز** | `--format pptx-editable` | خوب (اشکال و گرادیان بومی) | متن، شکل، جدول و SVG بومی | فایل‌هایی که قرار است دستی ویرایش شوند |
| **PowerPoint ترکیبی ★** | `--format pptx-hybrid` | بسیار بالا (لایه پس‌زمینه دقیق) | متن، جدول، SVG ساده و لینک بومی | ارائه‌های مدرن (Glassmorphism، گرادیان، نمودار) |

---

## معماری موتور

```text
HTML/CSS یا Markdown
  ← رندر با Chrome/Edge CDP (+ امکان مسدودسازی --offline-strict)
  ← بررسی Preflight (سرریز، تصاویر خراب، فونت‌ها، --auto-fit اختیاری)
  ← استخراج عمومی DOM و Computed CSS (مستقل از نام کلاس‌های ثابت) → RenderNode IR
  ← طبقه‌بندی قطعی CapabilityAnalyzer (بومی / رستر / لایه پس‌زمینه)
  ← اجرای استراتژی:
      الف) اشیای بومی + رستر انتخابی برای افکت‌های پشتیبانی‌نشده
      ب) جداسازی هوشمند پس‌زمینه بصری (مخفی‌سازی موقت متن و جداول بومی،
         تصویربرداری دقیق از پس‌زمینه، و چیدمان اشیای قابل ویرایش روی آن)
  ← سازنده خالص OOXML (+ تزریق اختیاری در قالب .pptx سازمانی)
  ← گزارش اختیاری ممیزی وفاداری (*.fidelity.json)
```

---

## شروع سریع و نمونه‌های خط فرمان

```powershell
# خروجی ترکیبی Hybrid همراه با گزارش اعتبارسنجی JSON
Html2Pdf.exe examples/sample_slides.html -o deck.pptx --format pptx-hybrid --validate --json --cli

# بررسی پیش‌پرواز بدون خروجی (در حالت --strict اگر خطایی باشد کد خروج 3 می‌دهد)
Html2Pdf.exe deck.html --preflight-only --strict --json --cli

# حالت آفلاین سخت‌گیرانه + فونت جایگزین فارسی + انتخاب زیرمجموعه اسلاید + Auto-Fit
Html2Pdf.exe deck.html -o out.pptx --format pptx-hybrid --offline-strict --font-fallback "Tahoma" --slides 1,3-6 --auto-fit --cli

# استفاده از قالب سازمانی PowerPoint
Html2Pdf.exe deck.html -o branded.pptx --format pptx-hybrid --template corporate.pptx --cli

# تبدیل گروهی پوشه و حالت Watch
Html2Pdf.exe ./decks -o ./out --batch --format pptx-hybrid --json --cli
Html2Pdf.exe deck.html -o deck.pdf --watch --cli

# اجرای سرور محلی MCP روی stdio
Html2Pdf.exe --mcp
```

---

## محدودیت‌های شفاف («چه مواردی رستر باقی می‌مانند؟»)

برای حفظ صداقت فنی، به‌جای ادعای «ویرایش‌پذیری ۱۰۰٪ برای هر صفحه HTML»، مواردی که در ساختار OOXML پاورپوینت پشتیبانی نمی‌شوند در حالت `pptx-hybrid` به‌صورت آگاهانه با رستر باکیفیت 2x یا لایه پس‌زمینه جداشده حفظ می‌شوند:

- صحنه‌های WebGL و نمودارهای مبتنی بر `<canvas>`
- افکت‌های CSS مانند `filter` و `backdrop-filter` (حالت شیشه‌ای)
- `mask` / `mask-image` و `clip-path`های پیچیده، و `mix-blend-mode`
- گرادیان‌های `radial-gradient`، `conic-gradient` و پس‌زمینه‌های چندلایه
- فایل‌های `<svg>` پیچیده دارای `<filter>`، `<mask>`، انیمیشن، `<foreignObject>` یا بیش از ۱۲۰ المان
- افکت‌های خاص تایپوگرافی مانند `background-clip: text` یا `-webkit-text-stroke`
- **تعبیه فونت (Font Embedding):** برای حفظ سبکی فایل اجرایی و سازگاری بالا، تعبیه باینری فونت درون `.pptx` به‌صورت پیش‌فرض انجام نمی‌شود؛ برای محیط‌های آفلاین از `--font-fallback` استفاده کنید.
- **PDF آرشیوی:** گزینه `--pdf-archival` فراداده XMP استاندارد را به PDF اضافه می‌کند، اما جایگزین گواهی رسمی PDF/A-2b نیست.

---

## اجرای تست‌ها و بنچمارک

```powershell
python -m unittest discover -s tests -p "test_*.py" -v
```

جزئیات بنچمارک ۱۵ سناریویی فارسی و عربی در [`docs/RTL_BENCHMARK.md`](docs/RTL_BENCHMARK.md) و قرارداد نویسندگی HTML در [`docs/HTML_AUTHORING_SPEC.md`](docs/HTML_AUTHORING_SPEC.md) مستند شده است.

## مجوز

منتشرشده تحت مجوز [MIT](LICENSE).
