# Promotion & Launch Kit — Html2Pdf & PPTX Portable

All copy below is ready to publish after your `v1.1.0` GitHub Release is live at:
`https://github.com/saeedhf52/Html2Pdf-PPTX-Portable`

---

## 1. Hacker News (`Show HN`)

**Title:**
`Show HN: A ~19.7MB Windows HTML-to-PDF and Editable PPTX converter using existing Chrome/Edge CDP`

**Text / First Comment:**
> Hi HN! I built **Html2Pdf & PPTX Portable**, a lightweight standalone Windows tool (~19.7 MB) that converts HTML slide decks and articles into:
> - **Vector PDF** (selectable text, clickable hyperlinks, `@page` CSS aware) & **2x Screenshot PDF**
> - **PowerPoint Exact 1:1 (`.pptx`)** (pixel-identical slides + auto-extracted Speaker Notes + transparent clickable link hotspots)
> - **PowerPoint Editable (`.pptx`)** (native shapes, gradients, cropped `object-fit: cover` images, and bidirectional RTL/LTR textboxes)
>
> Instead of bundling a ~150 MB Chromium binary or Playwright/LibreOffice, it drives your already-installed `chrome.exe` or `msedge.exe` directly over the Chrome DevTools Protocol (CDP) via `websockets` and generates `.pptx` archives with a zero-dependency pure-Python OOXML builder (`pptx_builder.py`).
>
> Built with full English, Persian, and Arabic UI support (live LTR/RTL mirroring). MIT licensed. Feedback and PRs welcome!
>
> Repo: https://github.com/saeedhf52/Html2Pdf-PPTX-Portable

---

## 2. Reddit Posts (`r/opensource`, `r/Python`, `r/webdev`, `r/windows`)

**Title (`r/Python` / `r/opensource`):**
`I built a ~19.7 MB portable Windows HTML-to-PDF & PowerPoint (.pptx) converter in Python using existing Chrome/Edge CDP + pure-Python OOXML (no Chromium bundle, no python-pptx)`

**Body:**
> Most HTML-to-PDF/PPTX workflows either ship a 150 MB Chromium binary or break web fonts, CSS gradients, and RTL (Arabic/Persian) text.
>
> **Html2Pdf & PPTX Portable** connects directly to the Chrome or Edge already installed on Windows over CDP and supports:
> 1. **Auto-detection:** Steps through `.slide` decks (hiding controls/progress bars) or paginates continuous `@page` CSS articles.
> 2. **4 Export Modes:** Vector PDF, 2x HiDPI Screenshot PDF, Exact 1:1 PPTX (with Speaker Notes + clickable links), and Editable PPTX (native shapes + cropped images + bidirectional textboxes).
> 3. **Zero bloated dependencies:** Only `pypdf` and `websockets` at runtime; `.pptx` generation is pure Python (`zipfile` + OOXML).
> 4. **Trilingual UI:** Live switch between English, Persian, and Arabic (with automatic LTR/RTL layout mirroring), plus Drag & Drop and CLI.
>
> Source & portable `.exe` (MIT): https://github.com/saeedhf52/Html2Pdf-PPTX-Portable

---

## 3. Dev.to / Hashnode Technical Article Outline

**Title:** `How I Built a 19MB Portable HTML-to-PDF & Editable PPTX Converter Without Playwright or LibreOffice`  
**Tags:** `#python`, `#opensource`, `#windows`, `#pdf`, `#powerpoint`

**Sections:**
1. **The Problem:** Why `wkhtmltopdf`, WeasyPrint, and bundled Chromium fail on modern CSS (`clamp`, `grid`, `linear-gradient`) or bloat binaries to 150+ MB.
2. **Driving Pre-Installed Edge/Chrome via Raw CDP:** Launching `--headless=new --remote-debugging-port=0`, reading `DevToolsActivePort`, waiting for `document.fonts.ready` & images, and calling `Page.printToPDF` / `Page.captureScreenshot`.
3. **Pure-Python OOXML (`.pptx`) Without `lxml` or `Pillow`:** Generating `[Content_Types].xml`, relationships, shapes, gradients, cropped `clip` images, speaker notes, and `<a:pPr rtl="1">` + per-run `lang="fa-IR"`/`lang="en-US"` for clean mixed RTL/LTR citations.
4. **Shipping as a Standard ~19.7 MB Windows `.exe`:** Hybrid BMP+PNG multi-resolution ICO, VersionInfo PE metadata, and GitHub Actions CI.

---

## 4. Social Media Posts (LinkedIn / X / Telegram)

### English (X / LinkedIn)
> Just open-sourced **Html2Pdf & PPTX Portable** (MIT) 🚀
> Convert HTML slide decks & articles into **Vector PDF**, **2x Screenshot PDF**, **Exact 1:1 PowerPoint**, or **Editable PowerPoint (.pptx)** in a single ~19.7 MB Windows `.exe` — no 150MB Chromium download, full web-font & RTL/LTR support (EN / FA / AR).
> ⭐ GitHub: https://github.com/saeedhf52/Html2Pdf-PPTX-Portable

### فارسی (لینکدین / تلگرام)
> پروژه متن‌باز **Html2Pdf & PPTX Portable** منتشر شد! 🚀
> ابزار رایگان، سبک (حدود ۱۹.۷ مگابایت) و قابل حمل ویندوز برای تبدیل دقیق ارائه‌های HTML و مقالات به **PDF برداری/تصویری** و **PowerPoint** (هر دو حالت دقیق ۱:۱ با یادداشت سخنران و لایه‌باز قابل ویرایش) — بدون نیاز به دانلود مرورگر اضافه و با پشتیبانی کامل از زبان فارسی، عربی و انگلیسی (RTL/LTR).
> ⭐ گیت‌هاب: https://github.com/saeedhf52/Html2Pdf-PPTX-Portable

### العربية (LinkedIn / X / Telegram)
> تم إطلاق المشروع مفتوح المصدر **Html2Pdf & PPTX Portable** 🚀
> أداة ويندوز خفيفة ومحمولة (~19.7 ميجابايت) لتحويل العروض التقديمية والمقالات المكتوبة بـ HTML إلى **PDF متجهي** و **PowerPoint (.pptx)** (مطابق 1:1 أو قابل للتعديل بالكامل) عبر Chrome/Edge الموجود على نظامك — بدعم كامل للغة العربية والفارسية والإنجليزية (RTL/LTR).
> ⭐ GitHub: https://github.com/saeedhf52/Html2Pdf-PPTX-Portable

---

## 5. Package Manager Submissions (Scoop & Winget)

Manifests are already prepared in `packaging/`:
- **Scoop:** `packaging/scoop/html2pdf-pptx-portable.json` (can be hosted in your own `scoop-bucket` or submitted to `ScoopInstaller/Extras`).
- **Winget:** `packaging/winget/SaeedHf52.Html2Pdf*.yaml` — validate and submit to `microsoft/winget-pkgs` using:
  ```powershell
  winget validate --manifest packaging\winget\
  ```

---

## 6. Awesome Lists & AlternativeTo

- **Awesome Python / Awesome Windows PR line:**
  ```markdown
  - [Html2Pdf & PPTX Portable](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable) - Lightweight Windows HTML-to-PDF and PowerPoint (.pptx) converter powered by pre-installed Chrome/Edge over CDP.
  ```
- **AlternativeTo.net:** Submit under category *Office & Productivity / PDF* as an open-source lightweight alternative to `wkhtmltopdf`, `Puppeteer`, and `WeasyPrint` with native `.pptx` export.
