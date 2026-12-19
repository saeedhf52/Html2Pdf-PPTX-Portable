<div dir="rtl">

<div align="center">

<img src="assets/logo.png" alt="لوگوی Html2Pdf & PPTX Portable" width="110" />

# Html2Pdf & PPTX Portable

**ابزار سبک، سریع و قابل حمل ویندوزی برای تبدیل فایل‌های HTML (ارائه‌های اسلایدی و مقالات) به PDF و PowerPoint (`.pptx`) با کیفیت بالا — بدون نیاز به دانلود مرورگر اضافه.**

[📱 نسخه وب و موبایل (PWA)](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/?lang=fa) · [🌐 صفحه معرفی پروژه (Landing Page)](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/?lang=fa) · [🇬🇧 English README](README.md) · [🇸🇦 العربية (Arabic README)](README.ar.md)

</div>

---

## ✨ ویژگی‌های کلیدی

- **بدون نیاز به نصب یا دانلود Chromium:** به‌صورت خودکار از `Google Chrome` یا `Microsoft Edge` نصب‌شده روی ویندوز (از طریق پروتکل CDP) استفاده می‌کند.
- **پشتیبانی کامل از فارسی (RTL) و فونت‌های وب:** پیش از ثبت هر اسلاید، منتظر بارگذاری کامل فونت‌ها (`document.fonts.ready`) و تمام تصاویر می‌ماند.
- **تشخیص خودکار اسلاید یا مقاله:** ارائه‌های دارای `.slide` را اسلاید به اسلاید و مقالات متنی را بر اساس قوانین `@page` (مانند A4) صفحه‌بندی می‌کند.
- **دو حالت خروجی PDF:**
  - **برداری (`vector`):** متن قابل انتخاب و جستجو + لینک‌های فعال.
  - **اسکرین‌شات (`screenshot`):** خروجی تصویری دقیق با وضوح `2x`.
- **دو حالت خروجی پاورپوینت (`.pptx`) با موتور خالص OOXML:**
  - **`pptx-exact`:** ظاهر ۱۰۰٪ مشابه مرورگر + استخراج خودکار متن به یادداشت سخنران (Speaker Notes) + نقاط کلیک‌پذیر شفاف روی لینک‌ها.
  - **`pptx-editable`:** بازسازی اشکال، پس‌زمینه‌های گرادیانی، تصاویر برش‌خورده (`object-fit: cover`) و باکس‌های متنی دوجهته RTL/LTR قابل ویرایش در PowerPoint.
- **سه روش اجرا:** رابط گرافیکی مدرن، رها کردن فایل روی آیکون برنامه (Drag & Drop) و خط فرمان (CLI).

<div align="center">
  <img src="assets/demo.gif" alt="نمایش عملکرد Html2Pdf & PPTX Portable" width="680" />
</div>

---

## 🚀 شروع سریع

### ۱. استفاده از فایل اجرایی آماده (`.exe`)
1. فایل `Html2Pdf.exe` را از بخش [Releases](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases) دانلود کنید.
2. روی `Html2Pdf.exe` دوبار کلیک کنید یا فایل `.html` / `.htm` خود را مستقیم روی آن بکشید و رها کنید.

### ۲. اجرا از روی سورس کد
```powershell
git clone https://github.com/saeedhf52/Html2Pdf-PPTX-Portable.git
cd Html2Pdf-PPTX-Portable
pip install -r requirements.txt
python src/html2pdf_pptx/app.py
```

---

## ⌨️ نمونه دستورات خط فرمان (CLI)

```powershell
# تبدیل ارائه به PDF برداری (هر اسلاید یک صفحه ۱۶:۹)
Html2Pdf.exe examples/sample_slides.html -o presentation.pdf --cli

# تبدیل ارائه به PDF اسکرین‌شاتی 2x
Html2Pdf.exe examples/sample_slides.html -o presentation_2x.pdf --render screenshot --cli

# تبدیل به پاورپوینت دقیق ۱:۱ همراه با یادداشت سخنران و لینک‌های فعال
Html2Pdf.exe examples/sample_slides.html -o presentation.pptx --format pptx-exact --cli

# تبدیل به پاورپوینت لایه‌باز و قابل ویرایش
Html2Pdf.exe examples/sample_slides.html -o presentation_edit.pptx --format pptx-editable --cli

# تبدیل مقاله HTML به PDF صفحه‌بندی‌شده A4
Html2Pdf.exe examples/sample_article.html -o article.pdf --cli
```

---

## 🛠️ ساخت فایل `.exe` از سورس

```powershell
pip install -r requirements.txt pyinstaller
.\build.ps1
```

فایل خروجی در مسیر `dist\Html2Pdf.exe` ایجاد خواهد شد.

---

## 📄 مجوز انتشار

این پروژه تحت مجوز متن‌باز [MIT License](LICENSE) منتشر شده است.

</div>
