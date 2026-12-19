"""Internationalization strings and locale helpers for Html2Pdf & PPTX Portable (en, fa, ar)."""

from __future__ import annotations

import ctypes
import os

LANG_META = {
    "en": {"label": "English", "short": "EN", "rtl": False, "font": "Segoe UI"},
    "fa": {"label": "فارسی", "short": "FA", "rtl": True, "font": "Tahoma"},
    "ar": {"label": "العربية", "short": "AR", "rtl": True, "font": "Tahoma"},
}

STRINGS: dict[str, dict[str, str]] = {
    "en": {
        "window_title": "Html2Pdf & PPTX Portable — HTML to PDF & PowerPoint Converter",
        "header_title": "Html2Pdf & PPTX Portable",
        "header_sub": "Fast, pixel-accurate HTML slide & article converter powered by Chrome / Edge",
        "about_btn": "About",
        "browser_checking": "Checking browser...",
        "browser_ready": "● Ready: {name}",
        "browser_missing": "● Browser not found",
        "drop_title": "Click to choose an HTML file",
        "drop_sub": "Supports interactive .slide decks & continuous articles · Drag & drop onto the EXE",
        "drop_loaded_slides": "✓ {name} — {count}-slide presentation",
        "drop_loaded_doc": "✓ {name} — HTML document",
        "drop_loaded_sub": "{title} · {size} KB (click to change file)",
        "lbl_input": "Input HTML",
        "lbl_output": "Output File",
        "lbl_browser": "Render Engine",
        "btn_browse_in": "Browse",
        "btn_browse_out": "Save As",
        "btn_browse_br": "Select",
        "section_format": "Output Format",
        "fmt_selected": "✓ Selected",
        "fmt_pdf_title": "Standard PDF",
        "fmt_pdf_desc": "Print-ready vector PDF (selectable text) or 2x screenshot PDF",
        "fmt_pptx_exact_title": "PowerPoint Exact 1:1",
        "fmt_pptx_exact_desc": "100% identical to browser + Speaker Notes + clickable links",
        "fmt_pptx_edit_title": "PowerPoint Editable",
        "fmt_pptx_edit_desc": "Native shapes, cropped images & editable RTL/LTR textboxes",
        "section_mode": "Page Detection Mode",
        "mode_auto": "Auto-detect (slides or document)",
        "mode_slides": "Presentation slides (one .slide per page)",
        "mode_doc": "Continuous article / document",
        "section_slide_opts": "Slide Options",
        "lbl_ratio": "Aspect Ratio:",
        "chk_fullbleed": "Full-bleed (remove outer frame & shadow)",
        "chk_hide_ctrl": "Hide presentation controls & progress bar",
        "section_pdf_render": "PDF Slide Render Method",
        "render_vector": "Vector (selectable text & links · recommended)",
        "render_shot": "High-DPI 2x Screenshot (pixel-exact image)",
        "section_doc_opts": "Document PDF Settings",
        "lbl_paper": "Paper:",
        "lbl_margin": "Margin:",
        "chk_landscape": "Landscape orientation",
        "status_ready": "Ready to select an HTML file",
        "status_ready_file": "File ready: {kind}",
        "status_no_browser": "Warning: Chrome or Edge not found; select browser manually",
        "status_preparing": "Launching headless browser...",
        "status_done": "✓ Done: {pages} pages ({fmt}) · {size}",
        "status_err": "Conversion failed",
        "status_cli_copied": "CLI command copied to clipboard",
        "btn_convert": "Convert & Save",
        "btn_open_out": "Open Output",
        "btn_open_dir": "Open Folder",
        "btn_copy_cli": "Copy CLI",
        "warn_no_input_title": "No Input Selected",
        "warn_no_input_msg": "Please select an HTML file first.",
        "err_title": "Error",
        "err_not_found": "File not found:\n{path}",
        "err_convert_title": "Conversion Error",
        "dlg_html_title": "Select HTML File",
        "dlg_out_title": "Save Output File",
        "dlg_br_title": "Select Browser (chrome.exe or msedge.exe)",
        "kind_slides": "{count}-slide presentation",
        "kind_doc": "HTML document",
        "about_title": "About Html2Pdf & PPTX Portable",
        "about_version": "Version 1.1.0 · MIT Open Source License",
        "about_summary": (
            "Html2Pdf & PPTX Portable is a lightweight, standalone Windows utility that converts HTML slide "
            "decks and articles into high-fidelity PDF and PowerPoint (.pptx) files without bundling a heavy "
            "Chromium binary. It connects directly to your installed Google Chrome or Microsoft Edge via the "
            "Chrome DevTools Protocol (CDP), preserving web fonts, gradients, and bidirectional (RTL/LTR) text."
        ),
        "about_features_title": "Key Capabilities",
        "about_features": (
            "• Vector PDF & High-DPI 2x Screenshot PDF for slides and @page CSS articles\n"
            "• PowerPoint Exact 1:1 (.pptx): 2x widescreen slides + Speaker Notes + clickable links\n"
            "• PowerPoint Editable (.pptx): native shapes, cropped images & editable RTL/LTR text\n"
            "• Pure-Python OOXML builder with zero bloated runtime dependencies\n"
            "• Supports Interactive GUI, Drag-and-Drop onto EXE, and headless CLI"
        ),
        "about_tech_title": "Credits & Links",
        "about_tech": "Author: SaeedHf52 · Engine: Chrome/Edge CDP + pypdf + Pure-Python OOXML",
        "about_btn_github": "GitHub Repository",
        "about_btn_close": "Close",
    },
    "fa": {
        "window_title": "مبدل حرفه‌ای HTML به PDF و پاورپوینت | Html2Pdf",
        "header_title": "مبدل سریع HTML به PDF و پاورپوینت",
        "header_sub": "رندر دقیق اسلایدها و اسناد با موتور Chrome / Edge — بدون افت کیفیت فونت‌های فارسی",
        "about_btn": "درباره",
        "browser_checking": "در حال بررسی مرورگر...",
        "browser_ready": "● مرورگر آماده: {name}",
        "browser_missing": "● مرورگر یافت نشد",
        "drop_title": "برای انتخاب فایل HTML کلیک کنید",
        "drop_sub": "پشتیبانی از ارائه‌های اسلایدی (.slide) و مقالات متنی · Drag & Drop روی فایل EXE",
        "drop_loaded_slides": "✓ {name} — ارائه {count} اسلایدی",
        "drop_loaded_doc": "✓ {name} — سند HTML متنی",
        "drop_loaded_sub": "{title} · حجم {size} KB (برای تغییر فایل کلیک کنید)",
        "lbl_input": "فایل ورودی",
        "lbl_output": "مسیر خروجی",
        "lbl_browser": "موتور رندر",
        "btn_browse_in": "انتخاب فایل",
        "btn_browse_out": "تغییر مسیر",
        "btn_browse_br": "انتخاب مرورگر",
        "section_format": "فرمت و نوع خروجی",
        "fmt_selected": "✓ انتخاب‌شده",
        "fmt_pdf_title": "PDF استاندارد",
        "fmt_pdf_desc": "خروجی چاپی / برداری با متن قابل انتخاب یا اسکرین‌شات",
        "fmt_pptx_exact_title": "PowerPoint دقیق ۱:۱",
        "fmt_pptx_exact_desc": "ظاهر ۱۰۰٪ مشابه مرورگر + یادداشت سخنران + لینک فعال",
        "fmt_pptx_edit_title": "PowerPoint لایه‌باز",
        "fmt_pptx_edit_desc": "اشکال بومی، تصاویر برش‌خورده و متن‌های قابل ویرایش",
        "section_mode": "حالت تشخیص صفحه",
        "mode_auto": "خودکار (تشخیص اسلاید یا سند)",
        "mode_slides": "حالت ارائه اسلایدی (هر اسلاید یک صفحه)",
        "mode_doc": "حالت مقاله / سند متنی پیوسته",
        "section_slide_opts": "تنظیمات اسلاید",
        "lbl_ratio": "نسبت تصویر:",
        "chk_fullbleed": "تمام‌صفحه بدون کادر بیرونی (Full-bleed)",
        "chk_hide_ctrl": "حذف دکمه‌های کنترل و نوار پیشرفت ارائه",
        "section_pdf_render": "روش رندر اسلاید (PDF)",
        "render_vector": "برداری / Vector (متن قابل انتخاب · پیشنهادی)",
        "render_shot": "اسکرین‌شات باکیفیت 2x (تصویری دقیق)",
        "section_doc_opts": "تنظیمات سند متنی (PDF)",
        "lbl_paper": "کاغذ:",
        "lbl_margin": "حاشیه:",
        "chk_landscape": "صفحه‌بندی افقی (Landscape)",
        "status_ready": "آماده برای انتخاب فایل HTML",
        "status_ready_file": "فایل آماده تبدیل: {kind}",
        "status_no_browser": "هشدار: Chrome یا Edge پیدا نشد؛ مسیر مرورگر را دستی انتخاب کنید",
        "status_preparing": "در حال راه‌اندازی مرورگر...",
        "status_done": "✓ تکمیل شد: {pages} صفحه ({fmt}) · {size}",
        "status_err": "خطا در تبدیل فایل",
        "status_cli_copied": "دستور خط فرمان در کلیپ‌بورد کپی شد",
        "btn_convert": "شروع تبدیل و ذخیره",
        "btn_open_out": "باز کردن خروجی",
        "btn_open_dir": "باز کردن پوشه",
        "btn_copy_cli": "کپی دستور خط فرمان",
        "warn_no_input_title": "ورودی نامشخص",
        "warn_no_input_msg": "لطفاً ابتدا یک فایل HTML انتخاب کنید.",
        "err_title": "خطا",
        "err_not_found": "فایل پیدا نشد:\n{path}",
        "err_convert_title": "خطا در تبدیل",
        "dlg_html_title": "انتخاب فایل HTML",
        "dlg_out_title": "مسیر ذخیره فایل خروجی",
        "dlg_br_title": "انتخاب مرورگر (chrome.exe یا msedge.exe)",
        "kind_slides": "ارائه {count} اسلایدی",
        "kind_doc": "سند HTML متنی",
        "about_title": "درباره Html2Pdf & PPTX Portable",
        "about_version": "نسخه 1.1.0 · متن‌باز با مجوز MIT",
        "about_summary": (
            "ابزار Html2Pdf & PPTX Portable یک نرم‌افزار سبک و قابل حمل برای ویندوز است که ارائه‌های اسلایدی "
            "و مقالات HTML را بدون نیاز به دانلود مرورگر اضافه، مستقیماً از طریق Chrome یا Microsoft Edge نصب‌شده "
            "در سیستم (پروتکل CDP) با حفظ کامل فونت‌های وب، گرادیان‌ها و متون دوجهته (RTL/LTR) به PDF و پاورپوینت تبدیل می‌کند."
        ),
        "about_features_title": "قابلیت‌های کلیدی",
        "about_features": (
            "• خروجی PDF برداری (متن قابل انتخاب و لینک فعال) و PDF اسکرین‌شاتی 2x\n"
            "• خروجی پاورپوینت دقیق ۱:۱ (.pptx) همراه با یادداشت سخنران و لینک‌های قابل کلیک\n"
            "• خروجی پاورپوینت لایه‌باز (.pptx) با اشکال بومی، تصاویر برش‌خورده و متن قابل ویرایش\n"
            "• سازنده خالص OOXML بدون وابستگی‌های سنگین\n"
            "• پشتیبانی از رابط گرافیکی سه‌زبانه (فارسی/انگلیسی/عربی)، Drag & Drop و خط فرمان CLI"
        ),
        "about_tech_title": "توسعه‌دهنده و فناوری‌ها",
        "about_tech": "توسعه‌دهنده: SaeedHf52 · موتور: Chrome/Edge CDP + pypdf + Pure-Python OOXML",
        "about_btn_github": "صفحه گیت‌هاب پروژه",
        "about_btn_close": "بستن",
    },
    "ar": {
        "window_title": "محول HTML إلى PDF و PowerPoint | Html2Pdf Portable",
        "header_title": "محول HTML السريع إلى PDF و PowerPoint",
        "header_sub": "تصيير دقيق للشرائح والمستندات عبر Chrome / Edge — مع دعم كامل للخطوط العربية",
        "about_btn": "حول",
        "browser_checking": "جارٍ فحص المتصفح...",
        "browser_ready": "● المتصفح جاهز: {name}",
        "browser_missing": "● لم يتم العثور على متصفح",
        "drop_title": "انقر لاختيار ملف HTML",
        "drop_sub": "يدعم العروض التقديمية (.slide) والمقالات النصية · أو اسحب الملف وأفلته على EXE",
        "drop_loaded_slides": "✓ {name} — عرض تقديمي من {count} شريحة",
        "drop_loaded_doc": "✓ {name} — مستند HTML نصي",
        "drop_loaded_sub": "{title} · الحجم {size} KB (انقر لتغيير الملف)",
        "lbl_input": "ملف الإدخال",
        "lbl_output": "ملف الإخراج",
        "lbl_browser": "محرك التصيير",
        "btn_browse_in": "اختيار ملف",
        "btn_browse_out": "تغيير المسار",
        "btn_browse_br": "اختيار المتصفح",
        "section_format": "صيغة ونوع الإخراج",
        "fmt_selected": "✓ محدد",
        "fmt_pdf_title": "PDF قياسي",
        "fmt_pdf_desc": "ملف PDF متجهي بنص قابل للتحديد أو لقطة شاشة عالية الدقة",
        "fmt_pptx_exact_title": "PowerPoint مطابق 1:1",
        "fmt_pptx_exact_desc": "مظهر مطابق 100% للمتصفح + ملاحظات المحاضر + روابط نشطة",
        "fmt_pptx_edit_title": "PowerPoint قابل للتعديل",
        "fmt_pptx_edit_desc": "أشكال أصلية وصور مقصوصة ومربعات نصية قابلة للتعديل",
        "section_mode": "وضع الكشف التلقائي",
        "mode_auto": "تلقائي (كشف العرض التقديمي أو المستند)",
        "mode_slides": "وضع الشرائح (كل شريحة في صفحة مستقلة)",
        "mode_doc": "وضع المقالة / المستند النصي المتصل",
        "section_slide_opts": "إعدادات الشرائح",
        "lbl_ratio": "نسبة العرض:",
        "chk_fullbleed": "ملء الشاشة بدون إطار خارجي (Full-bleed)",
        "chk_hide_ctrl": "إخفاء أزرار التحكم وشريط التقدم",
        "section_pdf_render": "طريقة تصيير شرائح PDF",
        "render_vector": "متجهي / Vector (نص قابل للتحديد · موصى به)",
        "render_shot": "لقطة شاشة عالية الدقة 2x (صورة مطابقة)",
        "section_doc_opts": "إعدادات المستند (PDF)",
        "lbl_paper": "الورق:",
        "lbl_margin": "الهامش:",
        "chk_landscape": "اتجاه أفقي (Landscape)",
        "status_ready": "جاهز لاختيار ملف HTML",
        "status_ready_file": "الملف جاهز للتحويل: {kind}",
        "status_no_browser": "تنبيه: لم يتم العثور على Chrome أو Edge؛ اختر المتصفح يدوياً",
        "status_preparing": "جارٍ تشغيل المتصفح بالخلفية...",
        "status_done": "✓ اكتمل التحويل: {pages} صفحة ({fmt}) · {size}",
        "status_err": "فشل التحويل",
        "status_cli_copied": "تم نسخ أمر سطر الأوامر إلى الحافظة",
        "btn_convert": "بدء التحويل والحفظ",
        "btn_open_out": "فتح الملف الناتج",
        "btn_open_dir": "فتح المجلد",
        "btn_copy_cli": "نسخ أمر CLI",
        "warn_no_input_title": "لم يتم تحديد ملف",
        "warn_no_input_msg": "يرجى اختيار ملف HTML أولاً.",
        "err_title": "خطأ",
        "err_not_found": "الملف غير موجود:\n{path}",
        "err_convert_title": "خطأ أثناء التحويل",
        "dlg_html_title": "اختر ملف HTML",
        "dlg_out_title": "مسار حفظ الملف الناتج",
        "dlg_br_title": "اختر المتصفح (chrome.exe أو msedge.exe)",
        "kind_slides": "عرض من {count} شريحة",
        "kind_doc": "مستند HTML",
        "about_title": "حول Html2Pdf & PPTX Portable",
        "about_version": "الإصدار 1.1.0 · مشروع مفتوح المصدر برخصة MIT",
        "about_summary": (
            "أداة Html2Pdf & PPTX Portable هي برنامج ويندوز خفيف ومحمول لتحويل العروض التقديمية والمقالات "
            "المكتوبة بلغة HTML إلى ملفات PDF و PowerPoint (.pptx) بدقة عالية دون الحاجة إلى تنزيل متصفح إضافي. "
            "تتصل الأداة مباشرةً بمتصفح Google Chrome أو Microsoft Edge المثبت عبر بروتوكول CDP مع الحفاظ التام على خطوط الويب والنصوص ثنائية الاتجاه."
        ),
        "about_features_title": "أبرز المزايا",
        "about_features": (
            "• تصدير PDF متجهي بنصوص قابلة للبحث أو لقطات شاشة 2x عالية الدقة\n"
            "• تصدير PowerPoint مطابق 1:1 (.pptx) مع ملاحظات المحاضر والروابط القابلة للنقر\n"
            "• تصدير PowerPoint قابل للتعديل (.pptx) بأشكال أصلية وصور مقصوصة ونصوص RTL/LTR\n"
            "• محرك OOXML نقي بلغة بايثون بدون مكتبات ثقيلة\n"
            "• يدعم الواجهة الرسومية بثلاث لغات (العربية/الإنجليزية/الفارسية) والسحب والإفلات و CLI"
        ),
        "about_tech_title": "المطور والتقنيات",
        "about_tech": "المطور: SaeedHf52 · المحرك: Chrome/Edge CDP + pypdf + Pure-Python OOXML",
        "about_btn_github": "مستودع GitHub",
        "about_btn_close": "إغلاق",
    },
}


def detect_default_lang() -> str:
    """Detect Windows UI language (fa/ar/en), defaulting to English internationally."""
    if os.name == "nt":
        try:
            lang_id = ctypes.windll.kernel32.GetUserDefaultUILanguage()
            primary = lang_id & 0x3FF
            if primary == 0x29:  # Persian
                return "fa"
            if primary == 0x01:  # Arabic
                return "ar"
        except Exception:
            pass
    return "en"
