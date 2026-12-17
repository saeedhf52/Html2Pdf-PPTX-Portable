"""Html2Pdf & PPTX Portable — Modern Windows HTML to PDF & PowerPoint tool."""

from __future__ import annotations

import argparse
import ctypes
import os
import pathlib
import re
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from cdp_engine import ConvertOptions, convert_html, find_browser

# Palette aligned with presentation design
C_NAVY = "#102B3A"
C_NAVY_MID = "#173D4B"
C_TEAL = "#1D7880"
C_TEAL_DARK = "#155E65"
C_TEAL_SOFT = "#E7F4F4"
C_GOLD = "#C69A50"
C_GOLD_SOFT = "#FBF5EA"
C_BG = "#EDF1F2"
C_CARD = "#FFFFFF"
C_BORDER = "#D4DFE2"
C_INK = "#1B2C34"
C_MUTED = "#5E7179"
C_DROP_BG = "#F6FAFA"


def rtl(text: str) -> str:
    """Wrap mixed Persian/English strings with Unicode RLE/PDF to prevent punctuation inversion."""
    return f"\u202b{text}\u202c"


def _resource_path(rel_name: str) -> pathlib.Path:
    base = pathlib.Path(getattr(sys, "_MEIPASS", pathlib.Path(__file__).resolve().parent))
    return base / rel_name


def _attach_parent_console() -> None:
    """Attach stdout/stderr to parent console when a --windowed EXE is run from terminal."""
    if os.name != "nt":
        return
    try:
        kernel32 = ctypes.windll.kernel32
        if kernel32.AttachConsole(-1):
            sys.stdout = open("CONOUT$", "w", encoding="utf-8", errors="replace", buffering=1)
            sys.stderr = open("CONOUT$", "w", encoding="utf-8", errors="replace", buffering=1)
    except Exception:
        pass


def _enable_dpi_awareness() -> None:
    if os.name != "nt":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _inspect_html_quick(path: pathlib.Path) -> tuple[int, str]:
    """Quickly detect slide count and page title from an HTML file without launching a browser."""
    try:
        text = path.read_text(encoding="utf-8", errors="ignore")
        slides = len(re.findall(r'<\w+[^>]*class\s*=\s*["\'][^"\']*(?<![\w-])slide(?![\w-])', text))
        m = re.search(r"<title[^>]*>(.*?)</title>", text, flags=re.IGNORECASE | re.DOTALL)
        title = re.sub(r"\s+", " ", m.group(1)).strip() if m else path.stem
        return slides, title
    except Exception:
        return 0, path.stem


def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="Html2Pdf",
        description="Lightweight portable HTML-to-PDF & PowerPoint (.pptx) converter powered by Chrome/Edge.",
    )
    p.add_argument("input", nargs="?", help="Input HTML/HTM file path")
    p.add_argument("-o", "--output", help="Output file path (.pdf or .pptx)")
    p.add_argument(
        "--format",
        choices=["pdf", "pptx-exact", "pptx-editable"],
        default=None,
        help="Output format (auto-inferred from -o extension if omitted, default: pdf)",
    )
    p.add_argument("--mode", choices=["auto", "slides", "document"], default="auto", help="Detection mode")
    p.add_argument("--render", choices=["vector", "screenshot"], default="vector", help="PDF slide render method")
    p.add_argument("--slide-ratio", choices=["16:9", "16:10", "4:3"], default="16:9", help="Slide aspect ratio")
    p.add_argument("--framed", action="store_true", help="Keep original slide outer frame/padding instead of full-bleed")
    p.add_argument("--keep-controls", action="store_true", help="Keep presentation control buttons in slides")
    p.add_argument("--paper", choices=["css", "a4", "letter", "a3"], default="css", help="Document PDF paper size")
    p.add_argument("--margin", choices=["css", "default", "minimal", "none"], default="css", help="Document PDF margin")
    p.add_argument("--landscape", action="store_true", help="Landscape orientation for document PDF mode")
    p.add_argument("--scale", type=float, default=2.0, help="Device scale factor for screenshot / pptx-exact (default: 2.0)")
    p.add_argument("--browser", help="Optional custom path to chrome.exe or msedge.exe")
    p.add_argument("--cli", action="store_true", help="Run strictly in CLI mode without GUI")
    return p


class Html2PdfApp:
    def __init__(self, initial_input: str | None = None, auto_start: bool = False):
        _enable_dpi_awareness()
        self.root = tk.Tk()
        self.root.title(rtl("مبدل حرفه‌ای HTML به PDF و پاورپوینت | Html2Pdf"))
        self.root.configure(bg=C_BG)

        ico = _resource_path("app.ico")
        if ico.is_file():
            try:
                self.root.iconbitmap(str(ico))
            except Exception:
                pass

        self._setup_styles()

        self.input_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.format_var = tk.StringVar(value="pdf")
        self.mode_var = tk.StringVar(value="auto")
        self.render_var = tk.StringVar(value="vector")
        self.ratio_var = tk.StringVar(value="16:9")
        self.full_bleed_var = tk.BooleanVar(value=True)
        self.hide_controls_var = tk.BooleanVar(value=True)
        self.paper_var = tk.StringVar(value="css")
        self.margin_var = tk.StringVar(value="css")
        self.landscape_var = tk.BooleanVar(value=False)
        self.browser_var = tk.StringVar(value="")
        self.browser_badge_var = tk.StringVar(value="در حال بررسی مرورگر...")
        self.drop_title_var = tk.StringVar(value="برای انتخاب فایل HTML کلیک کنید")
        self.drop_sub_var = tk.StringVar(value=rtl("پشتیبانی از ارائه‌های اسلایدی (.slide) و مقالات متنی · Drag & Drop روی فایل EXE"))
        self.status_var = tk.StringVar(value="آماده برای انتخاب فایل")
        self.pct_var = tk.StringVar(value="0%")

        self._last_output: pathlib.Path | None = None
        self._busy = False
        self._format_cards: dict[str, dict] = {}
        self._pdf_only_widgets: list[tk.Widget] = []
        self._doc_only_widgets: list[tk.Widget] = []
        self._rtl_controls: list[tuple[tk.Widget, tk.Widget, callable]] = []

        self._build_ui()
        self._detect_browser_status()
        self.format_var.trace_add("write", lambda *_: self._on_format_changed())
        self._on_format_changed()

        self._fit_window()

        if initial_input:
            p = pathlib.Path(initial_input).resolve()
            self._set_input_file(p)
            if auto_start and p.is_file():
                self.root.after(180, self._start_convert)

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Teal.Horizontal.TProgressbar", troughcolor="#E2EAEB", background=C_TEAL, thickness=8, borderwidth=0)
        style.configure("TCombobox", padding=4)

    def _make_card(self, parent: tk.Widget, padx: int = 14, pady: int = 12) -> tk.Frame:
        outer = tk.Frame(parent, bg=C_CARD, highlightbackground=C_BORDER, highlightthickness=1, bd=0)
        outer.pack(fill="x", pady=(0, 10))
        inner = tk.Frame(outer, bg=C_CARD, padx=padx, pady=pady)
        inner.pack(fill="both", expand=True)
        return inner

    def _make_flat_btn(
        self,
        parent: tk.Widget,
        text: str,
        command,
        bg: str = "#EFF4F5",
        fg: str = C_INK,
        hover_bg: str = "#DCE6E8",
        bold: bool = False,
        padx: int = 14,
        pady: int = 7,
    ) -> tk.Button:
        font = ("Tahoma", 9, "bold") if bold else ("Tahoma", 9)
        btn = tk.Button(
            parent,
            text=rtl(text),
            command=command,
            bg=bg,
            fg=fg,
            activebackground=hover_bg,
            activeforeground=fg,
            disabledforeground="#9BAAB0",
            relief="flat",
            bd=0,
            cursor="hand2",
            font=font,
            padx=padx,
            pady=pady,
        )
        btn.bind("<Enter>", lambda _e: btn.cget("state") == "normal" and btn.configure(bg=hover_bg))
        btn.bind("<Leave>", lambda _e: btn.cget("state") == "normal" and btn.configure(bg=bg))
        btn._orig_bg = bg  # type: ignore[attr-defined]
        return btn

    def _make_rtl_radio(self, parent: tk.Widget, text: str, var: tk.StringVar, value: str) -> tuple[tk.Frame, tk.Label, tk.Label]:
        row = tk.Frame(parent, bg=C_CARD, cursor="hand2", pady=2)
        row.pack(fill="x")
        ind = tk.Label(row, text="○", bg=C_CARD, fg=C_TEAL, font=("Segoe UI Symbol", 11), width=2, anchor="center", cursor="hand2")
        ind.pack(side="right")
        lbl = tk.Label(row, text=rtl(text), bg=C_CARD, fg=C_INK, font=("Tahoma", 8), anchor="e", cursor="hand2")
        lbl.pack(side="right", fill="x", expand=True)

        def refresh(*_):
            if row._disabled:  # type: ignore[attr-defined]
                ind.configure(text="●" if var.get() == value else "○", fg="#B4C2C7")
                lbl.configure(fg="#9BAAB0")
            else:
                sel = var.get() == value
                ind.configure(text="●" if sel else "○", fg=C_TEAL if sel else "#8EA0A7")
                lbl.configure(fg=C_NAVY if sel else C_INK, font=("Tahoma", 8, "bold") if sel else ("Tahoma", 8))

        def on_click(_e=None):
            if not row._disabled:  # type: ignore[attr-defined]
                var.set(value)

        row._disabled = False  # type: ignore[attr-defined]
        var.trace_add("write", refresh)
        refresh()
        for w in (row, ind, lbl):
            w.bind("<Button-1>", on_click)
        self._rtl_controls.append((row, lbl, refresh))
        return row, ind, lbl

    def _make_rtl_check(self, parent: tk.Widget, text: str, var: tk.BooleanVar) -> tuple[tk.Frame, tk.Label, tk.Label]:
        row = tk.Frame(parent, bg=C_CARD, cursor="hand2", pady=2)
        row.pack(fill="x")
        ind = tk.Label(row, text="☑", bg=C_CARD, fg=C_TEAL, font=("Segoe UI Symbol", 11), width=2, anchor="center", cursor="hand2")
        ind.pack(side="right")
        lbl = tk.Label(row, text=rtl(text), bg=C_CARD, fg=C_INK, font=("Tahoma", 8), anchor="e", cursor="hand2")
        lbl.pack(side="right", fill="x", expand=True)

        def refresh(*_):
            chk = bool(var.get())
            if row._disabled:  # type: ignore[attr-defined]
                ind.configure(text="☑" if chk else "☐", fg="#B4C2C7")
                lbl.configure(fg="#9BAAB0")
            else:
                ind.configure(text="☑" if chk else "☐", fg=C_TEAL if chk else "#8EA0A7")
                lbl.configure(fg=C_INK)

        def on_click(_e=None):
            if not row._disabled:  # type: ignore[attr-defined]
                var.set(not var.get())

        row._disabled = False  # type: ignore[attr-defined]
        var.trace_add("write", refresh)
        refresh()
        for w in (row, ind, lbl):
            w.bind("<Button-1>", on_click)
        self._rtl_controls.append((row, lbl, refresh))
        return row, ind, lbl

    def _build_ui(self) -> None:
        # 1. Header Banner (Top)
        header = tk.Frame(self.root, bg=C_NAVY, padx=20, pady=14)
        header.pack(side="top", fill="x")

        gold_line = tk.Frame(self.root, bg=C_GOLD, height=3)
        gold_line.pack(side="top", fill="x")

        hdr_right = tk.Frame(header, bg=C_NAVY)
        hdr_right.pack(side="right", fill="y")

        logo_path = _resource_path("logo_48.png")
        if logo_path.is_file():
            try:
                self._logo_img = tk.PhotoImage(file=str(logo_path))
                tk.Label(hdr_right, image=self._logo_img, bg=C_NAVY, bd=0).pack(side="right", padx=(12, 0))
            except Exception:
                self._logo_img = None

        hdr_text = tk.Frame(hdr_right, bg=C_NAVY)
        hdr_text.pack(side="right", fill="y")
        tk.Label(
            hdr_text,
            text=rtl("مبدل سریع HTML به PDF و پاورپوینت"),
            bg=C_NAVY,
            fg="#FFFFFF",
            font=("Tahoma", 12, "bold"),
            anchor="e",
        ).pack(anchor="e")
        tk.Label(
            hdr_text,
            text=rtl("رندر دقیق اسلایدها و اسناد با موتور Chrome / Edge — بدون افت کیفیت فونت‌های فارسی"),
            bg=C_NAVY,
            fg="#BBD0D5",
            font=("Tahoma", 8),
            anchor="e",
        ).pack(anchor="e", pady=(3, 0))

        hdr_left = tk.Frame(header, bg=C_NAVY)
        hdr_left.pack(side="left", fill="y")
        self.browser_pill = tk.Label(
            hdr_left,
            textvariable=self.browser_badge_var,
            bg=C_NAVY_MID,
            fg="#AEE8D8",
            font=("Tahoma", 8, "bold"),
            padx=10,
            pady=5,
        )
        self.browser_pill.pack(anchor="w", pady=4)

        # 2. Sticky Footer Action Bar (Packed BEFORE body so buttons are NEVER clipped!)
        footer_wrap = tk.Frame(self.root, bg=C_CARD, highlightbackground=C_BORDER, highlightthickness=1)
        footer_wrap.pack(side="bottom", fill="x")
        footer = tk.Frame(footer_wrap, bg=C_CARD, padx=18, pady=12)
        footer.pack(fill="x")

        prog_row = tk.Frame(footer, bg=C_CARD)
        prog_row.pack(fill="x", pady=(0, 8))
        tk.Label(prog_row, textvariable=self.pct_var, bg=C_CARD, fg=C_TEAL, font=("Tahoma", 9, "bold"), width=5, anchor="w").pack(side="left")
        self.progress = ttk.Progressbar(prog_row, mode="determinate", maximum=100, style="Teal.Horizontal.TProgressbar")
        self.progress.pack(side="left", fill="x", expand=True, padx=(4, 10))
        tk.Label(prog_row, textvariable=self.status_var, bg=C_CARD, fg=C_MUTED, font=("Tahoma", 9), anchor="e").pack(side="right")

        btn_row = tk.Frame(footer, bg=C_CARD)
        btn_row.pack(fill="x")

        self.convert_btn = self._make_flat_btn(
            btn_row,
            "شروع تبدیل و ذخیره",
            self._start_convert,
            bg=C_TEAL,
            fg="#FFFFFF",
            hover_bg=C_TEAL_DARK,
            bold=True,
            padx=20,
            pady=9,
        )
        self.convert_btn.pack(side="right")

        self.open_out_btn = self._make_flat_btn(btn_row, "باز کردن خروجی", self._open_output, padx=14, pady=9)
        self.open_out_btn.pack(side="right", padx=(0, 8))
        self.open_out_btn.configure(state="disabled")

        self.open_dir_btn = self._make_flat_btn(btn_row, "باز کردن پوشه", self._open_folder, padx=14, pady=9)
        self.open_dir_btn.pack(side="right", padx=(0, 8))
        self.open_dir_btn.configure(state="disabled")

        self.copy_cli_btn = self._make_flat_btn(btn_row, "کپی دستور خط فرمان", self._copy_cli_command, bg=C_GOLD_SOFT, fg="#7A571F", hover_bg="#F3E5CA", padx=12, pady=9)
        self.copy_cli_btn.pack(side="left")

        # 3. Main Content Body
        body = tk.Frame(self.root, bg=C_BG, padx=16, pady=12)
        body.pack(side="top", fill="both", expand=True)

        # Card 1: Dropzone & Paths
        c1 = self._make_card(body, padx=14, pady=12)

        self.drop_zone = tk.Frame(c1, bg=C_DROP_BG, highlightbackground=C_TEAL, highlightthickness=1, padx=14, pady=10, cursor="hand2")
        self.drop_zone.pack(fill="x", pady=(0, 10))
        self.drop_title_lbl = tk.Label(self.drop_zone, textvariable=self.drop_title_var, bg=C_DROP_BG, fg=C_NAVY, font=("Tahoma", 10, "bold"), cursor="hand2")
        self.drop_title_lbl.pack(anchor="center")
        self.drop_sub_lbl = tk.Label(self.drop_zone, textvariable=self.drop_sub_var, bg=C_DROP_BG, fg=C_MUTED, font=("Tahoma", 8), cursor="hand2")
        self.drop_sub_lbl.pack(anchor="center", pady=(2, 0))
        for w in (self.drop_zone, self.drop_title_lbl, self.drop_sub_lbl):
            w.bind("<Button-1>", lambda _e: self._browse_input())

        # Paths grid (pixel-aligned across all 3 rows)
        path_grid = tk.Frame(c1, bg=C_CARD)
        path_grid.pack(fill="x")
        path_grid.columnconfigure(1, weight=1)

        rows_spec = [
            (0, "فایل ورودی", self.input_var, "انتخاب فایل", self._browse_input, C_INK, ("Tahoma", 9, "bold"), ("Segoe UI", 9)),
            (1, "مسیر خروجی", self.output_var, "تغییر مسیر", self._browse_output, C_INK, ("Tahoma", 9, "bold"), ("Segoe UI", 9)),
            (2, "موتور رندر", self.browser_var, "انتخاب مرورگر", self._browse_browser, C_MUTED, ("Tahoma", 9), ("Segoe UI", 8)),
        ]
        for r_i, lbl_txt, var, btn_txt, cmd, lfg, lfont, efont in rows_spec:
            b = self._make_flat_btn(path_grid, btn_txt, cmd, padx=12, pady=5)
            b.configure(width=12)
            b.grid(row=r_i, column=0, sticky="ew", padx=(0, 8), pady=3)
            ent = tk.Entry(path_grid, textvariable=var, relief="solid", bd=1, font=efont, fg=C_INK if r_i < 2 else C_MUTED, bg="#FAFCFC")
            ent.grid(row=r_i, column=1, sticky="ew", pady=3, ipady=3)
            lbl = tk.Label(path_grid, text=rtl(lbl_txt), bg=C_CARD, fg=lfg, font=lfont, width=11, anchor="e")
            lbl.grid(row=r_i, column=2, sticky="e", padx=(8, 0), pady=3)

        # Card 2: Interactive Output Format Selector Cards
        c2 = self._make_card(body, padx=14, pady=10)
        tk.Label(c2, text=rtl("فرمت و نوع خروجی"), bg=C_CARD, fg=C_NAVY, font=("Tahoma", 9, "bold"), anchor="e").pack(fill="x", pady=(0, 8))

        fmt_grid = tk.Frame(c2, bg=C_CARD)
        fmt_grid.pack(fill="x")
        for col in range(3):
            fmt_grid.columnconfigure(col, weight=1, uniform="fmt")

        specs = [
            ("pdf", 2, "PDF استاندارد", "خروجی چاپی / برداری با متن قابل انتخاب یا اسکرین‌شات"),
            ("pptx-exact", 1, "PowerPoint دقیق ۱:۱", "ظاهر ۱۰۰٪ مشابه مرورگر + یادداشت سخنران + لینک فعال"),
            ("pptx-editable", 0, "PowerPoint لایه‌باز", "اشکال بومی، تصاویر برش‌خورده و متن‌های قابل ویرایش"),
        ]
        for key, col_idx, title_txt, desc_txt in specs:
            card = tk.Frame(fmt_grid, bg="#F8FAFA", highlightbackground=C_BORDER, highlightthickness=1, padx=10, pady=8, cursor="hand2")
            card.grid(row=0, column=col_idx, sticky="nsew", padx=(0 if col_idx == 0 else 5, 0 if col_idx == 2 else 5))
            top_line = tk.Frame(card, bg="#F8FAFA")
            top_line.pack(fill="x")
            badge = tk.Label(top_line, text="", bg="#F8FAFA", fg=C_TEAL, font=("Tahoma", 9, "bold"), cursor="hand2")
            badge.pack(side="left")
            ttl = tk.Label(top_line, text=rtl(title_txt), bg="#F8FAFA", fg=C_NAVY, font=("Tahoma", 9, "bold"), anchor="e", cursor="hand2")
            ttl.pack(side="right")
            dsc = tk.Label(card, text=rtl(desc_txt), bg="#F8FAFA", fg=C_MUTED, font=("Tahoma", 8), justify="right", wraplength=210, anchor="e", cursor="hand2")
            dsc.pack(fill="x", pady=(4, 0))
            self._format_cards[key] = {"frame": card, "top": top_line, "badge": badge, "title": ttl, "desc": dsc}
            for w in (card, top_line, badge, ttl, dsc):
                w.bind("<Button-1>", lambda _e, k=key: self.format_var.set(k))

        # Card 3: Contextual Settings (2 balanced columns, clean white background)
        c3 = self._make_card(body, padx=14, pady=10)
        cols = tk.Frame(c3, bg=C_CARD)
        cols.pack(fill="x")
        cols.columnconfigure(0, weight=1, uniform="set")
        cols.columnconfigure(2, weight=1, uniform="set")

        # Vertical divider
        tk.Frame(cols, bg="#E5ECEE", width=1).grid(row=0, column=1, sticky="ns", padx=14)

        # Right Column: Detection Mode + Slide Options
        right_col = tk.Frame(cols, bg=C_CARD)
        right_col.grid(row=0, column=2, sticky="nsew")

        tk.Label(right_col, text=rtl("حالت تشخیص صفحه"), bg=C_CARD, fg=C_NAVY, font=("Tahoma", 9, "bold"), anchor="e").pack(fill="x", pady=(0, 4))
        for val, lbl in [
            ("auto", "خودکار (تشخیص اسلاید یا سند)"),
            ("slides", "حالت ارائه اسلایدی (هر اسلاید یک صفحه)"),
            ("document", "حالت مقاله / سند متنی پیوسته"),
        ]:
            self._make_rtl_radio(right_col, lbl, self.mode_var, val)

        tk.Frame(right_col, bg="#EFF3F4", height=1).pack(fill="x", pady=8)
        tk.Label(right_col, text=rtl("تنظیمات اسلاید"), bg=C_CARD, fg=C_NAVY, font=("Tahoma", 9, "bold"), anchor="e").pack(fill="x", pady=(0, 4))

        ratio_row = tk.Frame(right_col, bg=C_CARD)
        ratio_row.pack(fill="x", pady=(0, 4))
        tk.Label(ratio_row, text=rtl("نسبت تصویر:"), bg=C_CARD, fg=C_INK, font=("Tahoma", 8)).pack(side="right")
        ttk.Combobox(ratio_row, textvariable=self.ratio_var, values=["16:9", "16:10", "4:3"], state="readonly", width=8).pack(side="right", padx=(0, 8))

        self._make_rtl_check(right_col, "تمام‌صفحه بدون کادر بیرونی (Full-bleed)", self.full_bleed_var)
        self._make_rtl_check(right_col, "حذف دکمه‌های کنترل و نوار پیشرفت ارائه", self.hide_controls_var)

        # Left Column: PDF Render Method + Document PDF Settings
        left_col = tk.Frame(cols, bg=C_CARD)
        left_col.grid(row=0, column=0, sticky="nsew")

        lbl_r = tk.Label(left_col, text=rtl("روش رندر اسلاید (PDF)"), bg=C_CARD, fg=C_NAVY, font=("Tahoma", 9, "bold"), anchor="e")
        lbl_r.pack(fill="x", pady=(0, 4))
        self._pdf_only_widgets.append(lbl_r)

        for val, lbl in [
            ("vector", "برداری / Vector (متن قابل انتخاب · پیشنهادی)"),
            ("screenshot", "اسکرین‌شات باکیفیت 2x (تصویری دقیق)"),
        ]:
            rb_row, _, _ = self._make_rtl_radio(left_col, lbl, self.render_var, val)
            self._pdf_only_widgets.append(rb_row)

        tk.Frame(left_col, bg="#EFF3F4", height=1).pack(fill="x", pady=8)
        lbl_d = tk.Label(left_col, text=rtl("تنظیمات سند متنی (PDF)"), bg=C_CARD, fg=C_NAVY, font=("Tahoma", 9, "bold"), anchor="e")
        lbl_d.pack(fill="x", pady=(0, 4))
        self._doc_only_widgets.append(lbl_d)

        doc_row = tk.Frame(left_col, bg=C_CARD)
        doc_row.pack(fill="x", pady=(0, 4))
        tk.Label(doc_row, text=rtl("کاغذ:"), bg=C_CARD, fg=C_INK, font=("Tahoma", 8)).pack(side="right")
        cb_paper = ttk.Combobox(doc_row, textvariable=self.paper_var, values=["css", "a4", "letter", "a3"], state="readonly", width=7)
        cb_paper.pack(side="right", padx=(8, 6))
        tk.Label(doc_row, text=rtl("حاشیه:"), bg=C_CARD, fg=C_INK, font=("Tahoma", 8)).pack(side="right")
        cb_margin = ttk.Combobox(doc_row, textvariable=self.margin_var, values=["css", "default", "minimal", "none"], state="readonly", width=8)
        cb_margin.pack(side="right", padx=(0, 6))
        self._doc_only_widgets.extend([cb_paper, cb_margin])

        chk_row, _, _ = self._make_rtl_check(left_col, "صفحه‌بندی افقی (Landscape)", self.landscape_var)
        self._doc_only_widgets.append(chk_row)

    def _fit_window(self) -> None:
        self.root.update_idletasks()
        req_w = max(820, self.root.winfo_reqwidth() + 24)
        req_h = max(620, self.root.winfo_reqheight() + 12)
        scr_w = self.root.winfo_screenwidth()
        scr_h = self.root.winfo_screenheight()
        w = min(req_w, scr_w - 40)
        h = min(req_h, scr_h - 60)
        x = max(0, (scr_w - w) // 2)
        y = max(0, (scr_h - h) // 2 - 15)
        self.root.geometry(f"{w}x{h}+{x}+{y}")
        self.root.minsize(min(760, w), min(req_h, h))

    def _on_format_changed(self) -> None:
        fmt = self.format_var.get()
        for key, parts in self._format_cards.items():
            active = key == fmt
            bg = C_TEAL_SOFT if active else "#F8FAFA"
            border = C_TEAL if active else C_BORDER
            thick = 2 if active else 1
            parts["frame"].configure(bg=bg, highlightbackground=border, highlightthickness=thick)
            parts["top"].configure(bg=bg)
            parts["badge"].configure(bg=bg, text="✓ انتخاب‌شده" if active else "")
            parts["title"].configure(bg=bg, fg=C_NAVY if active else C_INK)
            parts["desc"].configure(bg=bg)

        is_pdf = fmt == "pdf"
        for w in self._pdf_only_widgets + self._doc_only_widgets:
            if isinstance(w, ttk.Combobox):
                w.configure(state="readonly" if is_pdf else "disabled")
            elif isinstance(w, tk.Label):
                w.configure(fg=C_NAVY if is_pdf else "#9BAAB0")
            elif isinstance(w, tk.Frame):
                w._disabled = not is_pdf  # type: ignore[attr-defined]
            else:
                w.configure(state="normal" if is_pdf else "disabled")

        for _row, _lbl, refresh_fn in self._rtl_controls:
            refresh_fn()

        self._sync_output_ext()

    def _target_ext(self) -> str:
        return ".pptx" if self.format_var.get().startswith("pptx") else ".pdf"

    def _sync_output_ext(self) -> None:
        cur = self.output_var.get().strip()
        if not cur:
            return
        p = pathlib.Path(cur)
        ext = self._target_ext()
        if p.suffix.lower() != ext:
            self.output_var.set(str(p.with_suffix(ext)))

    def _set_input_file(self, p: pathlib.Path) -> None:
        self.input_var.set(str(p))
        self.output_var.set(str(p.with_suffix(self._target_ext())))
        if p.is_file():
            slides, title = _inspect_html_quick(p)
            size_kb = p.stat().st_size / 1024.0
            kind_txt = f"ارائه {slides} اسلایدی" if slides >= 2 else "سند HTML متنی"
            self.drop_title_var.set(rtl(f"✓ {p.name} — {kind_txt}"))
            self.drop_sub_var.set(rtl(f"{title} · حجم {size_kb:.0f} KB (برای تغییر فایل کلیک کنید)"))
            self.status_var.set(rtl(f"فایل آماده تبدیل: {kind_txt}"))

    def _detect_browser_status(self) -> None:
        try:
            b = find_browser()
            self.browser_var.set(b)
            bname = "Google Chrome" if "chrome" in b.lower() else ("Microsoft Edge" if "edge" in b.lower() else pathlib.Path(b).name)
            self.browser_badge_var.set(rtl(f"● مرورگر آماده: {bname}"))
            self.browser_pill.configure(fg="#AEE8D8")
            self.status_var.set("آماده برای انتخاب فایل HTML")
        except FileNotFoundError:
            self.browser_badge_var.set(rtl("● مرورگر یافت نشد"))
            self.browser_pill.configure(fg="#F5C478")
            self.status_var.set("هشدار: Chrome یا Edge پیدا نشد؛ مسیر مرورگر را دستی انتخاب کنید")

    def _browse_input(self) -> None:
        path = filedialog.askopenfilename(
            title="انتخاب فایل HTML",
            filetypes=[("HTML files", "*.html *.htm"), ("All files", "*.*")],
        )
        if path:
            self._set_input_file(pathlib.Path(path))

    def _browse_output(self) -> None:
        ext = self._target_ext()
        ftypes = [("PowerPoint Presentation", "*.pptx")] if ext == ".pptx" else [("PDF files", "*.pdf")]
        path = filedialog.asksaveasfilename(
            title="مسیر ذخیره فایل خروجی",
            defaultextension=ext,
            filetypes=ftypes,
        )
        if path:
            self.output_var.set(path)

    def _browse_browser(self) -> None:
        path = filedialog.askopenfilename(
            title="انتخاب مرورگر (chrome.exe یا msedge.exe)",
            filetypes=[("Executable", "*.exe"), ("All files", "*.*")],
        )
        if path:
            self.browser_var.set(path)
            self.browser_badge_var.set(rtl(f"● مرورگر: {pathlib.Path(path).name}"))
            self.browser_pill.configure(fg="#AEE8D8")

    def _copy_cli_command(self) -> None:
        in_str = self.input_var.get().strip() or "Presentation.htm"
        out_str = self.output_var.get().strip() or str(pathlib.Path(in_str).with_suffix(self._target_ext()))
        fmt = self.format_var.get()
        cmd = f'Html2Pdf.exe "{in_str}" -o "{out_str}" --format {fmt}'
        if fmt == "pdf" and self.render_var.get() == "screenshot":
            cmd += " --render screenshot"
        if self.mode_var.get() != "auto":
            cmd += f" --mode {self.mode_var.get()}"
        cmd += " --cli"
        self.root.clipboard_clear()
        self.root.clipboard_append(cmd)
        self.status_var.set("دستور خط فرمان در کلیپ‌بورد کپی شد")

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        if busy:
            self.convert_btn.configure(state="disabled", bg="#8BAEB2")
            self.open_out_btn.configure(state="disabled")
            self.open_dir_btn.configure(state="disabled")
        else:
            self.convert_btn.configure(state="normal", bg=C_TEAL)

    def _start_convert(self) -> None:
        if self._busy:
            return
        in_str = self.input_var.get().strip().strip('"')
        out_str = self.output_var.get().strip().strip('"')
        if not in_str:
            messagebox.showwarning("ورودی نامشخص", "لطفاً ابتدا یک فایل HTML انتخاب کنید.")
            return
        in_path = pathlib.Path(in_str)
        if not in_path.is_file():
            messagebox.showerror("خطا", f"فایل پیدا نشد:\n{in_path}")
            return
        ext = self._target_ext()
        out_path = pathlib.Path(out_str) if out_str else in_path.with_suffix(ext)
        self.output_var.set(str(out_path))

        opts = ConvertOptions(
            input_path=in_path,
            output_path=out_path,
            output_format=self.format_var.get(),
            mode=self.mode_var.get(),
            render_type=self.render_var.get(),
            slide_ratio=self.ratio_var.get(),
            full_bleed=self.full_bleed_var.get(),
            hide_controls=self.hide_controls_var.get(),
            paper=self.paper_var.get(),
            margin=self.margin_var.get(),
            landscape=self.landscape_var.get(),
            browser_path=self.browser_var.get().strip() or None,
        )

        self._set_busy(True)
        self.progress.configure(value=0)
        self.pct_var.set("0%")
        self.status_var.set("در حال راه‌اندازی مرورگر...")

        def worker() -> None:
            def on_prog(cur: int, total: int, msg: str) -> None:
                pct = int((cur / max(1, total)) * 100) if total > 0 else 0
                self.root.after(0, lambda: (
                    self.progress.configure(value=pct),
                    self.pct_var.set(f"{pct}%"),
                    self.status_var.set(rtl(msg)),
                ))

            try:
                res_path, pages, mode = convert_html(opts, progress_cb=on_prog)
                size_kb = res_path.stat().st_size / 1024.0
                size_txt = f"{size_kb/1024:.2f} MB" if size_kb >= 1024 else f"{size_kb:.0f} KB"

                def done_ui() -> None:
                    self._last_output = res_path
                    self.progress.configure(value=100)
                    self.pct_var.set("100%")
                    self.status_var.set(rtl(f"✓ تکمیل شد: {pages} صفحه ({opts.output_format}) · {size_txt}"))
                    self._set_busy(False)
                    self.open_out_btn.configure(state="normal")
                    self.open_dir_btn.configure(state="normal")

                self.root.after(0, done_ui)
            except Exception as exc:
                err_msg = str(exc)

                def err_ui() -> None:
                    self._set_busy(False)
                    self.status_var.set("خطا در تبدیل فایل")
                    messagebox.showerror("خطا در تبدیل", err_msg)

                self.root.after(0, err_ui)

        threading.Thread(target=worker, daemon=True).start()

    def _open_output(self) -> None:
        if self._last_output and self._last_output.is_file():
            os.startfile(str(self._last_output))

    def _open_folder(self) -> None:
        if self._last_output and self._last_output.parent.is_dir():
            os.startfile(str(self._last_output.parent))

    def run(self) -> None:
        self.root.mainloop()


def run_cli(args: argparse.Namespace) -> int:
    _attach_parent_console()
    if not args.input:
        print("Error: input HTML file is required in CLI mode.", file=sys.stderr)
        return 1
    in_path = pathlib.Path(args.input).resolve()

    fmt = args.format
    if fmt is None:
        if args.output and pathlib.Path(args.output).suffix.lower() == ".pptx":
            fmt = "pptx-exact"
        else:
            fmt = "pdf"

    default_ext = ".pptx" if fmt.startswith("pptx") else ".pdf"
    out_path = pathlib.Path(args.output).resolve() if args.output else in_path.with_suffix(default_ext)

    opts = ConvertOptions(
        input_path=in_path,
        output_path=out_path,
        output_format=fmt,
        mode=args.mode,
        render_type=args.render,
        slide_ratio=args.slide_ratio,
        full_bleed=not args.framed,
        hide_controls=not args.keep_controls,
        paper=args.paper,
        margin=args.margin,
        landscape=args.landscape,
        scale=args.scale,
        browser_path=args.browser,
    )

    def on_prog(cur: int, total: int, msg: str) -> None:
        print(f"[{cur}/{total}] {msg}")

    try:
        res_path, pages, mode = convert_html(opts, progress_cb=on_prog)
        print(f"OK: {res_path} ({pages} pages, format={fmt}, mode={mode}, size={res_path.stat().st_size} bytes)")
        return 0
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1


def main() -> int:
    raw_args = sys.argv[1:]
    if not raw_args:
        Html2PdfApp().run()
        return 0

    if len(raw_args) == 1 and not raw_args[0].startswith("-") and pathlib.Path(raw_args[0]).is_file():
        Html2PdfApp(initial_input=raw_args[0], auto_start=True).run()
        return 0

    if any(a in ("-h", "--help") for a in raw_args):
        _attach_parent_console()
    parser = build_arg_parser()
    args = parser.parse_args(raw_args)
    if args.cli or args.output or args.format or any(a.startswith("-") for a in raw_args):
        return run_cli(args)

    Html2PdfApp(initial_input=args.input, auto_start=True).run()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
