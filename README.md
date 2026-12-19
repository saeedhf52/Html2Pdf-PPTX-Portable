<div align="center">

<img src="assets/logo.png" alt="Html2Pdf & PPTX Portable Logo" width="120" />

# Html2Pdf & PPTX Portable

**Lightweight, standalone Windows tool to convert HTML slide decks and articles into pixel-accurate PDF & PowerPoint (`.pptx`) — powered by your pre-installed Chrome or Microsoft Edge.**

[![Windows x64](https://img.shields.io/badge/Platform-Windows%2010%2F11%20x64-0E2533?style=flat-square&logo=windows)](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases)
[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-1D7880?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-C69A50?style=flat-square)](LICENSE)
[![CI & Release](https://img.shields.io/github/actions/workflow/status/saeedhf52/Html2Pdf-PPTX-Portable/release.yml?style=flat-square&label=Build)](.github/workflows/release.yml)

[🌐 Live Landing Page](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/) · [📱 Web App (PWA)](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/) · [🇸🇦 العربية (Arabic README)](README.ar.md) · [🇮🇷 فارسی (Persian README)](README.fa.md) · [🚀 Quick Start](#-quick-start) · [📊 Export Modes](#-export-modes-comparison) · [⌨️ CLI Reference](#%EF%B8%8F-cli-reference)

</div>

---

## ✨ About & Why Html2Pdf & PPTX Portable?

Most HTML-to-PDF/PPTX tools bundle a ~150 MB Chromium binary or break RTL (Arabic/Persian) typography, CSS grids, web fonts, and interactive `.slide` decks.

**Html2Pdf & PPTX Portable** talks directly to the **Chrome or Microsoft Edge** already installed on Windows over the Chrome DevTools Protocol (CDP), producing a **~19.5 MB portable `.exe`** with:

- **Zero Browser Download:** Automatically discovers `chrome.exe`, `msedge.exe`, or `brave.exe`.
- **Multilingual Interface (English · العربية · فارسی):** Live UI language switching (`EN | FA | AR`) with automatic LTR/RTL layout mirroring and an integrated **About** dialog.
- **Smart Slide Deck Stepping:** Detects `.slide` presentations, hides navigation chrome (`.controls`, `#progress`, `.keyboard-hint`), and exports each slide cleanly as one 16:9 / 16:10 / 4:3 page.
- **Document Mode (`@page` CSS aware):** Converts continuous HTML articles into paginated A4 / Letter / A3 vector PDFs.
- **Dual PowerPoint Modes (`pptx-exact` & `pptx-editable`):** Built on a zero-dependency pure-Python OOXML engine (`pptx_builder.py`).
- **Full RTL & Web Font Support:** Waits for `document.fonts.ready` and all `<img>` assets before capturing; handles bidirectional Arabic/Persian/English runs cleanly.
- **3 Ways to Run:** Modern Windows GUI, Drag-and-Drop onto `Html2Pdf.exe`, or headless CLI.

<div align="center">
  <img src="assets/demo.gif" alt="Html2Pdf & PPTX Portable Demo" width="680" />
</div>

---

## 📊 Export Modes Comparison

| Output Format | Flag | Text Selectable / Editable | Visual Fidelity | Extras |
| :--- | :--- | :--- | :--- | :--- |
| **Vector PDF** | `--format pdf --render vector` | ✅ Selectable & searchable | ✅ Native vector & web fonts | Clickable links, deduplicated assets |
| **Screenshot PDF** | `--format pdf --render screenshot` | ❌ Rasterized (2x HiDPI) | ✅ 100% pixel-identical | Best for heavy Canvas/WebGL/CSS filters |
| **PowerPoint Exact** | `--format pptx-exact` | Speaker notes + links | ✅ 100% pixel-identical | Auto Speaker Notes + transparent clickable link hotspots |
| **PowerPoint Editable** | `--format pptx-editable` | ✅ Native editable textboxes | ⚡ High (native shapes) | Native gradients, cropped images (`object-fit: cover`), RTL/LTR runs |

---

## 🚀 Quick Start

### Option 1: Portable `.exe` (No Python required)
1. Download `Html2Pdf.exe` from [Releases](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases).
2. **Double-click** `Html2Pdf.exe` for the GUI, **or drag & drop** any `.html` / `.htm` file onto `Html2Pdf.exe` for instant conversion.

### Option 2: Run from Source
```powershell
git clone https://github.com/saeedhf52/Html2Pdf-PPTX-Portable.git
cd Html2Pdf-PPTX-Portable
pip install -r requirements.txt
python src/html2pdf_pptx/app.py
```

---

## ⌨️ CLI Reference

```powershell
# Auto-detect slides vs document -> Vector PDF
Html2Pdf.exe examples/sample_slides.html -o presentation.pdf --cli

# High-DPI 2x Screenshot PDF
Html2Pdf.exe examples/sample_slides.html -o presentation_2x.pdf --render screenshot --cli

# PowerPoint Exact 1:1 (with Speaker Notes & clickable links)
Html2Pdf.exe examples/sample_slides.html -o presentation.pptx --format pptx-exact --cli

# PowerPoint Editable (native shapes, cropped images, editable RTL/LTR text)
Html2Pdf.exe examples/sample_slides.html -o presentation_edit.pptx --format pptx-editable --cli

# Academic Article -> A4 PDF honoring @page CSS
Html2Pdf.exe examples/sample_article.html -o article.pdf --cli
```

| Option | Values | Default | Description |
| :--- | :--- | :--- | :--- |
| `--format` | `pdf`, `pptx-exact`, `pptx-editable` | Auto from `-o` or `pdf` | Output format |
| `--mode` | `auto`, `slides`, `document` | `auto` | Slide deck vs continuous document |
| `--render` | `vector`, `screenshot` | `vector` | PDF slide rendering method |
| `--slide-ratio` | `16:9`, `16:10`, `4:3` | `16:9` | Slide aspect ratio |
| `--framed` | flag | `false` | Keep original outer slide padding/frame |
| `--keep-controls` | flag | `false` | Keep `.controls` / `#progress` overlay |
| `--paper` | `css`, `a4`, `letter`, `a3` | `css` | Document PDF paper size |
| `--margin` | `css`, `default`, `minimal`, `none` | `css` | Document PDF page margin |
| `--landscape` | flag | `false` | Landscape orientation for documents |
| `--scale` | float | `2.0` | DPI scale factor for screenshot / `pptx-exact` |
| `--browser` | path | Auto-detect | Custom `chrome.exe` or `msedge.exe` path |
| `--lang` | `en`, `fa`, `ar` | System locale / `en` | UI language (`English`, `فارسی`, `العربية`) |
| `--cli` | flag | `false` | Headless terminal mode |

---

## 🏗️ Architecture

```text
Html2Pdf-PPTX-Portable/
├── src/html2pdf_pptx/
│   ├── app.py            # Multilingual (EN/FA/AR) Tkinter GUI, About modal, Drag-and-Drop & CLI
│   ├── i18n.py           # English, Persian & Arabic translation bundles + OS locale detection
│   ├── cdp_engine.py     # Headless Chrome/Edge launcher, CDP WebSocket client & DOM extractor
│   ├── pptx_builder.py   # Zero-dependency pure-Python OOXML (.pptx) generator
│   ├── version_info.txt  # Windows PE VersionInfo metadata
│   ├── app.ico           # Hybrid BMP+PNG multi-resolution Windows icon (16..256px)
│   └── logo_48.png       # Header badge logo
├── assets/               # Logo, GUI screenshots & 1280x640 OpenGraph social preview
├── examples/             # Self-contained slide deck & A4 article samples
├── tests/                # Unit tests (no browser required)
├── .github/workflows/    # Automated Windows CI + Release .exe builder
└── build.ps1             # One-command PyInstaller build script
```

---

## 🛠️ Build the Portable `.exe` Yourself

```powershell
pip install -r requirements.txt pyinstaller
.\build.ps1
# Output: dist\Html2Pdf.exe
```

---

## 🤝 Contributing & License

Contributions are welcome! See [CONTRIBUTING.md](CONTRIBUTING.md) and [CHANGELOG.md](CHANGELOG.md).  
Released under the [MIT License](LICENSE).
