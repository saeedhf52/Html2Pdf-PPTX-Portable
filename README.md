<div align="center">

<img src="assets/logo.png" alt="Html2Pdf & PPTX Portable Logo" width="112" />

# Html2Pdf & PPTX Portable

**Local HTML Rendering & Export Engine for AI Documents and Presentations.**

*Pixel-perfect PDF. Editable PowerPoint. Hybrid when you need both. Native RTL. Fully local.*

*Editable where possible. Pixel-perfect where necessary.*

[![Windows x64](https://img.shields.io/badge/Platform-Windows%2010%2F11%20x64-0E2533?style=flat-square&logo=windows)](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases)
[![Version 1.2.0](https://img.shields.io/badge/Version-1.2.0-1D7880?style=flat-square)](CHANGELOG.md)
[![Portable Size](https://img.shields.io/badge/CI%20EXE-14.4%20MB-29B6BF?style=flat-square)](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases/tag/v1.2.0)
[![License: MIT](https://img.shields.io/badge/License-MIT-C69A50?style=flat-square)](LICENSE)
[![CI & Release](https://img.shields.io/github/actions/workflow/status/saeedhf52/Html2Pdf-PPTX-Portable/release.yml?style=flat-square&label=Build)](.github/workflows/release.yml)

**English** · [فارسی](README.fa.md) · [العربية](README.ar.md) | [🌐 Live Landing Page](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/) · [📱 Web App (PWA)](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/) · [📐 Authoring Spec](docs/HTML_AUTHORING_SPEC.md) · [🧭 RTL Benchmark](docs/RTL_BENCHMARK.md) · [🤖 Agent Skill](skills/html2pdf-pptx/SKILL.md)

</div>

---

## Why Html2Pdf & PPTX Portable?

Build your document or presentation in HTML/CSS — **preflight, validate, and export it locally** to professional PDF and PowerPoint without uploading your source or bundling another browser.

- **Local-First with Strict Offline Mode:** Source HTML and sensitive financial/enterprise reports stay on your device. Pass `--offline-strict` to intercept and block external `http://`/`https://` fetches via CDP and log every blocked URL.
- **Zero Bundled Browser (14.4 MB CI build):** Drives your already-installed Google Chrome, Microsoft Edge, or Brave over the Chrome DevTools Protocol (CDP) with pure-Python OOXML serialization.
- **Document + Deck Dual Engine:** Auto-detects interactive `.slide` decks and continuous `@page` A4/Letter/A3 documents (plus lightweight `.md` / `.markdown` input).
- **Three PowerPoint Fidelity Strategies:** **Exact 1:1** (`pptx-exact`), **Editable** (`pptx-editable`), and flagship **Hybrid** (`pptx-hybrid`).
- **Preflight Guard & Auto-Fit:** Catches slide overflow, broken `<img>` assets, and failed `document.fonts` before export, with optional `--auto-fit` scaling.
- **Honest Fidelity Audit (`*.fidelity.json`):** Machine-readable coverage, fallback inventory, and warnings. Clearly separates **Structural Editability Score** from pixel diffing (`pixel_similarity_score: null`).
- **Corporate `.pptx` Templates:** Inject generated slides cleanly onto an existing template's Slide Master and layout (`--template corporate.pptx`).
- **Tested for RTL:** Automated **15-scenario Persian / Arabic / Mixed BiDi benchmark** verified structurally across PDF, Exact, Editable, and Hybrid modes.
- **AI-Agent Native Ecosystem:** Deterministic CLI exit codes (`0/1/2/3`), `--json`, `--batch`, `--watch`, local stdio **MCP Server** (`--mcp` / `html2pdf-mcp`), `skills/html2pdf-pptx/SKILL.md`, and `docs/HTML_AUTHORING_SPEC.md`.

---

## Export Strategies Comparison

| Mode | Flag | Visual Fidelity | Editability | Best For |
| :--- | :--- | :--- | :--- | :--- |
| **Vector PDF** | `--format pdf --render vector` | High (native vector & fonts) | Selectable/searchable text & links | Academic papers, print reports, `@page A4` |
| **2× Screenshot PDF** | `--format pdf --render screenshot` | Pixel-exact (2× HiDPI) | Rasterized | Heavy Canvas/WebGL/CSS filter decks |
| **PowerPoint Exact** | `--format pptx-exact` | Pixel-exact (2× HiDPI) | Speaker Notes + clickable link hotspots | Final board presentations with locked layout |
| **PowerPoint Editable** | `--format pptx-editable` | Good (native shapes & linear gradients) | Native text, shapes, tables, SVGs, images | Decks needing full manual restyling in PowerPoint |
| **PowerPoint Hybrid ★** | `--format pptx-hybrid` | Very High (backdrop/raster fallback) | Editable text, tables, simple SVGs, links, notes | Modern CSS decks (glassmorphism, gradients, charts) |

---

## Architecture Pipeline

```text
HTML/CSS or Markdown
  → Chrome/Edge CDP Rendering (+ optional --offline-strict Fetch blocking)
  → Preflight Diagnostics (overflow, broken assets, fonts, optional --auto-fit)
  → Selector-Decoupled DOM + Computed CSS Extraction → RenderNode IR
  → Deterministic CapabilityAnalyzer (native vs. raster vs. backdrop)
  → Strategy Execution:
      A) Element-level Native + Selective HiDPI Raster Fallback
      B) Smart Visual-Backdrop Separation (hide foreground text/tables/SVGs,
         capture crisp backdrop PNG, place editable native objects on top)
  → Pure-Python OOXML Builder (+ optional Corporate .pptx Template Injection)
  → Optional Post-Export Fidelity Audit (*.fidelity.json)
```

---

## Quick Start

### Option 1: Portable Windows `.exe` (`14.4 MB` CI release, no Python required)
1. Download `Html2Pdf.exe` from [Releases](https://github.com/saeedhf52/Html2Pdf-PPTX-Portable/releases/tag/v1.2.0).
2. Double-click for the multilingual GUI (**English / فارسی / العربية**), or drag & drop any `.html`/`.htm` file onto `Html2Pdf.exe`.

### Option 2: Run from Source
```powershell
git clone https://github.com/saeedhf52/Html2Pdf-PPTX-Portable.git
cd Html2Pdf-PPTX-Portable
pip install -r requirements.txt
python src/html2pdf_pptx/app.py
```

### Option 3: Browser Web App (PWA — macOS / Linux / Mobile)
Open [saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/](https://saeedhf52.github.io/Html2Pdf-PPTX-Portable/app/). Runs 100% client-side for direct PDF, Vector Print PDF, PPTX Exact, and PPTX Editable. *(CDP features such as `pptx-hybrid`, `--offline-strict`, Preflight/Fidelity Audit, corporate `.pptx` templates, `--batch`/`--watch`, and stdio MCP require the desktop/CLI engine.)*

---

## CLI Reference & Exit Codes

```powershell
# Flagship Hybrid PPTX with validation report & machine-readable JSON
Html2Pdf.exe examples/sample_slides.html -o deck.pptx --format pptx-hybrid --validate --json --cli

# Preflight only (fail CI with exit code 3 on overflow/broken assets)
Html2Pdf.exe deck.html --preflight-only --strict --json --cli

# Strict offline mode + local RTL font fallback + slide subset + Auto-Fit
Html2Pdf.exe deck.html -o subset.pptx --format pptx-hybrid --offline-strict --font-fallback "Tahoma" --slides 1,3-6 --auto-fit --cli

# Corporate PowerPoint template / Slide Master injection
Html2Pdf.exe deck.html -o branded.pptx --format pptx-hybrid --template corporate.pptx --cli

# Batch directory conversion & live watch rebuild
Html2Pdf.exe ./decks -o ./out --batch --format pptx-hybrid --json --cli
Html2Pdf.exe deck.html -o deck.pdf --watch --cli

# Convert Markdown deck directly
Html2Pdf.exe slides.md -o slides.pdf --cli
```

| Flag | Values / Type | Default | Description |
| :--- | :--- | :--- | :--- |
| `-o`, `--output` | path | `<input>.pdf/.pptx` | Output file path (or directory with `--batch`) |
| `--format` | `pdf`, `pptx-exact`, `pptx-editable`, `pptx-hybrid` | Auto from `-o` or `pdf` | Output export format / strategy |
| `--mode` | `auto`, `slides`, `document` | `auto` | Slide deck vs. continuous `@page` document |
| `--render` | `vector`, `screenshot` | `vector` | PDF slide rendering method |
| `--slide-ratio` | `16:9`, `16:10`, `4:3` | `16:9` | Slide aspect ratio |
| `--framed` | flag | `false` | Keep original outer slide padding/frame |
| `--keep-controls` | flag | `false` | Keep `.controls` / `#progress` overlays |
| `--paper` | `css`, `a4`, `letter`, `a3` | `css` | Document PDF paper size |
| `--margin` | `css`, `default`, `minimal`, `none` | `css` | Document PDF page margin |
| `--landscape` | flag | `false` | Landscape orientation for documents |
| `--scale` | float | `2.0` | Device scale factor for screenshot / `pptx-exact` |
| `--slides` | string (e.g. `1,3-6,9`) | All | 1-based slide subset to export |
| `--auto-fit` | flag | `false` | Safely scale overflowing slides to fit viewport |
| `--offline-strict` | flag | `false` | Block external HTTP/HTTPS via CDP Fetch interception |
| `--font-fallback` | font name | `none` | Local RTL/system fallback font family |
| `--template` | `.pptx` path | `none` | Corporate PowerPoint template / Slide Master |
| `--validate` | flag | `false` | Run preflight & write `*.fidelity.json` report |
| `--report` | path | `<out>.fidelity.json` | Custom path for the fidelity/preflight JSON report |
| `--strict` | flag | `false` | Exit with code `3` when preflight/validation reports errors |
| `--preflight-only` | flag | `false` | Run preflight inspection without exporting |
| `--pdf-archival` | flag | `false` | Attach Dublin Core XMP archival metadata to PDFs |
| `--json` | flag | `false` | Emit machine-readable JSON only to stdout |
| `--batch` | flag | `false` | Batch-convert a directory or glob pattern |
| `--watch` | flag | `false` | Poll input file mtime and rebuild on save |
| `--mcp` | flag | `false` | Run zero-dependency stdio MCP server |
| `--browser` | path | Auto-detect | Custom `chrome.exe` or `msedge.exe` path |
| `--lang` | `en`, `fa`, `ar` | OS locale / `en` | Desktop GUI language |
| `--cli` | flag | `false` | Run strictly in headless CLI mode |

| Exit Code | Meaning |
| :--- | :--- |
| `0` | Success |
| `1` | Runtime / browser / conversion error |
| `2` | Invalid arguments, missing file, or malformed `--slides` range |
| `3` | Preflight or validation errors detected with `--strict` |

---

## AI-Agent Ecosystem (Local MCP Server + `SKILL.md`)

Run the zero-dependency stdio MCP server with `Html2Pdf.exe --mcp` (or `python src/html2pdf_pptx/mcp_server.py`, or `html2pdf-mcp` when installed as a package).

Example MCP client configuration (Claude Desktop / Cursor / Antigravity):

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

Exposed local tools:
- `preflight_html(html_path, slide_size, offline_strict)` — returns overflow, broken image, failed font, and blocked URL diagnostics.
- `convert_html(html_path, output_path, format, mode, template, auto_fit, offline_strict, validate, slides, font_fallback)` — exports and returns artifact path + fidelity summary.
- `inspect_fidelity(report_path)` — reads `*.fidelity.json` for agent self-correction loops.

See [`skills/html2pdf-pptx/SKILL.md`](skills/html2pdf-pptx/SKILL.md) and [`docs/HTML_AUTHORING_SPEC.md`](docs/HTML_AUTHORING_SPEC.md).

*Compatibility note: Works alongside HTML generated by ChatGPT, Claude, Gemini, Antigravity, Cursor, GitHub Copilot, and similar tools (no official partnership implied).*

---

## Automated 15-Scenario RTL Benchmark

See [`docs/RTL_BENCHMARK.md`](docs/RTL_BENCHMARK.md). `tests/test_rtl_benchmark.py` runs 15 Persian, Arabic, and mixed BiDi scenarios across `pdf` (vector), `pptx-exact`, `pptx-editable`, and `pptx-hybrid`, verifying Unicode preservation, `rtl="1"`, `<a:cs>` font bindings, `<a:tblPr ... rtl="1"/>`, hyperlinks, and strict XML parse validity.

```powershell
python -m unittest discover -s tests -p "test_*.py" -v
```

---

## Security, Privacy & Strict Offline Mode

All rendering runs locally using a temporary headless Chrome/Edge profile. No source HTML, images, or financial data are ever uploaded. When `--offline-strict` is enabled, CDP `Fetch.enable` blocks external `http://` and `https://` requests while keeping `file://`, `data:`, and `blob:` resources active, and lists every blocked external URL in the report.

---

## Transparent Limitations ("What Remains Rasterized?")

We deliberately prioritize **visual honesty over fake "100% editable" claims**. In `pptx-hybrid`, the following are preserved as crisp 2× HiDPI PNG fallbacks or separated backdrop layers because OOXML cannot represent them faithfully:

- WebGL scenes and `<canvas>` charts (e.g., Chart.js / ECharts canvas renders)
- CSS `filter` and `backdrop-filter` (glassmorphism blur)
- Complex `mask` / `mask-image` / polygon `clip-path` and `mix-blend-mode`
- Radial, conic, repeating, and multi-layer CSS gradients
- Complex `<svg>` containing `<filter>`, `<mask>`, `<animate>`, `<foreignObject>`, or >120 elements
- Advanced typography effects (`background-clip: text`, `-webkit-text-stroke`, vertical writing modes)
- **Pixel Similarity Metric:** `pixel_similarity_score` is honestly reported as `null` in `*.fidelity.json` because desktop PowerPoint is not invoked silently in the background.
- **Font Embedding:** Binary `.ttf`/`.eot` subset embedding into OOXML is omitted to preserve compatibility and compact size; use `--font-fallback` for offline RTL resilience.
- **Archival PDF:** `--pdf-archival` attaches Dublin Core XMP metadata via `pypdf` — it is **not** full ISO-certified PDF/A-2b validation.

---

## Repository Structure

```text
Html2Pdf-PPTX-Portable/
├── src/html2pdf_pptx/
│   ├── app.py                  # EN/FA/AR Tkinter GUI, tooltips, About modal & Power CLI
│   ├── i18n.py                 # English, Persian & Arabic localization
│   ├── cdp_engine.py           # Chrome/Edge CDP client, strict offline Fetch & pipeline
│   ├── render_model.py         # Generic RenderNode intermediate representation (IR)
│   ├── capability_analyzer.py  # Deterministic CSS/SVG/DOM capability classifier
│   ├── dom_extractor.py        # Selector-decoupled browser DOM/CSS inspector
│   ├── hybrid_engine.py        # Strategy A & Strategy B visual-backdrop orchestrator
│   ├── preflight.py            # Overflow, asset, font checks, auto-fit & slide range
│   ├── pptx_builder.py         # Pure-Python OOXML builder (tables, svgBlip, BiDi)
│   ├── template_loader.py      # Corporate .pptx Slide Master / Layout injector
│   ├── fidelity.py             # *.fidelity.json audit report & validation summary
│   ├── markdown_input.py       # Lightweight stdlib Markdown-to-HTML converter
│   └── mcp_server.py           # Zero-dependency stdio MCP JSON-RPC server
├── skills/html2pdf-pptx/       # Ready-to-use AI agent SKILL.md
├── docs/                       # Landing page, PWA (/app/), HTML spec & RTL benchmark
├── packaging/                  # Scoop & Winget manifests
├── tests/                      # Unit tests, 11 fixtures & 15-scenario RTL suite
└── build.ps1                   # Lightweight PyInstaller portable EXE builder
```

## License

Released under the [MIT License](LICENSE).
