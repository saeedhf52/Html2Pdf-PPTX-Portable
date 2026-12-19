# Changelog

All notable changes to **Html2Pdf & PPTX Portable** will be documented in this file.

## [1.2.0] - 2026-12-19
### Added
- **Generic RenderNode IR & Capability Classifier** (`render_model.py`, `capability_analyzer.py`, `dom_extractor.py`): Decoupled PPTX extraction from hard-coded presentation selectors using computed CSS inspection and deterministic capability routing (`TEXT_NATIVE`, `SHAPE_NATIVE`, `IMAGE_NATIVE`, `SVG_NATIVE`, `TABLE_NATIVE`, `CHART_NATIVE`, `RASTER_FALLBACK`, `BACKDROP_LAYER`, `UNSUPPORTED`).
- **Flagship Hybrid PPTX Mode (`pptx-hybrid`)** (`hybrid_engine.py`): Combines native editable text, shapes, DrawingML tables (`<a:tbl>` with RTL ordering and merged cells), simple inline SVGs (`asvg:svgBlip` + PNG fallback), images, hyperlinks, and speaker notes (`data-notes` / `.speaker-notes`) with selective HiDPI raster fallback and **Smart Visual-Backdrop Separation** for glassmorphism (`backdrop-filter`), radial/conic/multi-layer gradients, and heavy shadows.
- **Preflight Engine, Auto-Fit & Slide Subset Control** (`preflight.py`): Detects vertical/horizontal overflow, broken `<img>` assets, and failed `document.fonts`; adds opt-in `--auto-fit` scaling, `--slides 1,3-6,9`, and `--preflight-only`.
- **Strict Offline Mode (`--offline-strict`)**: Uses CDP `Fetch.enable` interception to block external `http://`/`https://` requests and logs blocked URLs in preflight/fidelity reports.
- **Post-Export Fidelity Audit (`--validate`, `--report`)** (`fidelity.py`): Emits honest machine-readable `*.fidelity.json` reports distinguishing **Structural Editability Score** from `pixel_similarity_score: null` (no fabricated PowerPoint diff metrics).
- **Corporate `.pptx` Template Support (`--template`)** (`template_loader.py`): Pure-Python OOXML Slide Master / Layout injection preserving corporate themes and logos, with safe validation fallback on corrupt/exotic archives.
- **AI-Agent Ecosystem & Power CLI**:
  - Local stdio **MCP Server** (`mcp_server.py`, `--mcp`, `html2pdf-mcp`) exposing `preflight_html`, `convert_html`, and `inspect_fidelity`.
  - Ready-to-use **`skills/html2pdf-pptx/SKILL.md`** and **`docs/HTML_AUTHORING_SPEC.md`**.
  - Deterministic CLI exit codes (`0`/`1`/`2`/`3`), `--json`, `--batch`, `--watch`, `--font-fallback`, optional `--pdf-archival` XMP metadata, and lightweight `.md` Markdown input (`markdown_input.py`).
- **Automated 15-Scenario RTL Benchmark & 11 Test Fixtures** (`tests/rtl_benchmark/`, `tests/fixtures/`, `docs/RTL_BENCHMARK.md`): Verified across `pdf` (vector), `pptx-exact`, `pptx-editable`, and `pptx-hybrid` with strict OOXML XML parsing.
- **Updated Windows GUI & Multilingual About Dialog**: Compact 2×2 format selector with `pptx-hybrid`, engine/validation/template controls, and refreshed EN/FA/AR About modal.
- **Redesigned Landing Page (`docs/index.html`)**: Credible technical positioning, Exact vs. Editable vs. Hybrid matrix, architecture pipeline diagram, AI-agent workflow diagram, privacy/offline breakdown, and transparent "What Remains Rasterized?" section.

## [1.1.0] - 2026-12-19
### Added
- **Internationalization (`i18n.py`)**: Full **English (`en`)**, **Persian (`fa`)**, and **Arabic (`ar`)** UI support with dynamic LTR/RTL layout mirroring, persistent language preference, and `--lang` CLI flag.
- **About Dialog**: Built-in **About / درباره / حول** dialog detailing engine architecture, capabilities, version, MIT license, and direct GitHub link.
- **Multilingual Documentation & Social Preview**: Added `README.ar.md` and `assets/social_preview.png` OpenGraph banner.

## [1.0.0] - 2026-12-17
### Added
- **CDP Rendering Engine** (`cdp_engine.py`): Headless rendering via pre-installed Google Chrome or Microsoft Edge with zero bundled browser binaries.
- **PDF Export**: Vector PDF and High-DPI 2× Screenshot PDF for `.slide` decks and `@page` articles.
- **PowerPoint Export** (`pptx_builder.py`): Pure-Python OOXML generator with `pptx-exact` and `pptx-editable`.
- **Windows GUI, CLI & Drag-and-Drop** (`app.py`): DPI-aware Tkinter interface, hybrid BMP+PNG `app.ico`, and Windows PE VersionInfo metadata.
