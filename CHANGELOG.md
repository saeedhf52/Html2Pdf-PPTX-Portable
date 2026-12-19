# Changelog

All notable changes to **Html2Pdf & PPTX Portable** will be documented in this file.

## [1.1.0] - 2026-12-19
### Added
- **Internationalization (`i18n.py`)**: Full **English (`en`)**, **Persian (`fa`)**, and **Arabic (`ar`)** UI support with dynamic LTR/RTL layout mirroring, persistent language preference, and `--lang` CLI flag.
- **About Dialog**: Built-in **About / درباره / حول** dialog detailing engine architecture, capabilities, version, MIT license, and direct GitHub link.
- **Multilingual Documentation & Social Preview**: Added `README.ar.md` and `assets/social_preview.png` OpenGraph banner.

## [1.0.0] - 2026-12-17
### Added
- **CDP Rendering Engine** (`cdp_engine.py`): Headless rendering via pre-installed Google Chrome or Microsoft Edge with zero bundled browser binaries.
- **PDF Export**:
  - Auto-detection of interactive `.slide` presentations vs. continuous documents (`@page` CSS aware).
  - Vector PDF mode (selectable text, clickable hyperlinks, deduplicated streams) and High-DPI 2x Screenshot PDF mode.
- **PowerPoint Export** (`pptx_builder.py`):
  - Pure-Python zero-dependency OOXML `.pptx` generator.
  - `pptx-exact`: Pixel-faithful 2x widescreen slides with automatic Speaker Notes and clickable transparent hyperlink hotspots.
  - `pptx-editable`: Native PowerPoint shapes, gradients, cropped images, bullet dots, and bidirectional RTL/LTR editable textboxes.
- **Modern Windows GUI, CLI & Drag-and-Drop** (`app.py`):
  - DPI-aware RTL-friendly Tkinter interface with interactive format cards, live HTML slide counter, pinned action bar, and CLI command generator.
  - Standardized multi-resolution hybrid BMP+PNG `app.ico` and Windows PE VersionInfo metadata.
