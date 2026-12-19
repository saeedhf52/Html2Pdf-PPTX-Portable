---
name: html2pdf-pptx
description: Generate compliant HTML slides or documents and run a closed-loop local preflight, export (Vector PDF / Hybrid PPTX), and fidelity audit workflow using Html2Pdf & PPTX Portable.
---

# Html2Pdf & PPTX Portable — AI Agent Workflow

Use this skill whenever asked to create professional PDFs or editable/hybrid PowerPoint (`.pptx`) decks locally from HTML/CSS (especially RTL Persian/Arabic or mixed BiDi content).

## Closed-Loop Workflow

1. **Author Compliant HTML** (see `docs/HTML_AUTHORING_SPEC.md`):
   - Presentations: wrap each slide in `<section class="slide">` (first slide gets `class="slide active"`). Design for `16:9` (`1536×864` px) with `overflow: hidden` and generous safe-area padding (`40–64px`).
   - Documents: omit `.slide` elements and declare `@page { size: A4; margin: 18mm; }`.
   - Speaker Notes: use `data-notes="..."` on `<section class="slide">` or a hidden `.speaker-notes` element.
   - RTL / BiDi: set `dir="rtl" lang="fa"` (or `lang="ar"`) on `<html>`, and wrap inline Latin tokens/URLs/code in `<span dir="ltr">...</span>`.
   - Hybrid hints: add `data-export="raster"` to intentionally complex decorative badges or diagrams that should stay pixel-exact PNG fallbacks; keep text, tables, and links native.

2. **Run Preflight Inspection**:
   - Via MCP: call `preflight_html(html_path="deck.html", slide_size="16:9", offline_strict=false)`
   - Via CLI:
     ```powershell
     Html2Pdf.exe deck.html --preflight-only --json --cli
     ```
   - Fix any reported `overflow`, `broken_image`, or `failed_font` errors in the source HTML before exporting.

3. **Export with Validation**:
   - Recommended PowerPoint default: `pptx-hybrid` (editable text, tables, links, and simple SVGs on top of crisp HiDPI fallback/backdrop layers for unsupported CSS effects).
   - Via MCP: call `convert_html(html_path="deck.html", output_path="deck.pptx", format="pptx-hybrid", validate=true)`
   - Via CLI:
     ```powershell
     Html2Pdf.exe deck.html -o deck.pptx --format pptx-hybrid --validate --json --cli
     ```
   - Use `--strict` in CI/agent loops if you want exit code `3` on unresolved preflight errors.

4. **Inspect Fidelity Report & Iterate**:
   - Via MCP: call `inspect_fidelity(report_path="deck.fidelity.json")`
   - Check `validation_passed`, `scores.structural_editability_score`, and `warnings[]`.
   - Note: `pixel_similarity_score` is honestly `null` because desktop PowerPoint rendering is not executed locally; use `structural_editability_score` and `preflight.warnings` to refine the HTML.

## Deterministic CLI Exit Codes

- `0` — Success
- `1` — Runtime / browser / conversion error
- `2` — Invalid arguments, missing input file, or malformed `--slides` range
- `3` — Preflight or validation failed while `--strict` was set
