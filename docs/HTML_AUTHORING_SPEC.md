# HTML Authoring Specification — Html2Pdf & PPTX Portable

This specification defines the conventions supported by **Html2Pdf & PPTX Portable v1.2.0** so human authors and AI coding agents produce clean, predictable PDF and PowerPoint outputs with zero silent clipping.

---

## 1. Document Mode vs. Slide Mode

The engine detects mode automatically (`--mode auto`):

| Pattern | Detected Mode | Behavior |
| :--- | :--- | :--- |
| 2 or more elements with class `.slide` | `slides` | One page/slide per `.slide` element; hides `.controls`, `#progress`, `.keyboard-hint`, `.speaker-notes`. |
| 0–1 `.slide` elements | `document` | Paginates continuously using `@page` CSS rules (or `--paper` / `--margin` overrides). |

Override explicitly with `--mode slides` or `--mode document`.

---

## 2. Recommended Slide Geometry & Safe-Area Margins

- Default `16:9` viewport: **`1536 × 864` CSS px** (maps cleanly to PowerPoint widescreen `13.333 × 7.5 in`).
- Use `box-sizing: border-box;` on `.slide`.
- Keep important text inside a **safe area of `48–64px` horizontal and `40–48px` vertical padding**.
- Avoid putting `overflow: visible` content outside the `.slide` box — run `--preflight-only` to catch overflow before export.

```html
<section class="slide active" data-notes="Key talking points for slide 1.">
  <!-- Content -->
</section>
```

---

## 3. Speaker Notes

Speaker notes are extracted in priority order:

1. `data-notes="..."` attribute on the `.slide` element (**recommended**).
2. A child element with class `.speaker-notes` or `[data-role="notes"]` (automatically hidden from visual rendering).
3. Fallback summary of `h1, h2, h3` headings on the slide.

---

## 4. RTL & Bidirectional (BiDi) Typography

- Declare direction and language at root: `<html lang="fa" dir="rtl">` (Persian) or `<html lang="ar" dir="rtl">` (Arabic).
- Wrap inline English phrases, product names, code snippets, or URLs inside RTL paragraphs with `<span dir="ltr">...</span>`.
- Set `dir="rtl"` explicitly on Persian/Arabic `<table>` elements so PowerPoint sets OOXML `<a:tblPr rtl="1"/>` and preserves column ordering.
- For offline or intranet use without Google Fonts, pass `--font-fallback "Tahoma"` (or `"IRANSans"`, `"Vazirmatn"`, etc.).

---

## 5. Tables, Inline SVG & Charts

- **Tables:** Use semantic `<table>`, `<thead>`, `<tbody>`, `<tr>`, `<th>`, `<td>` (supports `colspan`, `rowspan`, borders, fills, padding, and `dir="rtl"`). Converted to **native OOXML `<a:tbl>`**.
- **Simple Inline SVG:** Keep icons/diagrams free of `<filter>`, `<mask>`, `<animate>`, `<foreignObject>`, and keep element count ≤ 120. Converted to **OOXML `svgBlip` + crisp PNG fallback**.
- **Complex SVG / `<canvas>` Charts:** Automatically rasterized at 2× HiDPI PNG at exact geometry so visual fidelity is never dropped.

---

## 6. Hybrid Export Hints (`data-export`)

Control per-element export routing explicitly inside `pptx-hybrid`:

| Attribute | Effect |
| :--- | :--- |
| `data-export="raster"` | Forces the element (and its subtree) to be captured as a crisp 2× HiDPI PNG fallback. Ideal for intricate badges, CSS art, or decorative charts. |
| `data-export="native"` | Requests native PowerPoint mapping when structurally representable (`text`, `table`, `img`, `svg`, `box`). |

---

## 7. Effects Triggering Visual-Backdrop Separation

In `pptx-hybrid`, the engine keeps text, tables, links, and simple SVGs natively editable while automatically separating complex visual backgrounds (`backdrop-filter`, `radial-gradient`, `conic-gradient`, multi-layer `background-image`, heavy layered `box-shadow`, or `mix-blend-mode`) into a clean HiDPI backdrop layer beneath the editable foreground.

---

## 8. Strict Offline Compatibility

When running with `--offline-strict`, external `http://` and `https://` requests are blocked via CDP Fetch interception and logged in the preflight/fidelity report. For fully self-contained decks:

- Inline SVGs and small images as `data:` URIs or relative local files (`./assets/...`).
- Use system/locally installed fonts or supply `--font-fallback`.
