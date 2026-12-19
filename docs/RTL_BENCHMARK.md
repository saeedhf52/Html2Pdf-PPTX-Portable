# Automated 15-Scenario RTL / Persian / Arabic Benchmark

`tests/rtl_benchmark/rtl_15_scenarios.html` and `tests/test_rtl_benchmark.py` validate **Persian**, **Arabic**, and **mixed RTL/LTR bidirectional typography** automatically across all 4 export modes:

- `pdf` (Vector PDF via Chrome/Edge CDP)
- `pptx-exact` (2× pixel-exact PPTX + Speaker Notes + clickable hotspots)
- `pptx-editable` (Generic RenderNode IR native shapes, tables, textboxes)
- `pptx-hybrid` (Native editable foreground + selective raster/backdrop fallback + fidelity audit)

## Covered Scenarios

| # | Scenario | Structural Verification |
| :--- | :--- | :--- |
| 1 | Pure Persian text (Iranian Persian) | Preserved Unicode string, `rtl="1"`, `<a:cs>` font binding |
| 2 | Pure Arabic text | Preserved Unicode string, `rtl="1"` |
| 3 | Mixed Persian + English inline runs | Separate directional runs (`lang="fa-IR"` / `lang="en-US"`) |
| 4 | Mixed Arabic + English inline runs | Separate directional runs |
| 5 | Persian & Eastern Arabic numerals (`۰-۹`, `٠-٩`) | Exact Unicode digits preserved |
| 6 | Latin numerals inside RTL sentences | Exact ASCII digits (`1.2.0`) preserved |
| 7 | Punctuation around RTL/LTR boundaries (`() «» ، ؛ : . ? !`) | Punctuation intact inside XML |
| 8 | Bold / italic / colored mixed runs | Run styling & color preserved |
| 9 | Hyperlinks inside RTL sentences | Valid external relationship in `slide*.xml.rels` |
| 10 | Multiline wrapped RTL paragraphs | Line-spacing & wrap-safe textbox geometry |
| 11 | RTL bulleted & numbered lists | Native `<a:buChar>` / bullet marker shapes |
| 12 | RTL tables (`dir="rtl"`) | Native `<a:tbl>` with `<a:tblPr ... rtl="1"/>` |
| 13 | Offline font fallback (`--font-fallback Tahoma`) | Strict offline render + fallback font applied |
| 14 | Heading hierarchies & font sizes | Distinct `sz` values across `h1/h2/h3/p` |
| 15 | Deeply nested `<span dir="ltr">` inside `dir="rtl"` | Inner `inner-42` token & surrounding Persian intact |

## Running the Benchmark

```powershell
python -m unittest tests/test_rtl_benchmark.py -v
```

All XML parts and relationship files inside every generated `.pptx` archive are strictly parsed with Python's `xml.etree.ElementTree.fromstring`.
