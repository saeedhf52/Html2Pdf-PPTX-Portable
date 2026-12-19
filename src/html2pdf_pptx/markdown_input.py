"""Lightweight pure-Python Markdown-to-HTML converter for slide decks and documents."""

from __future__ import annotations

import html
import re

_ARABIC_RE = re.compile(r"[\u0600-\u06FF]")


def _inline_md(text: str) -> str:
    esc = html.escape(text)
    esc = re.sub(r"`([^`]+)`", r"<code>\1</code>", esc)
    esc = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", esc)
    esc = re.sub(r"\*([^*]+)\*", r"<em>\1</em>", esc)
    esc = re.sub(r"\[([^\]]+)\]\((https?://[^)\s]+)\)", r'<a href="\2">\1</a>', esc)
    return esc


def _render_md_block(md: str) -> str:
    lines = md.splitlines()
    out: list[str] = []
    in_code = False
    in_ul = False
    in_ol = False
    table_rows: list[list[str]] = []

    def close_lists() -> None:
        nonlocal in_ul, in_ol
        if in_ul:
            out.append("</ul>")
            in_ul = False
        if in_ol:
            out.append("</ol>")
            in_ol = False

    def flush_table() -> None:
        nonlocal table_rows
        if not table_rows:
            return
        out.append("<table>")
        for r_i, row in enumerate(table_rows):
            tag = "th" if r_i == 0 else "td"
            out.append("<tr>" + "".join(f"<{tag}>{_inline_md(c)}</{tag}>" for c in row) + "</tr>")
        out.append("</table>")
        table_rows = []

    for raw in lines:
        s = raw.rstrip()
        if s.startswith("```"):
            close_lists()
            flush_table()
            if not in_code:
                out.append("<pre><code>")
                in_code = True
            else:
                out.append("</code></pre>")
                in_code = False
            continue
        if in_code:
            out.append(html.escape(s))
            continue

        stripped = s.strip()
        if not stripped:
            close_lists()
            flush_table()
            continue

        # Pipe table row
        if stripped.startswith("|") and stripped.endswith("|") and "|" in stripped[1:-1]:
            close_lists()
            cells = [c.strip() for c in stripped.strip("|").split("|")]
            if all(re.match(r"^:?-{2,}:?$", c) for c in cells if c):
                continue
            table_rows.append(cells)
            continue
        flush_table()

        m_h = re.match(r"^(#{1,4})\s+(.*)$", stripped)
        if m_h:
            close_lists()
            lvl = len(m_h.group(1))
            out.append(f"<h{lvl}>{_inline_md(m_h.group(2).strip())}</h{lvl}>")
            continue

        m_ul = re.match(r"^[-*+]\s+(.*)$", stripped)
        if m_ul:
            if in_ol:
                out.append("</ol>")
                in_ol = False
            if not in_ul:
                out.append("<ul>")
                in_ul = True
            out.append(f"<li>{_inline_md(m_ul.group(1).strip())}</li>")
            continue

        m_ol = re.match(r"^\d+\.\s+(.*)$", stripped)
        if m_ol:
            if in_ul:
                out.append("</ul>")
                in_ul = False
            if not in_ol:
                out.append("<ol>")
                in_ol = True
            out.append(f"<li>{_inline_md(m_ol.group(1).strip())}</li>")
            continue

        close_lists()
        out.append(f"<p>{_inline_md(stripped)}</p>")

    close_lists()
    flush_table()
    if in_code:
        out.append("</code></pre>")
    return "\n".join(out)


def markdown_to_html(md_text: str, title: str = "Presentation", mode: str = "auto") -> str:
    """Convert standalone Markdown into clean styled RTL/LTR HTML slides or document."""
    is_rtl = len(_ARABIC_RE.findall(md_text)) > 10
    direction = "rtl" if is_rtl else "ltr"
    lang = "fa" if is_rtl else "en"

    # Split on horizontal rule `---` to create presentation slides when present
    sections = [seg.strip() for seg in re.split(r"(?m)^\s*---\s*$", md_text) if seg.strip()]
    is_slides = mode == "slides" or (mode == "auto" and len(sections) >= 2)

    if is_slides:
        slides_html = "\n".join(
            f'<section class="slide{" active" if i == 0 else ""}">\n{_render_md_block(sec)}\n</section>'
            for i, sec in enumerate(sections)
        )
        body_css = """
        html, body { margin:0; padding:0; background:#0d222e; font-family: 'Vazirmatn','Segoe UI',Tahoma,sans-serif; }
        .slide { display:none; width:100vw; height:100vh; box-sizing:border-box; padding:56px 72px; background:#F8FAFB; color:#102B3A; }
        .slide.active { display:flex; flex-direction:column; justify-content:center; }
        .slide h1 { font-size:40px; margin:0 0 18px; color:#102B3A; border-bottom:4px solid #C69A50; padding-bottom:10px; }
        .slide h2 { font-size:30px; margin:0 0 14px; color:#1D7880; }
        .slide p, .slide li { font-size:21px; line-height:1.7; margin:6px 0; }
        table { border-collapse:collapse; width:100%; margin:18px 0; background:#fff; }
        th, td { border:1px solid #cbd5e1; padding:10px 14px; font-size:18px; text-align:start; }
        th { background:#102B3A; color:#fff; }
        code { font-family:Consolas,monospace; direction:ltr; unicode-bidi:embed; background:#e7eff2; padding:2px 6px; border-radius:4px; }
        pre { background:#0d222e; color:#edf4f6; padding:16px; border-radius:10px; direction:ltr; text-align:left; }
        pre code { background:transparent; color:inherit; padding:0; }
        """
        content = slides_html
    else:
        body_css = """
        @page { size: A4; margin: 18mm; }
        body { font-family: 'Vazirmatn','Segoe UI',Tahoma,sans-serif; color:#1B2C34; line-height:1.8; max-width:820px; margin:0 auto; padding:24px; }
        h1 { color:#102B3A; border-bottom:3px solid #1D7880; padding-bottom:8px; }
        h2 { color:#1D7880; margin-top:24px; }
        table { border-collapse:collapse; width:100%; margin:16px 0; }
        th, td { border:1px solid #cbd5e1; padding:8px 12px; text-align:start; }
        th { background:#102B3A; color:#fff; }
        code { font-family:Consolas,monospace; direction:ltr; unicode-bidi:embed; background:#eff4f5; padding:2px 5px; border-radius:4px; }
        pre { background:#0d222e; color:#edf4f6; padding:14px; border-radius:8px; direction:ltr; text-align:left; }
        pre code { background:transparent; color:inherit; }
        """
        content = _render_md_block(md_text)

    return (
        f'<!DOCTYPE html><html lang="{lang}" dir="{direction}"><head><meta charset="utf-8" />'
        f'<title>{html.escape(title)}</title><style>{body_css}</style></head>'
        f"<body>{content}</body></html>"
    )
