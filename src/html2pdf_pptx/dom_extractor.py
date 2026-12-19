"""Selector-decoupled browser DOM/CSS extractor producing generic RenderNode IR."""

from __future__ import annotations

import base64
import re
from typing import Any

from capability_analyzer import CapabilityAnalyzer
from render_model import (
    BBox,
    CapabilityClass,
    RenderChart,
    RenderFallbackImage,
    RenderImage,
    RenderNode,
    RenderShape,
    RenderSlide,
    RenderSVG,
    RenderTable,
    RenderTableCell,
    RenderText,
    RenderTextParagraph,
    RenderTextRun,
)

_ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]")
_LATIN_RE = re.compile(r"[A-Za-z]")


def parse_css_rgba(val: str | None) -> tuple[str | None, int]:
    """Parse CSS rgb()/rgba() string into (RRGGBB, alpha_0_100000)."""
    if not val:
        return None, 100000
    m = re.match(r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*[,/]\s*([0-9.]+))?\s*\)", val.strip())
    if not m:
        return None, 100000
    r, g, b = int(m.group(1)), int(m.group(2)), int(m.group(3))
    a = float(m.group(4)) if m.group(4) is not None else 1.0
    if a <= 0.005:
        return None, 0
    hx = f"{min(255, r):02X}{min(255, g):02X}{min(255, b):02X}"
    return hx, int(round(min(1.0, max(0.0, a)) * 100000))


def parse_linear_gradient(bg_img: str | None) -> tuple[list[tuple[int, str]] | None, float]:
    """Parse a single simple CSS linear-gradient(...) into ([(pos_0_100000, hex), ...], angle_deg)."""
    if not bg_img or "linear-gradient" not in bg_img:
        return None, 115.0
    if any(k in bg_img.lower() for k in ("radial-gradient", "conic-gradient", "repeating-")):
        return None, 115.0
    start = bg_img.find("linear-gradient(")
    if start < 0:
        return None, 115.0
    inner = bg_img[start + len("linear-gradient(") :]
    depth = 1
    end_idx = len(inner)
    for i, ch in enumerate(inner):
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth == 0:
                end_idx = i
                break
    inner = inner[:end_idx]

    angle = 180.0
    deg_m = re.match(r"\s*(-?[0-9.]+)deg\s*,", inner)
    if deg_m:
        angle = float(deg_m.group(1))
        inner = inner[deg_m.end() :]
    else:
        dir_map = {
            "to top": 0.0,
            "to top right": 45.0,
            "to right": 90.0,
            "to bottom right": 135.0,
            "to bottom": 180.0,
            "to bottom left": 225.0,
            "to left": 270.0,
            "to top left": 315.0,
        }
        for kw, deg in dir_map.items():
            if inner.strip().lower().startswith(kw + ","):
                angle = deg
                inner = inner.split(",", 1)[1]
                break

    stops_raw: list[tuple[str, float | None]] = []
    for m in re.finditer(r"(rgba?\([^)]+\))\s*([0-9.]+%)?", inner):
        hx, alpha = parse_css_rgba(m.group(1))
        if hx and alpha > 0:
            pct = float(m.group(2).rstrip("%")) if m.group(2) else None
            stops_raw.append((hx, pct))

    if len(stops_raw) < 2:
        return None, angle
    stops: list[tuple[int, str]] = []
    n = len(stops_raw)
    for i, (hx, pct) in enumerate(stops_raw):
        p = int(round((pct / 100.0 if pct is not None else i / (n - 1)) * 100000))
        stops.append((p, hx))
    return stops, angle


def corner_adj_from_px(radius_px: float, w_px: float, h_px: float) -> int | None:
    if radius_px <= 0.5 or w_px <= 0 or h_px <= 0:
        return None
    short_side = min(w_px, h_px)
    return int(round(min(50000, max(0, (radius_px / short_side) * 100000))))


# Generic, selector-independent DOM extraction script.
# Always executed as an invoked IIFE inside CDP Runtime.evaluate.
EXTRACT_SLIDE_JS = r"""(() => {
    const slide = document.querySelector('.slide.active') || document.querySelector('.slide') || document.body;
    const rawSr = slide.getBoundingClientRect();
    const sr = {
        left: rawSr.left,
        top: rawSr.top,
        width: rawSr.width >= 10 ? rawSr.width : window.innerWidth,
        height: rawSr.height >= 10 ? rawSr.height : window.innerHeight,
    };
    sr.right = sr.left + sr.width;
    sr.bottom = sr.top + sr.height;
    const sc = getComputedStyle(slide);

    // Clear previous extraction tags
    slide.querySelectorAll('[data-h2p-id]').forEach(el => el.removeAttribute('data-h2p-id'));
    let idSeq = 1;
    function assignId(el) {
        let id = el.getAttribute('data-h2p-id');
        if (!id) {
            id = 'h2p_' + (idSeq++);
            el.setAttribute('data-h2p-id', id);
        }
        return id;
    }

    function selectorHint(el) {
        const tag = (el.tagName || 'node').toLowerCase();
        if (el.id) return tag + '#' + el.id;
        const cls = typeof el.className === 'string'
            ? el.className.trim().split(/\s+/).filter(Boolean).slice(0, 2).join('.')
            : '';
        return cls ? (tag + '.' + cls) : tag;
    }

    function parseZ(cs) {
        const z = parseInt(cs.zIndex, 10);
        return Number.isFinite(z) ? z : 0;
    }

    function isIgnoredChrome(el) {
        if (!el || el.nodeType !== Node.ELEMENT_NODE) return true;
        if (el.closest('.controls, #progress, .keyboard-hint, .nav-controls, .slide-controls, .speaker-notes, [data-h2p-ignore]')) {
            return true;
        }
        const tag = el.tagName.toLowerCase();
        if (tag === 'script' || tag === 'style' || tag === 'meta' || tag === 'link' || tag === 'noscript' || tag === 'template') {
            return true;
        }
        return false;
    }

    function hasAlpha(colStr) {
        if (!colStr) return false;
        const m = colStr.match(/rgba?\(\s*\d+\s*,\s*\d+\s*,\s*\d+(?:\s*[,/]\s*([0-9.]+))?\s*\)/);
        if (!m) return false;
        const a = m[1] !== undefined ? parseFloat(m[1]) : 1.0;
        return a > 0.005;
    }

    function isVisibleRect(el, cs) {
        if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity) <= 0.005) return false;
        const r = el.getBoundingClientRect();
        return r.width > 1 && r.height > 1 && r.right > sr.left && r.bottom > sr.top && r.left < sr.right && r.top < sr.bottom;
    }

    function extractPseudoBar(el, pseudo) {
        const ps = getComputedStyle(el, pseudo);
        if (!ps || ps.content === 'none' || ps.display === 'none' || ps.visibility === 'hidden') return null;
        const pw = parseFloat(ps.width) || 0;
        const ph = parseFloat(ps.height) || 0;
        if (pw <= 0.5 || ph <= 0.5) return null;
        const bgImg = ps.backgroundImage || 'none';
        const bgCol = ps.backgroundColor || 'rgba(0, 0, 0, 0)';
        if (bgImg === 'none' && !hasAlpha(bgCol)) return null;
        const r = el.getBoundingClientRect();
        const rightPx = parseFloat(ps.right);
        const leftPx = parseFloat(ps.left);
        const topPx = parseFloat(ps.top);
        let x = r.left;
        let y = r.top;
        if (Number.isFinite(topPx)) y = r.top + topPx;
        if (Number.isFinite(rightPx) && (!Number.isFinite(leftPx) || ps.left === 'auto')) {
            x = r.right - rightPx - pw;
        } else if (Number.isFinite(leftPx)) {
            x = r.left + leftPx;
        }
        return {
            x, y, w: pw, h: ph,
            bgColor: bgCol,
            bgImage: bgImg,
            radius: parseFloat(ps.borderTopLeftRadius) || 0,
            filter: ps.filter || 'none',
            backdropFilter: ps.backdropFilter || ps.webkitBackdropFilter || 'none',
            pseudo
        };
    }

    // Speaker notes priority: data-notes -> .speaker-notes -> heading summary
    let notes = '';
    const attrNotes = slide.getAttribute('data-notes');
    if (attrNotes && attrNotes.trim()) {
        notes = attrNotes.trim();
    } else {
        const noteEl = slide.querySelector('.speaker-notes, [data-role="notes"]');
        if (noteEl) {
            notes = (noteEl.textContent || '').trim();
        } else {
            const lines = [];
            slide.querySelectorAll('h1, h2, h3').forEach(h => {
                if (isIgnoredChrome(h)) return;
                const t = (h.innerText || '').trim();
                if (t && !lines.includes(t)) lines.push(t);
            });
            notes = lines.join('\n');
        }
    }

    // Links for clickable metadata
    const links = [];
    slide.querySelectorAll('a[href]').forEach(a => {
        if (isIgnoredChrome(a)) return;
        const href = a.href || '';
        if (!href || href.startsWith('javascript:')) return;
        const r = a.getBoundingClientRect();
        if (r.width > 1 && r.height > 1 && r.right > sr.left && r.bottom > sr.top && r.left < sr.right && r.top < sr.bottom) {
            links.push({ href, x: r.left - sr.left, y: r.top - sr.top, w: r.width, h: r.height });
        }
    });

    function getExportHint(el) {
        let cur = el;
        while (cur && cur !== slide.parentElement) {
            const h = cur.getAttribute && cur.getAttribute('data-export');
            if (h === 'raster' || h === 'native') {
                return cur === el ? h : null;
            }
            cur = cur.parentElement;
        }
        return null;
    }

    function hasInsideRasterSubtree(el) {
        const p = el.parentElement;
        if (!p) return false;
        const anc = p.closest('[data-export="raster"]');
        return anc && slide.contains(anc) && anc !== slide;
    }

    function getExplicitDir(node) {
        let cur = node;
        while (cur && cur !== slide.parentElement) {
            if (cur.nodeType === Node.ELEMENT_NODE) {
                const d = (cur.getAttribute('dir') || '').toLowerCase();
                if (d === 'ltr' || d === 'rtl') return d;
            }
            cur = cur.parentElement;
        }
        return null;
    }

    function extractInlineRuns(node, inheritStyle, runs) {
        if (node.nodeType === Node.TEXT_NODE) {
            const txt = node.nodeValue.replace(/\s+/g, ' ');
            if (txt) {
                runs.push({ text: txt, ...inheritStyle });
            }
            return;
        }
        if (node.nodeType !== Node.ELEMENT_NODE) return;
        if (isIgnoredChrome(node)) return;
        const tag = node.tagName.toLowerCase();
        if (tag === 'br') {
            runs.push({ text: '\n', ...inheritStyle });
            return;
        }
        if (tag === 'img' || tag === 'svg' || tag === 'canvas' || tag === 'table') return;
        const cs = getComputedStyle(node);
        if (cs.display === 'none' || cs.visibility === 'hidden') return;
        const ownDirAttr = (node.getAttribute('dir') || '').toLowerCase();
        let runDir = inheritStyle.dir;
        if (ownDirAttr === 'ltr' || ownDirAttr === 'rtl') {
            runDir = ownDirAttr;
        } else if (cs.unicodeBidi === 'isolate' || cs.unicodeBidi === 'bidi-override') {
            runDir = cs.direction === 'ltr' ? 'ltr' : 'rtl';
        }
        const st = {
            fontSize: parseFloat(cs.fontSize) || inheritStyle.fontSize,
            bold: (parseInt(cs.fontWeight, 10) || 400) >= 600 || tag === 'strong' || tag === 'b',
            italic: cs.fontStyle === 'italic' || tag === 'em' || tag === 'i',
            underline: (cs.textDecorationLine || '').includes('underline') || tag === 'u' || (tag === 'a' && (cs.textDecorationLine || '').includes('underline')),
            color: cs.color || inheritStyle.color,
            href: tag === 'a' ? (node.href || null) : inheritStyle.href,
            fontFamily: (cs.fontFamily || 'Vazirmatn').split(',')[0].replace(/['"]/g, '').trim(),
            dir: runDir
        };
        for (const ch of node.childNodes) {
            extractInlineRuns(ch, st, runs);
        }
    }

    function normalizeRuns(el, cs) {
        const runs = [];
        const baseDir = getExplicitDir(el) || (cs.direction === 'ltr' ? 'ltr' : 'rtl');
        const baseStyle = {
            fontSize: parseFloat(cs.fontSize) || 15,
            bold: (parseInt(cs.fontWeight, 10) || 400) >= 600,
            italic: cs.fontStyle === 'italic',
            underline: (cs.textDecorationLine || '').includes('underline'),
            color: cs.color || 'rgb(29,45,53)',
            href: el.tagName.toLowerCase() === 'a' ? (el.href || null) : null,
            fontFamily: (cs.fontFamily || 'Vazirmatn').split(',')[0].replace(/['"]/g, '').trim(),
            dir: baseDir
        };
        for (const ch of el.childNodes) {
            extractInlineRuns(ch, baseStyle, runs);
        }
        if (runs.length) {
            runs[0].text = runs[0].text.replace(/^\s+/, '');
            runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, '');
        }
        return runs.filter(x => x.text.length > 0);
    }

    function computeAlign(cs) {
        const ta = (cs.textAlign || '').toLowerCase();
        if (ta === 'center') return 'ctr';
        if (ta === 'justify') return 'just';
        if (ta === 'left') return 'l';
        if (ta === 'right') return 'r';
        if (ta === 'start') return cs.direction === 'ltr' ? 'l' : 'r';
        if (ta === 'end') return cs.direction === 'ltr' ? 'r' : 'l';
        return cs.direction === 'ltr' ? 'l' : 'r';
    }

    const result = {
        slideRect: { x: sr.left, y: sr.top, w: sr.width, h: sr.height },
        slideDir: getExplicitDir(slide) || (sc.direction === 'ltr' ? 'ltr' : 'rtl'),
        slideLang: slide.getAttribute('lang') || document.documentElement.getAttribute('lang') || '',
        slideBgColor: sc.backgroundColor,
        slideBgImage: sc.backgroundImage,
        slideBgBlendMode: sc.backgroundBlendMode || 'normal',
        slideFilter: sc.filter || 'none',
        beforeBar: extractPseudoBar(slide, '::before'),
        afterBar: extractPseudoBar(slide, '::after'),
        notes,
        links,
        boxes: [],
        images: [],
        svgs: [],
        canvases: [],
        tables: [],
        texts: [],
        bullets: []
    };

    const allEls = [...slide.querySelectorAll('*')];
    const tableSet = new Set();
    const svgSet = new Set();
    const canvasSet = new Set();
    const rasterSubtreeSet = new Set();

    // 1. Explicit data-export="raster" containers
    for (const el of allEls) {
        if (isIgnoredChrome(el)) continue;
        if (el.getAttribute('data-export') === 'raster' && el !== slide) {
            if (hasInsideRasterSubtree(el)) continue;
            const cs = getComputedStyle(el);
            if (!isVisibleRect(el, cs)) continue;
            const r = el.getBoundingClientRect();
            const id = assignId(el);
            rasterSubtreeSet.add(el);
            result.boxes.push({
                id,
                kind: 'box',
                selectorHint: selectorHint(el),
                exportHint: 'raster',
                x: r.left - sr.left, y: r.top - sr.top, w: r.width, h: r.height,
                bgColor: cs.backgroundColor, bgImage: cs.backgroundImage,
                filter: cs.filter || 'none',
                backdropFilter: cs.backdropFilter || cs.webkitBackdropFilter || 'none',
                mixBlendMode: cs.mixBlendMode || 'normal',
                backgroundBlendMode: cs.backgroundBlendMode || 'normal',
                maskImage: cs.maskImage || cs.webkitMaskImage || 'none',
                clipPath: cs.clipPath || 'none',
                transform: cs.transform || 'none',
                boxShadow: cs.boxShadow || 'none',
                radius: parseFloat(cs.borderTopLeftRadius) || 0,
                opacity: parseFloat(cs.opacity) || 1.0,
                zIndex: parseZ(cs),
                hasTextDescendants: Boolean((el.innerText || '').trim())
            });
        }
    }

    // 2. Tables
    for (const el of allEls) {
        if (el.tagName.toLowerCase() !== 'table' || isIgnoredChrome(el) || hasInsideRasterSubtree(el)) continue;
        if (el.parentElement && el.parentElement.closest('table')) continue;
        const cs = getComputedStyle(el);
        if (!isVisibleRect(el, cs)) continue;
        const tr = el.getBoundingClientRect();
        const id = assignId(el);
        tableSet.add(el);
        const dir = getExplicitDir(el) || (cs.direction === 'ltr' ? 'ltr' : 'rtl');

        const rowsData = [];
        const rowHeights = [];
        let maxCols = 0;
        const trEls = [...el.querySelectorAll('tr')].filter(row => row.closest('table') === el);
        for (const row of trEls) {
            const rr = row.getBoundingClientRect();
            rowHeights.push(Math.max(12, rr.height));
            const cells = [];
            let colSum = 0;
            for (const cell of row.children) {
                const ctag = cell.tagName.toLowerCase();
                if (ctag !== 'td' && ctag !== 'th') continue;
                const ccs = getComputedStyle(cell);
                const cr = cell.getBoundingClientRect();
                const csSpan = parseInt(cell.getAttribute('colspan') || '1', 10) || 1;
                const rsSpan = parseInt(cell.getAttribute('rowspan') || '1', 10) || 1;
                colSum += csSpan;
                const runs = normalizeRuns(cell, ccs);
                const fullTxt = runs.map(x => x.text).join('');
                const arN = (fullTxt.match(/[\u0600-\u06FF]/g) || []).length;
                const latN = (fullTxt.match(/[A-Za-z]/g) || []).length;
                const cellDir = getExplicitDir(cell) || dir;
                const isRtlCell = cellDir === 'rtl' && (arN > 0 || latN === 0);
                let valign = 'ctr';
                if (ccs.verticalAlign === 'top') valign = 't';
                else if (ccs.verticalAlign === 'bottom') valign = 'b';
                const borderCol = (parseFloat(ccs.borderBottomWidth) > 0) ? ccs.borderBottomColor
                    : (parseFloat(ccs.borderTopWidth) > 0 ? ccs.borderTopColor : null);
                const borderW = Math.max(parseFloat(ccs.borderBottomWidth) || 0, parseFloat(ccs.borderTopWidth) || 0);
                cells.push({
                    w: cr.width,
                    colspan: csSpan,
                    rowspan: rsSpan,
                    isHeader: ctag === 'th',
                    fillColor: ccs.backgroundColor,
                    borderColor: borderCol,
                    borderWidth: borderW,
                    valign,
                    align: computeAlign(ccs),
                    rtl: isRtlCell,
                    padL: parseFloat(ccs.paddingLeft) || 0,
                    padR: parseFloat(ccs.paddingRight) || 0,
                    padT: parseFloat(ccs.paddingTop) || 0,
                    padB: parseFloat(ccs.paddingBottom) || 0,
                    runs
                });
            }
            if (colSum > maxCols) maxCols = colSum;
            rowsData.push(cells);
        }

        // Derive approximate column widths from the first row that matches maxCols
        const colWidths = [];
        const fullRow = rowsData.find(rw => rw.reduce((a, c) => a + c.colspan, 0) === maxCols && rw.every(c => c.colspan === 1));
        if (fullRow) {
            for (const c of fullRow) colWidths.push(Math.max(16, c.w));
        } else if (maxCols > 0) {
            const avg = tr.width / maxCols;
            for (let i = 0; i < maxCols; i++) colWidths.push(Math.max(16, avg));
        }

        result.tables.push({
            id,
            kind: 'table',
            selectorHint: selectorHint(el),
            exportHint: getExportHint(el),
            x: tr.left - sr.left, y: tr.top - sr.top, w: tr.width, h: tr.height,
            rtl: dir === 'rtl',
            filter: cs.filter || 'none',
            transform: cs.transform || 'none',
            opacity: parseFloat(cs.opacity) || 1.0,
            zIndex: parseZ(cs),
            rows: rowsData,
            colWidths,
            rowHeights
        });
    }

    // 3. Inline SVGs
    for (const el of allEls) {
        if (el.tagName.toLowerCase() !== 'svg' || isIgnoredChrome(el) || hasInsideRasterSubtree(el)) continue;
        if (el.closest('table')) continue;
        if (el.parentElement && el.parentElement.closest('svg')) continue;
        const cs = getComputedStyle(el);
        if (!isVisibleRect(el, cs)) continue;
        const r = el.getBoundingClientRect();
        const id = assignId(el);
        svgSet.add(el);

        const clone = el.cloneNode(true);
        if (!clone.getAttribute('xmlns')) clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
        if (!clone.getAttribute('viewBox') && r.width > 0 && r.height > 0) {
            clone.setAttribute('viewBox', `0 0 ${Math.round(r.width)} ${Math.round(r.height)}`);
        }
        clone.setAttribute('width', String(Math.round(r.width)));
        clone.setAttribute('height', String(Math.round(r.height)));

        const hasFilter = Boolean(el.querySelector('filter, [filter]')) || (cs.filter && cs.filter !== 'none');
        const hasMask = Boolean(el.querySelector('mask, clipPath, [mask]'));
        const hasAnimate = Boolean(el.querySelector('animate, animateTransform, animateMotion, set'));
        const hasForeignObject = Boolean(el.querySelector('foreignObject'));
        const hasPattern = Boolean(el.querySelector('pattern'));
        const hasUnsupportedGradient = Boolean(el.querySelector('radialGradient'));
        const elementCount = el.querySelectorAll('*').length;

        result.svgs.push({
            id,
            kind: 'svg',
            selectorHint: selectorHint(el),
            exportHint: getExportHint(el),
            x: r.left - sr.left, y: r.top - sr.top, w: r.width, h: r.height,
            zIndex: parseZ(cs),
            opacity: parseFloat(cs.opacity) || 1.0,
            svgXml: clone.outerHTML,
            hasFilter,
            hasMask,
            hasAnimate,
            hasForeignObject,
            hasPattern,
            hasUnsupportedGradient,
            elementCount
        });
    }

    // 4. Canvases
    for (const el of allEls) {
        if (el.tagName.toLowerCase() !== 'canvas' || isIgnoredChrome(el) || hasInsideRasterSubtree(el)) continue;
        const cs = getComputedStyle(el);
        if (!isVisibleRect(el, cs)) continue;
        const r = el.getBoundingClientRect();
        const id = assignId(el);
        canvasSet.add(el);
        result.canvases.push({
            id,
            kind: 'canvas',
            selectorHint: selectorHint(el),
            exportHint: getExportHint(el),
            x: r.left - sr.left, y: r.top - sr.top, w: r.width, h: r.height,
            zIndex: parseZ(cs),
            opacity: parseFloat(cs.opacity) || 1.0
        });
    }

    // 5. Images
    for (const el of allEls) {
        if (el.tagName.toLowerCase() !== 'img' || isIgnoredChrome(el) || hasInsideRasterSubtree(el)) continue;
        if (el.closest('table') || el.closest('svg')) continue;
        const cs = getComputedStyle(el);
        if (!isVisibleRect(el, cs)) continue;
        if (!el.complete || el.naturalWidth === 0) continue;
        const r = el.getBoundingClientRect();
        const id = assignId(el);
        const parentLink = el.closest('a[href]');
        const parentRadius = (el.parentElement && getComputedStyle(el.parentElement).overflow === 'hidden')
            ? (parseFloat(getComputedStyle(el.parentElement).borderTopLeftRadius) || 0) : 0;
        const imgRadius = Math.max(parseFloat(cs.borderTopLeftRadius) || 0, parentRadius);
        result.images.push({
            id,
            kind: 'img',
            selectorHint: selectorHint(el),
            exportHint: getExportHint(el),
            x: r.left - sr.left, y: r.top - sr.top, w: r.width, h: r.height,
            radius: imgRadius,
            objectFit: cs.objectFit || 'fill',
            filter: cs.filter || 'none',
            maskImage: cs.maskImage || cs.webkitMaskImage || 'none',
            clipPath: cs.clipPath || 'none',
            mixBlendMode: cs.mixBlendMode || 'normal',
            href: parentLink ? (parentLink.href || null) : null,
            opacity: parseFloat(cs.opacity) || 1.0,
            zIndex: parseZ(cs)
        });
    }

    // 6. Generic visual boxes (completely independent of CSS class names)
    for (const el of allEls) {
        if (isIgnoredChrome(el) || hasInsideRasterSubtree(el)) continue;
        if (rasterSubtreeSet.has(el) || tableSet.has(el) || svgSet.has(el) || canvasSet.has(el)) continue;
        if (el.closest('table') || el.closest('svg')) continue;
        const tag = el.tagName.toLowerCase();
        if (tag === 'img' || tag === 'br' || tag === 'input' || tag === 'select' || tag === 'option') continue;

        const cs = getComputedStyle(el);
        if (!isVisibleRect(el, cs)) continue;
        const r = el.getBoundingClientRect();
        // Skip full-slide invisible wrapper divs
        if (tag === 'html' || tag === 'body') continue;

        const bgCol = cs.backgroundColor || 'rgba(0, 0, 0, 0)';
        const bgImg = cs.backgroundImage || 'none';
        const hasBg = hasAlpha(bgCol) || bgImg !== 'none';
        const bwT = parseFloat(cs.borderTopWidth) || 0;
        const bwR = parseFloat(cs.borderRightWidth) || 0;
        const bwB = parseFloat(cs.borderBottomWidth) || 0;
        const bwL = parseFloat(cs.borderLeftWidth) || 0;
        const hasBorder = (bwT > 0 && hasAlpha(cs.borderTopColor))
            || (bwR > 0 && hasAlpha(cs.borderRightColor))
            || (bwB > 0 && hasAlpha(cs.borderBottomColor))
            || (bwL > 0 && hasAlpha(cs.borderLeftColor));
        const backdropFilter = cs.backdropFilter || cs.webkitBackdropFilter || 'none';
        const cssFilter = cs.filter || 'none';
        const mixBlend = cs.mixBlendMode || 'normal';
        const bgBlend = cs.backgroundBlendMode || 'normal';
        const maskImg = cs.maskImage || cs.webkitMaskImage || 'none';
        const clipPath = cs.clipPath || 'none';
        const transform = cs.transform || 'none';
        const boxShadow = cs.boxShadow || 'none';
        const hasEffect = backdropFilter !== 'none' || cssFilter !== 'none' || mixBlend !== 'normal'
            || maskImg !== 'none' || clipPath !== 'none' || boxShadow !== 'none';

        // Include element pseudo-bars (::before/::after decorative markers or bullets)
        if (tag === 'li') {
            const liPseudo = extractPseudoBar(el, '::before');
            if (liPseudo && liPseudo.w <= 18 && liPseudo.h <= 18) {
                result.bullets.push({
                    x: liPseudo.x - sr.left,
                    y: liPseudo.y - sr.top,
                    w: liPseudo.w,
                    h: liPseudo.h,
                    color: liPseudo.bgColor,
                    isCircle: liPseudo.radius >= Math.min(liPseudo.w, liPseudo.h) / 2 - 1
                });
            }
        }

        if (!hasBg && !hasBorder && !hasEffect) continue;
        // Skip inline spans with tiny highlight unless they have background
        if (cs.display === 'inline' && !hasBg && !hasBorder) continue;

        const id = assignId(el);
        const radius = parseFloat(cs.borderTopLeftRadius) || 0;
        const hasTextDesc = Boolean((el.innerText || '').trim());

        result.boxes.push({
            id,
            kind: 'box',
            selectorHint: selectorHint(el),
            exportHint: getExportHint(el),
            x: r.left - sr.left, y: r.top - sr.top, w: r.width, h: r.height,
            bgColor: bgCol,
            bgImage: bgImg,
            borderTopColor: cs.borderTopColor, borderTopWidth: bwT,
            borderRightColor: cs.borderRightColor, borderRightWidth: bwR,
            borderBottomColor: cs.borderBottomColor, borderBottomWidth: bwB,
            borderLeftColor: cs.borderLeftColor, borderLeftWidth: bwL,
            radius,
            isCircle: radius >= Math.min(r.width, r.height) / 2 - 1 && Math.abs(r.width - r.height) <= Math.max(r.width, r.height) * 0.25,
            filter: cssFilter,
            backdropFilter,
            mixBlendMode: mixBlend,
            backgroundBlendMode: bgBlend,
            maskImage: maskImg,
            clipPath,
            transform,
            boxShadow,
            opacity: parseFloat(cs.opacity) || 1.0,
            zIndex: parseZ(cs),
            hasTextDescendants: hasTextDesc,
            isInline: cs.display === 'inline',
            tag
        });
    }

    // 7. Generic leaf text extraction (independent of class names)
    const BLOCK_TAGS = new Set(['div', 'section', 'article', 'header', 'footer', 'main', 'aside', 'nav', 'ul', 'ol', 'li', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'p', 'blockquote', 'figcaption', 'figure', 'dd', 'dt']);
    const chosenText = new Set();

    function hasBlockChild(el) {
        for (const ch of el.children) {
            const ctag = ch.tagName.toLowerCase();
            if (isIgnoredChrome(ch)) continue;
            const ccs = getComputedStyle(ch);
            if (ccs.display === 'none' || ccs.visibility === 'hidden') continue;
            if (ctag === 'table' || ctag === 'svg' || ctag === 'canvas' || ctag === 'img') continue;
            if (BLOCK_TAGS.has(ctag) || ccs.display === 'block' || ccs.display === 'flex' || ccs.display === 'grid' || ccs.display === 'list-item') {
                if ((ch.innerText || '').trim()) return true;
            }
        }
        return false;
    }

    function hasDirectText(el) {
        for (const ch of el.childNodes) {
            if (ch.nodeType === Node.TEXT_NODE && (ch.nodeValue || '').trim().length > 0) {
                return true;
            }
        }
        return false;
    }

    for (const el of allEls) {
        if (isIgnoredChrome(el) || hasInsideRasterSubtree(el)) continue;
        if (rasterSubtreeSet.has(el)) continue;
        if (el.closest('table') || el.closest('svg') || el.closest('canvas')) continue;
        const cs = getComputedStyle(el);
        if (!isVisibleRect(el, cs)) continue;
        const txt = (el.innerText || '').trim();
        if (!txt) continue;

        let p = el.parentElement;
        let skip = false;
        while (p && p !== slide) {
            if (chosenText.has(p)) { skip = true; break; }
            p = p.parentElement;
        }
        if (skip) continue;

        const blockCh = hasBlockChild(el);
        const directTxt = hasDirectText(el);
        if (blockCh && !directTxt) continue;
        // If inline element inside a block parent that will be extracted directly, skip it
        const tag = el.tagName.toLowerCase();
        if (cs.display === 'inline' && !BLOCK_TAGS.has(tag) && el.parentElement && el.parentElement !== slide) {
            const pcs = getComputedStyle(el.parentElement);
            if (!hasBlockChild(el.parentElement) && pcs.display !== 'none') continue;
        }
        // Only take container with mixed block+direct text if its direct text is meaningful
        if (blockCh && directTxt) {
            continue;
        }

        const runs = normalizeRuns(el, cs);
        if (!runs.length) continue;

        const r = el.getBoundingClientRect();
        const pl = parseFloat(cs.paddingLeft) || 0;
        const pr = parseFloat(cs.paddingRight) || 0;
        const pt = parseFloat(cs.paddingTop) || 0;
        const pb = parseFloat(cs.paddingBottom) || 0;
        const id = assignId(el);
        chosenText.add(el);

        const fullTxt = runs.map(x => x.text).join('');
        const arCount = (fullTxt.match(/[\u0600-\u06FF]/g) || []).length;
        const latCount = (fullTxt.match(/[A-Za-z]/g) || []).length;
        const explicitDir = getExplicitDir(el);
        const effDir = explicitDir || (cs.direction === 'ltr' ? 'ltr' : 'rtl');
        const isRtlPara = effDir === 'rtl' && (arCount >= latCount || arCount > 0 && latCount === 0 || (arCount > 0 && arCount > latCount * 0.25));

        const fs = parseFloat(cs.fontSize) || 15;
        const lhRaw = parseFloat(cs.lineHeight);
        const lineSpacingPct = Number.isFinite(lhRaw) && lhRaw > 0 ? Math.round((lhRaw / fs) * 100000) : null;

        let valign = 't';
        if ((cs.display === 'flex' || cs.display === 'inline-flex') && cs.alignItems === 'center') valign = 'ctr';
        else if (r.height > fs * 1.9 && cs.textAlign === 'center' && (cs.display === 'grid' || cs.display === 'flex')) valign = 'ctr';

        let bulletChar = null;
        if (tag === 'li' && cs.listStyleType && cs.listStyleType !== 'none') {
            if (cs.listStyleType === 'decimal') {
                const siblings = [...(el.parentElement ? el.parentElement.children : [])].filter(c => c.tagName.toLowerCase() === 'li');
                bulletChar = (siblings.indexOf(el) + 1) + '.';
            } else {
                bulletChar = '•';
            }
        }

        const strokeStr = cs.webkitTextStrokeWidth || '0px';
        const strokeW = parseFloat(strokeStr) || 0;

        result.texts.push({
            id,
            kind: 'text',
            selectorHint: selectorHint(el),
            exportHint: getExportHint(el),
            x: r.left - sr.left + pl,
            y: r.top - sr.top + pt,
            w: Math.max(8, r.width - pl - pr),
            h: Math.max(8, r.height - pt - pb),
            align: computeAlign(cs),
            rtl: isRtlPara,
            explicitDir: effDir,
            valign,
            lineSpacingPct,
            bulletChar,
            filter: cs.filter || 'none',
            transform: cs.transform || 'none',
            backgroundClip: cs.webkitBackgroundClip || cs.backgroundClip || 'border-box',
            textStrokeWidth: strokeW,
            writingMode: cs.writingMode || 'horizontal-tb',
            opacity: parseFloat(cs.opacity) || 1.0,
            zIndex: parseZ(cs),
            runs
        });
    }

    return result;
})()"""


def _resolve_font_name(raw_family: str | None, fallback: str | None = None) -> str:
    fn = (raw_family or "").strip().strip("'\"")
    if not fn or fn.lower() in ("system-ui", "-apple-system", "sans-serif"):
        return fallback or "Vazirmatn"
    if fn.lower() in ("georgia", "times new roman", "serif"):
        return "Georgia"
    if fn.lower() in ("consolas", "jetbrains mono", "courier new", "monospace"):
        return "Consolas"
    if fallback and fn.lower() in ("vazirmatn", "vazir", "iran sans", "iransans", "cairo", "tajawal", "noto naskh arabic"):
        return fallback
    return fn


def _build_runs(raw_runs: list[dict], font_scale: float, font_fallback: str | None = None) -> list[RenderTextRun]:
    out: list[RenderTextRun] = []
    for r in raw_runs:
        txt = r.get("text", "")
        if not txt:
            continue
        chx, _ = parse_css_rgba(r.get("color"))
        run_dir = str(r.get("dir") or "auto").lower()
        if run_dir not in ("ltr", "rtl"):
            run_dir = "auto"
        has_ar = bool(_ARABIC_RE.search(txt))
        has_lat = bool(_LATIN_RE.search(txt))
        if run_dir == "ltr" and not has_ar:
            lang = "en-US"
        elif has_ar:
            lang = "fa-IR"
        elif has_lat:
            lang = "en-US"
        else:
            lang = None
        out.append(
            RenderTextRun(
                text=txt,
                font_name=_resolve_font_name(r.get("fontFamily"), font_fallback),
                font_size_pt=max(6.5, float(r.get("fontSize") or 14.0) * 0.75 * font_scale),
                bold=bool(r.get("bold")),
                italic=bool(r.get("italic")),
                underline=bool(r.get("underline")),
                color=chx or "1D2D35",
                hyperlink=r.get("href"),
                direction=run_dir,
                lang=lang,
            )
        )
    return out


def _capture_clip_png(cdp: Any, x: float, y: float, w: float, h: float, vp_w: int, vp_h: int, scale: float = 2.0) -> bytes | None:
    cx = max(0.0, float(x))
    cy = max(0.0, float(y))
    cw = min(float(vp_w) - cx, float(w))
    ch = min(float(vp_h) - cy, float(h))
    if cw <= 1.0 or ch <= 1.0:
        return None
    shot = cdp.call(
        "Page.captureScreenshot",
        {
            "format": "png",
            "fromSurface": True,
            "clip": {"x": cx, "y": cy, "width": cw, "height": ch, "scale": scale},
        },
        timeout=30.0,
    )
    return base64.b64decode(shot["data"])


def build_render_slide(
    cdp: Any,
    raw: dict,
    slide_idx: int,
    analyzer: CapabilityAnalyzer,
    ppt_w_in: float,
    ppt_h_in: float,
    vp_w: int,
    vp_h: int,
    mode: str = "hybrid",  # hybrid | editable
    font_fallback: str | None = None,
    capture_images: bool = True,
) -> RenderSlide:
    """Convert raw extracted slide JSON into a typed RenderSlide with capability routing."""
    sr = raw.get("slideRect") or {"x": 0.0, "y": 0.0, "w": vp_w, "h": vp_h}
    slide_x = float(sr.get("x") or 0.0)
    slide_y = float(sr.get("y") or 0.0)
    slide_w = float(sr.get("w") or vp_w)
    slide_h = float(sr.get("h") or vp_h)
    font_scale = ppt_w_in / (vp_w / 96.0)

    rslide = RenderSlide(
        index=slide_idx,
        width_px=slide_w,
        height_px=slide_h,
        notes=str(raw.get("notes") or ""),
        links=list(raw.get("links") or []),
    )

    bg_stops, bg_ang = parse_linear_gradient(raw.get("slideBgImage"))
    if bg_stops:
        rslide.bg_grad_stops = bg_stops
        rslide.bg_grad_angle_deg = bg_ang
    else:
        bg_hex, _ = parse_css_rgba(raw.get("slideBgColor"))
        rslide.bg_color = bg_hex or "FFFFFF"

    classified_boxes: list[tuple[dict, CapabilityClass, str | None]] = []
    for bx in raw.get("boxes", []):
        cap, reason = analyzer.classify_element(bx)
        classified_boxes.append((bx, cap, reason))

    needs_backdrop = False
    backdrop_reasons: list[str] = []
    if mode == "hybrid":
        needs_backdrop, backdrop_reasons = analyzer.slide_needs_backdrop(raw, classified_boxes)

    rslide.needs_backdrop = needs_backdrop
    rslide.backdrop_reasons = backdrop_reasons
    rslide.strategy = "hybrid-backdrop" if needs_backdrop else ("hybrid-element" if mode == "hybrid" else "native")

    # Classify foreground elements
    text_items: list[tuple[dict, CapabilityClass, str | None]] = [
        (tx, *analyzer.classify_element(tx)) for tx in raw.get("texts", [])
    ]
    img_items: list[tuple[dict, CapabilityClass, str | None]] = [
        (im, *analyzer.classify_element(im)) for im in raw.get("images", [])
    ]
    svg_items: list[tuple[dict, CapabilityClass, str | None]] = [
        (sv, *analyzer.classify_element(sv)) for sv in raw.get("svgs", [])
    ]
    canvas_items: list[tuple[dict, CapabilityClass, str | None]] = [
        (cv, *analyzer.classify_element(cv)) for cv in raw.get("canvases", [])
    ]
    table_items: list[tuple[dict, CapabilityClass, str | None]] = [
        (tb, *analyzer.classify_element(tb)) for tb in raw.get("tables", [])
    ]

    # Nodes rendered natively as foreground overlays on top of backdrop
    fg_hide_ids: list[str] = []
    fg_transparent_text_ids: list[str] = []
    if needs_backdrop:
        for tx, cap, _ in text_items:
            if cap == CapabilityClass.TEXT_NATIVE and tx.get("id"):
                fg_transparent_text_ids.append(tx["id"])
        for tb, cap, _ in table_items:
            if cap == CapabilityClass.TABLE_NATIVE and tb.get("id"):
                fg_hide_ids.append(tb["id"])
        for im, cap, _ in img_items:
            if im.get("id") and cap == CapabilityClass.IMAGE_NATIVE:
                fg_hide_ids.append(im["id"])
        for sv, cap, _ in svg_items:
            if sv.get("id") and cap == CapabilityClass.SVG_NATIVE:
                fg_hide_ids.append(sv["id"])
        for cv, _, _ in canvas_items:
            if cv.get("id"):
                fg_hide_ids.append(cv["id"])
        for bx, cap, _ in classified_boxes:
            if bx.get("exportHint") == "raster" and bx.get("id"):
                fg_hide_ids.append(bx["id"])

    # --- Strategy B: Smart Visual-Backdrop Separation ---
    if needs_backdrop and capture_images:
        css_rules: list[str] = []
        if fg_transparent_text_ids:
            sel = ",".join(f'[data-h2p-id="{i}"]' for i in fg_transparent_text_ids)
            css_rules.append(f"{sel}, {sel} * {{ color: transparent !important; -webkit-text-fill-color: transparent !important; text-shadow: none !important; }}")
        if fg_hide_ids:
            sel = ",".join(f'[data-h2p-id="{i}"]' for i in fg_hide_ids)
            css_rules.append(f"{sel} {{ visibility: hidden !important; }}")
        # Also hide speaker notes chrome just in case
        css_rules.append(".speaker-notes, [data-role='notes'] { visibility: hidden !important; }")
        mask_css = "\n".join(css_rules)
        import json as _json

        cdp.eval_js(
            f"""(() => {{
                const s = document.createElement('style');
                s.id = '__h2p_backdrop_mask__';
                s.textContent = {_json.dumps(mask_css)};
                document.head.appendChild(s);
            }})()"""
        )
        cdp.eval_js("new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))", await_promise=True)
        try:
            bd_png = _capture_clip_png(cdp, slide_x, slide_y, slide_w, slide_h, vp_w, vp_h, scale=2.0)
            if bd_png:
                rslide.backdrop_png = bd_png
                rslide.nodes.append(
                    RenderFallbackImage(
                        node_id="backdrop_layer",
                        bbox=BBox(0.0, 0.0, slide_w, slide_h),
                        z_index=-100,
                        capability=CapabilityClass.BACKDROP_LAYER,
                        fallback_reason="; ".join(backdrop_reasons),
                        selector_hint=".slide",
                        data=bd_png,
                        ext="png",
                        is_backdrop=True,
                        name="BackdropLayer",
                    )
                )
        finally:
            cdp.eval_js("(() => { const s = document.getElementById('__h2p_backdrop_mask__'); if (s) s.remove(); })()")
            cdp.eval_js("new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))", await_promise=True)

    # --- Shapes (when NOT absorbed into full backdrop layer) ---
    if not needs_backdrop:
        # Slide pseudo-element accent bars
        for bar_key in ("beforeBar", "afterBar"):
            bar = raw.get(bar_key)
            if isinstance(bar, dict) and bar.get("w", 0) > 0 and bar.get("h", 0) > 0:
                bstops, bang = parse_linear_gradient(bar.get("bgImage"))
                bcol, balp = parse_css_rgba(bar.get("bgColor"))
                if bstops or (bcol and balp > 0):
                    rslide.nodes.append(
                        RenderShape(
                            node_id=f"pseudo_{bar_key}",
                            bbox=BBox(bar["x"] - slide_x, bar["y"] - slide_y, bar["w"], bar["h"]),
                            z_index=1,
                            geom="rect",
                            fill_color=bcol if not bstops else None,
                            fill_alpha=balp,
                            grad_stops=bstops,
                            grad_angle_deg=bang,
                            selector_hint=f".slide::{bar_key.replace('Bar', '')}",
                            name=f"Slide{bar_key}",
                        )
                    )

        for bx, cap, reason in classified_boxes:
            bw, bh = float(bx["w"]), float(bx["h"])
            bbox = BBox(float(bx["x"]), float(bx["y"]), bw, bh)
            rad = float(bx.get("radius") or 0.0)
            adj = corner_adj_from_px(rad, bw, bh)

            if cap == CapabilityClass.RASTER_FALLBACK and bx.get("exportHint") == "raster":
                png_bytes = _capture_clip_png(cdp, slide_x + bbox.x, slide_y + bbox.y, bw, bh, vp_w, vp_h, scale=2.0) if capture_images else b""
                rslide.nodes.append(
                    RenderFallbackImage(
                        node_id=bx["id"],
                        bbox=bbox,
                        z_index=int(bx.get("zIndex") or 0),
                        opacity=float(bx.get("opacity") or 1.0),
                        capability=CapabilityClass.RASTER_FALLBACK,
                        fallback_reason=reason,
                        selector_hint=bx.get("selectorHint", ""),
                        export_hint=bx.get("exportHint"),
                        data=png_bytes or b"",
                        ext="png",
                        corner_adj=adj,
                        name="RasterRegion",
                    )
                )
                continue

            if cap == CapabilityClass.RASTER_FALLBACK and mode == "hybrid" and not bx.get("hasTextDescendants"):
                png_bytes = _capture_clip_png(cdp, slide_x + bbox.x, slide_y + bbox.y, bw, bh, vp_w, vp_h, scale=2.0) if capture_images else b""
                rslide.nodes.append(
                    RenderFallbackImage(
                        node_id=bx["id"],
                        bbox=bbox,
                        z_index=int(bx.get("zIndex") or 0),
                        opacity=float(bx.get("opacity") or 1.0),
                        capability=CapabilityClass.RASTER_FALLBACK,
                        fallback_reason=reason,
                        selector_hint=bx.get("selectorHint", ""),
                        data=png_bytes or b"",
                        ext="png",
                        corner_adj=adj,
                        name="CssFallback",
                    )
                )
                continue

            grad_stops, grad_ang = parse_linear_gradient(bx.get("bgImage"))
            fill_hex, fill_alpha = parse_css_rgba(bx.get("bgColor"))
            b_t = float(bx.get("borderTopWidth") or 0.0)
            b_r = float(bx.get("borderRightWidth") or 0.0)
            b_b = float(bx.get("borderBottomWidth") or 0.0)
            b_l = float(bx.get("borderLeftWidth") or 0.0)

            line_hex = None
            line_alpha = 100000
            line_w_px = 0.0
            if b_t > 0 and b_b > 0:
                line_hex, line_alpha = parse_css_rgba(bx.get("borderTopColor"))
                line_w_px = b_t
            elif b_l > 0 and b_r > 0:
                line_hex, line_alpha = parse_css_rgba(bx.get("borderLeftColor"))
                line_w_px = b_l

            geom = "ellipse" if bx.get("isCircle") else ("roundRect" if rad > 0.5 else "rect")
            rot = analyzer.extract_rotation_deg(bx.get("transform"))

            if grad_stops or (fill_hex and fill_alpha > 0) or (line_hex and line_alpha > 0):
                rslide.nodes.append(
                    RenderShape(
                        node_id=bx["id"],
                        bbox=bbox,
                        z_index=int(bx.get("zIndex") or 0),
                        opacity=float(bx.get("opacity") or 1.0),
                        rotation_deg=rot,
                        capability=CapabilityClass.SHAPE_NATIVE,
                        fallback_reason=reason if cap != CapabilityClass.SHAPE_NATIVE else None,
                        selector_hint=bx.get("selectorHint", ""),
                        geom=geom,
                        corner_adj=adj if geom == "roundRect" else None,
                        fill_color=fill_hex if not grad_stops else None,
                        fill_alpha=fill_alpha,
                        grad_stops=grad_stops,
                        grad_angle_deg=grad_ang,
                        line_color=line_hex if line_alpha > 0 else None,
                        line_width_pt=max(0.75, line_w_px * 0.75) if line_hex else 0.0,
                        line_alpha=line_alpha,
                        name=str(bx.get("selectorHint") or "Shape")[:40],
                    )
                )

            # One-sided accent borders (e.g., callout border-right or timeline border-top)
            if b_r >= 2.0 and b_l < b_r:
                rhx, ralp = parse_css_rgba(bx.get("borderRightColor"))
                if rhx and ralp > 0:
                    rslide.nodes.append(
                        RenderShape(
                            node_id=bx["id"] + "_ar",
                            bbox=BBox(bbox.x + bw - b_r, bbox.y + 2, b_r, max(2.0, bh - 4)),
                            z_index=int(bx.get("zIndex") or 0) + 1,
                            geom="rect",
                            fill_color=rhx,
                            fill_alpha=ralp,
                            name="AccentRight",
                        )
                    )
            if b_l >= 2.0 and b_r < b_l:
                lhx, lalp = parse_css_rgba(bx.get("borderLeftColor"))
                if lhx and lalp > 0:
                    rslide.nodes.append(
                        RenderShape(
                            node_id=bx["id"] + "_al",
                            bbox=BBox(bbox.x, bbox.y + 2, b_l, max(2.0, bh - 4)),
                            z_index=int(bx.get("zIndex") or 0) + 1,
                            geom="rect",
                            fill_color=lhx,
                            fill_alpha=lalp,
                            name="AccentLeft",
                        )
                    )
            if b_t >= 2.5 and b_b < b_t:
                thx, talp = parse_css_rgba(bx.get("borderTopColor"))
                if thx and talp > 0:
                    rslide.nodes.append(
                        RenderShape(
                            node_id=bx["id"] + "_at",
                            bbox=BBox(bbox.x + 2, bbox.y, max(2.0, bw - 4), b_t),
                            z_index=int(bx.get("zIndex") or 0) + 1,
                            geom="rect",
                            fill_color=thx,
                            fill_alpha=talp,
                            name="AccentTop",
                        )
                    )

        # Bullet marker pseudo-elements
        for bi, bd in enumerate(raw.get("bullets", [])):
            bcol, _ = parse_css_rgba(bd.get("color"))
            if bcol:
                rslide.nodes.append(
                    RenderShape(
                        node_id=f"bullet_{bi}",
                        bbox=BBox(float(bd["x"]), float(bd["y"]), float(bd["w"]), float(bd["h"])),
                        z_index=2,
                        geom="ellipse" if bd.get("isCircle", True) else "rect",
                        fill_color=bcol,
                        name="BulletMarker",
                    )
                )
    else:
        # In backdrop mode, still capture explicit data-export="raster" standalone nodes
        for bx, cap, reason in classified_boxes:
            if bx.get("exportHint") == "raster":
                bw, bh = float(bx["w"]), float(bx["h"])
                bbox = BBox(float(bx["x"]), float(bx["y"]), bw, bh)
                png_bytes = _capture_clip_png(cdp, slide_x + bbox.x, slide_y + bbox.y, bw, bh, vp_w, vp_h, scale=2.0) if capture_images else b""
                rslide.nodes.append(
                    RenderFallbackImage(
                        node_id=bx["id"],
                        bbox=bbox,
                        z_index=int(bx.get("zIndex") or 0) + 5,
                        capability=CapabilityClass.RASTER_FALLBACK,
                        fallback_reason=reason,
                        selector_hint=bx.get("selectorHint", ""),
                        export_hint="raster",
                        data=png_bytes or b"",
                        ext="png",
                        name="RasterRegion",
                    )
                )

    # --- Images ---
    for im, cap, reason in img_items:
        bbox = BBox(float(im["x"]), float(im["y"]), float(im["w"]), float(im["h"]))
        adj = corner_adj_from_px(float(im.get("radius") or 0.0), bbox.w, bbox.h)
        raw_bytes = _capture_clip_png(cdp, slide_x + bbox.x, slide_y + bbox.y, bbox.w, bbox.h, vp_w, vp_h, scale=2.0) if capture_images else b""
        if cap == CapabilityClass.RASTER_FALLBACK:
            rslide.nodes.append(
                RenderFallbackImage(
                    node_id=im["id"],
                    bbox=bbox,
                    z_index=int(im.get("zIndex") or 0) + 2,
                    capability=CapabilityClass.RASTER_FALLBACK,
                    fallback_reason=reason,
                    selector_hint=im.get("selectorHint", ""),
                    data=raw_bytes or b"",
                    ext="png",
                    corner_adj=adj,
                    name="ImageFallback",
                )
            )
        else:
            rslide.nodes.append(
                RenderImage(
                    node_id=im["id"],
                    bbox=bbox,
                    z_index=int(im.get("zIndex") or 0) + 2,
                    capability=CapabilityClass.IMAGE_NATIVE,
                    selector_hint=im.get("selectorHint", ""),
                    data=raw_bytes or b"",
                    ext="png",
                    corner_adj=adj,
                    object_fit=str(im.get("objectFit") or "fill"),
                    hyperlink=im.get("href"),
                    name="Picture",
                )
            )

    # --- Canvases / Charts ---
    for cv, cap, reason in canvas_items:
        bbox = BBox(float(cv["x"]), float(cv["y"]), float(cv["w"]), float(cv["h"]))
        png_bytes = _capture_clip_png(cdp, slide_x + bbox.x, slide_y + bbox.y, bbox.w, bbox.h, vp_w, vp_h, scale=2.0) if capture_images else b""
        rslide.nodes.append(
            RenderChart(
                node_id=cv["id"],
                bbox=bbox,
                z_index=int(cv.get("zIndex") or 0) + 3,
                capability=CapabilityClass.RASTER_FALLBACK,
                fallback_reason=reason or "canvas/chart element",
                selector_hint=cv.get("selectorHint", ""),
                chart_kind="canvas",
                fallback_png=png_bytes or b"",
                name="CanvasChart",
            )
        )

    # --- Inline SVGs ---
    for sv, cap, reason in svg_items:
        bbox = BBox(float(sv["x"]), float(sv["y"]), float(sv["w"]), float(sv["h"]))
        png_bytes = _capture_clip_png(cdp, slide_x + bbox.x, slide_y + bbox.y, bbox.w, bbox.h, vp_w, vp_h, scale=2.0) if capture_images else b""
        if cap == CapabilityClass.SVG_NATIVE:
            rslide.nodes.append(
                RenderSVG(
                    node_id=sv["id"],
                    bbox=bbox,
                    z_index=int(sv.get("zIndex") or 0) + 3,
                    capability=CapabilityClass.SVG_NATIVE,
                    selector_hint=sv.get("selectorHint", ""),
                    svg_xml=str(sv.get("svgXml") or ""),
                    png_fallback=png_bytes or b"",
                    complexity_score=int(sv.get("elementCount") or 0),
                    name="SvgGraphic",
                )
            )
        else:
            rslide.nodes.append(
                RenderFallbackImage(
                    node_id=sv["id"],
                    bbox=bbox,
                    z_index=int(sv.get("zIndex") or 0) + 3,
                    capability=CapabilityClass.RASTER_FALLBACK,
                    fallback_reason=reason or "complex svg",
                    selector_hint=sv.get("selectorHint", ""),
                    data=png_bytes or b"",
                    ext="png",
                    name="ComplexSvgFallback",
                )
            )

    # --- Native Tables ---
    for tb, cap, reason in table_items:
        bbox = BBox(float(tb["x"]), float(tb["y"]), float(tb["w"]), float(tb["h"]))
        if cap == CapabilityClass.RASTER_FALLBACK:
            png_bytes = _capture_clip_png(cdp, slide_x + bbox.x, slide_y + bbox.y, bbox.w, bbox.h, vp_w, vp_h, scale=2.0) if capture_images else b""
            rslide.nodes.append(
                RenderFallbackImage(
                    node_id=tb["id"],
                    bbox=bbox,
                    z_index=int(tb.get("zIndex") or 0) + 4,
                    capability=CapabilityClass.RASTER_FALLBACK,
                    fallback_reason=reason,
                    selector_hint=tb.get("selectorHint", ""),
                    data=png_bytes or b"",
                    ext="png",
                    name="TableFallback",
                )
            )
            continue

        sx = ppt_w_in / vp_w
        sy = ppt_h_in / vp_h
        rows_ir: list[list[RenderTableCell]] = []
        for raw_row in tb.get("rows", []):
            row_ir: list[RenderTableCell] = []
            for c in raw_row:
                runs = _build_runs(c.get("runs", []), font_scale, font_fallback)
                fill_hx, fill_alp = parse_css_rgba(c.get("fillColor"))
                brd_hx, _ = parse_css_rgba(c.get("borderColor"))
                bw_pt = max(0.5, float(c.get("borderWidth") or 0.75) * 0.75) if brd_hx else 0.0
                pad_l = float(c.get("padL") or 0) * sx
                pad_r = float(c.get("padR") or 0) * sx
                pad_t = float(c.get("padT") or 0) * sy
                pad_b = float(c.get("padB") or 0) * sy
                row_ir.append(
                    RenderTableCell(
                        paragraphs=[
                            RenderTextParagraph(
                                runs=runs,
                                align=str(c.get("align") or ("r" if c.get("rtl") else "l")),
                                rtl=bool(c.get("rtl")),
                            )
                        ],
                        colspan=max(1, int(c.get("colspan") or 1)),
                        rowspan=max(1, int(c.get("rowspan") or 1)),
                        is_header=bool(c.get("isHeader")),
                        fill_color=fill_hx if fill_alp > 0 else None,
                        fill_alpha=fill_alp,
                        border_color=brd_hx,
                        border_width_pt=bw_pt,
                        valign=str(c.get("valign") or "ctr"),
                        padding_in=(max(0.02, pad_l), max(0.02, pad_r), max(0.02, pad_t), max(0.02, pad_b)),
                    )
                )
            rows_ir.append(row_ir)

        rslide.nodes.append(
            RenderTable(
                node_id=tb["id"],
                bbox=bbox,
                z_index=int(tb.get("zIndex") or 0) + 4,
                capability=CapabilityClass.TABLE_NATIVE,
                selector_hint=tb.get("selectorHint", ""),
                rows=rows_ir,
                col_widths_px=[float(w) for w in tb.get("colWidths", [])],
                row_heights_px=[float(h) for h in tb.get("rowHeights", [])],
                rtl=bool(tb.get("rtl")),
                name="Table",
            )
        )

    # --- Native Text ---
    for tx, cap, reason in text_items:
        bbox = BBox(float(tx["x"]), float(tx["y"]), float(tx["w"]), float(tx["h"]))
        if cap == CapabilityClass.RASTER_FALLBACK and mode == "hybrid":
            png_bytes = _capture_clip_png(cdp, slide_x + bbox.x, slide_y + bbox.y, bbox.w, bbox.h, vp_w, vp_h, scale=2.0) if capture_images else b""
            rslide.nodes.append(
                RenderFallbackImage(
                    node_id=tx["id"],
                    bbox=bbox,
                    z_index=int(tx.get("zIndex") or 0) + 10,
                    capability=CapabilityClass.RASTER_FALLBACK,
                    fallback_reason=reason,
                    selector_hint=tx.get("selectorHint", ""),
                    data=png_bytes or b"",
                    ext="png",
                    name="TextEffectFallback",
                )
            )
            continue

        runs = _build_runs(tx.get("runs", []), font_scale, font_fallback)
        if not runs:
            continue
        rslide.nodes.append(
            RenderText(
                node_id=tx["id"],
                bbox=bbox,
                z_index=int(tx.get("zIndex") or 0) + 10,
                opacity=float(tx.get("opacity") or 1.0),
                rotation_deg=analyzer.extract_rotation_deg(tx.get("transform")),
                capability=CapabilityClass.TEXT_NATIVE,
                selector_hint=tx.get("selectorHint", ""),
                paragraphs=[
                    RenderTextParagraph(
                        runs=runs,
                        align=str(tx.get("align") or "r"),
                        rtl=bool(tx.get("rtl")),
                        line_spacing_pct=tx.get("lineSpacingPct"),
                        bullet_char=tx.get("bulletChar"),
                    )
                ],
                valign=str(tx.get("valign") or "t"),
                name="TextBox",
            )
        )

    # Sort deterministically: backdrop first, then z_index
    rslide.nodes.sort(key=lambda n: n.z_index)
    return rslide
