import { buildPdfFromJpegs, buildPptx, dataUrlToBytes } from "./binary_builders.js";

const SLIDE_VP = {
  "16:9": { vpW: 1536, vpH: 864, pdfWpt: 1152, pdfHpt: 648, pptWIn: 13.333333, pptHIn: 7.5 },
  "16:10": { vpW: 1536, vpH: 960, pdfWpt: 1152, pdfHpt: 720, pptWIn: 13.333333, pptHIn: 8.333333 },
  "4:3": { vpW: 1152, vpH: 864, pdfWpt: 864, pdfHpt: 648, pptWIn: 10.0, pptHIn: 7.5 },
};

const A4_VP = { vpW: 794, vpH: 1123, pdfWpt: 595.28, pdfHpt: 841.89 };

export function inspectHtmlString(html) {
  const slideMatches = html.match(/<\w+[^>]*class\s*=\s*["'][^"']*(?<![\w-])slide(?![\w-])/gi) || [];
  const tMatch = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  const title = tMatch ? tMatch[1].replace(/\s+/g, " ").trim() : "Document";
  return { slideCount: slideMatches.length, title };
}

export function patchHtmlWithAssets(html, assetMap) {
  if (!assetMap || assetMap.size === 0) return html;
  let out = html;
  for (const [key, dataUrl] of assetMap.entries()) {
    const escaped = key.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    // Match exact relative path or suffix after /
    const re = new RegExp(`(["'(])(?:[^"'()]*\\/)?${escaped}(["')])`, "gi");
    out = out.replace(re, `$1${dataUrl}$2`);
  }
  return out;
}

function parseCssRgba(val) {
  if (!val) return { hex: null, alpha: 100000 };
  const m = String(val).trim().match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([0-9.]+))?\s*\)/);
  if (!m) return { hex: null, alpha: 100000 };
  const r = Math.min(255, +m[1]);
  const g = Math.min(255, +m[2]);
  const b = Math.min(255, +m[3]);
  const a = m[4] !== undefined ? parseFloat(m[4]) : 1.0;
  if (a <= 0.005) return { hex: null, alpha: 0 };
  const hex = [r, g, b].map(v => v.toString(16).padStart(2, "0").toUpperCase()).join("");
  return { hex, alpha: Math.round(Math.min(1, Math.max(0, a)) * 100000) };
}

function parseLinearGradient(bgImg) {
  if (!bgImg || !bgImg.includes("linear-gradient")) return { stops: null, angle: 115 };
  const start = bgImg.indexOf("linear-gradient(");
  if (start < 0) return { stops: null, angle: 115 };
  const tail = bgImg.slice(start + "linear-gradient(".length);
  let depth = 1, end = tail.length;
  for (let i = 0; i < tail.length; i++) {
    if (tail[i] === "(") depth++;
    else if (tail[i] === ")") { depth--; if (depth === 0) { end = i; break; } }
  }
  let inner = tail.slice(0, end);
  let angle = 180;
  const dm = inner.match(/^\s*([0-9.]+)deg\s*,/);
  if (dm) { angle = parseFloat(dm[1]); inner = inner.slice(dm[0].length); }
  const stopsRaw = [];
  const re = /(rgba?\([^)]+\))\s*([0-9.]+%)?/g;
  let m;
  while ((m = re.exec(inner)) !== null) {
    const { hex, alpha } = parseCssRgba(m[1]);
    if (hex && alpha > 0) stopsRaw.push([hex, m[2] ? parseFloat(m[2]) : null]);
  }
  if (stopsRaw.length < 2) return { stops: null, angle };
  const n = stopsRaw.length;
  const stops = stopsRaw.map(([hx, pct], i) => [
    Math.round((pct !== null ? pct / 100 : i / (n - 1)) * 100000),
    hx,
  ]);
  return { stops, angle };
}

function cornerAdjFromPx(radiusPx, wPx, hPx) {
  if (radiusPx <= 0.5 || wPx <= 0 || hPx <= 0) return null;
  const shortSide = Math.min(wPx, hPx);
  return Math.round(Math.min(50000, Math.max(0, (radiusPx / shortSide) * 100000)));
}

export class SandboxRenderer {
  constructor(iframe) {
    this.iframe = iframe;
    this.mode = "document";
    this.slideCount = 0;
    this.currentSlide = 0;
    this.vpW = 1536;
    this.vpH = 864;
  }

  async load(html, { assetMap = null, ratio = "16:9", mode = "auto", hideControls = true, fullBleed = true } = {}) {
    const patched = patchHtmlWithAssets(html, assetMap);
    const info = inspectHtmlString(patched);
    const spec = SLIDE_VP[ratio] || SLIDE_VP["16:9"];
    const detected = mode === "auto" ? (info.slideCount >= 2 ? "slides" : "document") : mode;
    this.mode = detected;

    if (detected === "slides") {
      this.vpW = spec.vpW;
      this.vpH = spec.vpH;
    } else {
      this.vpW = A4_VP.vpW;
      this.vpH = A4_VP.vpH;
    }

    this.iframe.style.width = `${this.vpW}px`;
    this.iframe.style.height = `${this.vpH}px`;

    await new Promise((resolve) => {
      const done = () => resolve();
      this.iframe.addEventListener("load", done, { once: true });
      this.iframe.srcdoc = patched;
    });

    const doc = this.iframe.contentDocument;
    try { await doc.fonts.ready; } catch (e) {}
    const imgs = [...doc.images];
    await Promise.all(imgs.map(img => {
      if (img.complete) return Promise.resolve();
      return new Promise(res => {
        img.addEventListener("load", res, { once: true });
        img.addEventListener("error", res, { once: true });
        setTimeout(res, 6000);
      });
    }));

    const slides = [...doc.querySelectorAll(".slide")];
    this.slideCount = slides.length;
    this.currentSlide = 0;

    if (this.mode === "slides" && this.slideCount >= 1) {
      const cssParts = [
        `.slide.active { animation: none !important; transition: none !important; }`,
      ];
      if (hideControls) {
        cssParts.push(`.controls, #progress, .keyboard-hint, .nav-controls, .slide-controls { display: none !important; }`);
      }
      if (fullBleed) {
        cssParts.push(
          `html, body { width: 100% !important; height: 100% !important; margin: 0 !important; padding: 0 !important; overflow: hidden !important; }` +
          `#presentation { width: 100vw !important; height: 100vh !important; padding: 0 !important; margin: 0 !important; background: transparent !important; }` +
          `.slide { width: 100vw !important; height: 100vh !important; border-radius: 0 !important; box-shadow: none !important; }`
        );
      }
      const st = doc.createElement("style");
      st.id = "__pwa_override__";
      st.textContent = cssParts.join("\n");
      doc.head.appendChild(st);
      await this.goToSlide(0);
    }

    await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
    return {
      mode: this.mode,
      slideCount: this.slideCount,
      title: doc.title || info.title,
      vpW: this.vpW,
      vpH: this.vpH,
    };
  }

  async goToSlide(idx) {
    const doc = this.iframe.contentDocument;
    if (!doc) return;
    const slides = [...doc.querySelectorAll(".slide")];
    if (!slides.length) return;
    const target = Math.max(0, Math.min(slides.length - 1, idx));
    slides.forEach((s, i) => {
      const active = i === target;
      s.classList.toggle("active", active);
      s.hidden = !active;
      s.setAttribute("aria-hidden", active ? "false" : "true");
    });
    this.currentSlide = target;
    await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
  }

  async _captureSlideJpeg(el, scale = 2) {
    const ms = window.modernScreenshot;
    if (!ms || !ms.domToJpeg) throw new Error("modern-screenshot library not loaded");
    return await ms.domToJpeg(el, { scale, quality: 0.94, fetch: { requestInit: { mode: "cors" } } });
  }

  async exportPdfDirect({ ratio = "16:9", scale = 2, onProgress = null } = {}) {
    const doc = this.iframe.contentDocument;
    const pages = [];

    if (this.mode === "slides" && this.slideCount >= 1) {
      const spec = SLIDE_VP[ratio] || SLIDE_VP["16:9"];
      for (let i = 0; i < this.slideCount; i++) {
        onProgress && onProgress(i + 1, this.slideCount);
        await this.goToSlide(i);
        const slideEl = doc.querySelector(".slide.active") || doc.body;
        const dataUrl = await this._captureSlideJpeg(slideEl, scale);
        pages.push({ jpegBytes: dataUrlToBytes(dataUrl), pageWpt: spec.pdfWpt, pageHpt: spec.pdfHpt });
      }
    } else {
      // Document mode: capture full document canvas and slice into A4 pages
      onProgress && onProgress(1, 2);
      const ms = window.modernScreenshot;
      const fullH = Math.max(doc.body.scrollHeight, doc.documentElement.scrollHeight, A4_VP.vpH);
      this.iframe.style.height = `${fullH}px`;
      await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
      const canvas = await ms.domToCanvas(doc.body, { scale: 2, width: A4_VP.vpW, height: fullH, backgroundColor: "#ffffff" });
      this.iframe.style.height = `${A4_VP.vpH}px`;

      const slicePxH = Math.round(A4_VP.vpH * 2);
      const totalPages = Math.max(1, Math.ceil(canvas.height / slicePxH));
      for (let p = 0; p < totalPages; p++) {
        onProgress && onProgress(p + 1, totalPages);
        const sliceCanvas = document.createElement("canvas");
        sliceCanvas.width = canvas.width;
        sliceCanvas.height = slicePxH;
        const ctx = sliceCanvas.getContext("2d");
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
        const sy = p * slicePxH;
        const sh = Math.min(slicePxH, canvas.height - sy);
        if (sh > 0) ctx.drawImage(canvas, 0, sy, canvas.width, sh, 0, 0, canvas.width, sh);
        const dataUrl = sliceCanvas.toDataURL("image/jpeg", 0.93);
        pages.push({ jpegBytes: dataUrlToBytes(dataUrl), pageWpt: A4_VP.pdfWpt, pageHpt: A4_VP.pdfHpt });
      }
    }

    return buildPdfFromJpegs(pages);
  }

  printNativeVectorPdf({ ratio = "16:9" } = {}) {
    const doc = this.iframe.contentDocument;
    if (!doc) return;
    const spec = SLIDE_VP[ratio] || SLIDE_VP["16:9"];
    const wIn = spec.vpW / 96;
    const hIn = spec.vpH / 96;

    const prevStyle = doc.getElementById("__pwa_print_style__");
    if (prevStyle) prevStyle.remove();

    if (this.mode === "slides" && this.slideCount >= 1) {
      const st = doc.createElement("style");
      st.id = "__pwa_print_style__";
      st.textContent = `
        @media print {
          @page { size: ${wIn}in ${hIn}in; margin: 0; }
          html, body { margin: 0 !important; padding: 0 !important; height: auto !important; overflow: visible !important; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
          #presentation { display: block !important; width: auto !important; height: auto !important; padding: 0 !important; overflow: visible !important; }
          .slide { display: block !important; width: ${wIn}in !important; height: ${hIn}in !important; page-break-after: always !important; break-after: page !important; border-radius: 0 !important; box-shadow: none !important; }
          .slide:last-child { page-break-after: auto !important; break-after: auto !important; }
          .controls, #progress, .keyboard-hint { display: none !important; }
        }
      `;
      doc.head.appendChild(st);
    }
    this.iframe.contentWindow.focus();
    this.iframe.contentWindow.print();
  }

  async exportPptxExact({ ratio = "16:9", scale = 2, onProgress = null } = {}) {
    const doc = this.iframe.contentDocument;
    const spec = SLIDE_VP[ratio] || SLIDE_VP["16:9"];
    const sx = spec.pptWIn / spec.vpW;
    const sy = spec.pptHIn / spec.vpH;
    const pptSlides = [];

    if (this.mode === "slides" && this.slideCount >= 1) {
      for (let i = 0; i < this.slideCount; i++) {
        onProgress && onProgress(i + 1, this.slideCount);
        await this.goToSlide(i);
        const slideEl = doc.querySelector(".slide.active") || doc.body;
        const dataUrl = await this._captureSlideJpeg(slideEl, scale);

        const notesLines = [];
        slideEl.querySelectorAll("h1,h2,h3,.takeaway,.callout p").forEach(el => {
          const t = (el.innerText || "").trim();
          if (t && !notesLines.includes(t)) notesLines.push(t);
        });
        const shapes = [];
        slideEl.querySelectorAll("a[href]").forEach(a => {
          const href = a.href || "";
          if (!href || href.startsWith("javascript:")) return;
          const r = a.getBoundingClientRect();
          if (r.width > 1 && r.height > 1 && r.right > 0 && r.bottom > 0 && r.left < spec.vpW && r.top < spec.vpH) {
            shapes.push({
              xIn: r.left * sx, yIn: r.top * sy, wIn: r.width * sx, hIn: r.height * sy,
              geom: "rect", hyperlink: href, name: "LinkHotspot",
            });
          }
        });
        pptSlides.push({
          images: [{ xIn: 0, yIn: 0, wIn: spec.pptWIn, hIn: spec.pptHIn, data: dataUrlToBytes(dataUrl), ext: "jpeg", name: `Slide${i + 1}` }],
          shapes,
          notes: notesLines.join("\n"),
        });
      }
    } else {
      const pdfPages = await this.exportPdfDirect({ ratio, scale, onProgress });
      for (let i = 0; i < pdfPages.length; i++) {
        pptSlides.push({
          images: [{ xIn: 0, yIn: 0, wIn: spec.pptWIn, hIn: spec.pptHIn, data: pdfPages[i].jpegBytes, ext: "jpeg", name: `Page${i + 1}` }],
          shapes: [],
          notes: "",
        });
      }
    }

    return buildPptx(pptSlides, { slideWIn: spec.pptWIn, slideHIn: spec.pptHIn, title: doc.title || "Presentation" });
  }

  async exportPptxEditable({ ratio = "16:9", onProgress = null } = {}) {
    if (this.mode !== "slides" || this.slideCount < 1) {
      return this.exportPptxExact({ ratio, onProgress });
    }
    const doc = this.iframe.contentDocument;
    const win = this.iframe.contentWindow;
    const spec = SLIDE_VP[ratio] || SLIDE_VP["16:9"];
    const sx = spec.pptWIn / spec.vpW;
    const sy = spec.pptHIn / spec.vpH;
    const fontScale = spec.pptWIn / (spec.vpW / 96);
    const pptSlides = [];

    for (let i = 0; i < this.slideCount; i++) {
      onProgress && onProgress(i + 1, this.slideCount);
      await this.goToSlide(i);
      const slide = doc.querySelector(".slide.active") || doc.body;
      const sc = win.getComputedStyle(slide);
      const bef = win.getComputedStyle(slide, "::before");

      const pptSlide = { bgColor: null, bgGradStops: null, bgGradAngleDeg: 115, images: [], shapes: [], notes: "" };
      const bgGrad = parseLinearGradient(sc.backgroundImage);
      if (bgGrad.stops) {
        pptSlide.bgGradStops = bgGrad.stops;
        pptSlide.bgGradAngleDeg = bgGrad.angle;
      } else {
        pptSlide.bgColor = parseCssRgba(sc.backgroundColor).hex || "F7F7F3";
      }

      // Images (hide figcaption overlay briefly, capture image box)
      const figcaps = [...slide.querySelectorAll("figcaption")];
      figcaps.forEach(e => { e.style.visibility = "hidden"; });
      for (const img of slide.querySelectorAll("img")) {
        const cs = win.getComputedStyle(img);
        if (cs.display === "none" || cs.visibility === "hidden") continue;
        const parent = img.closest(".photo, .cover-photo") || img.parentElement;
        const pcs = parent ? win.getComputedStyle(parent) : cs;
        const pr = (parent && (parent.classList.contains("photo") || parent.classList.contains("cover-photo")))
          ? parent.getBoundingClientRect() : img.getBoundingClientRect();
        if (pr.width <= 2 || pr.height <= 2) continue;
        try {
          const dataUrl = await this._captureSlideJpeg(parent && (parent.classList.contains("photo") || parent.classList.contains("cover-photo")) ? parent : img, 2);
          pptSlide.images.push({
            xIn: pr.left * sx, yIn: pr.top * sy, wIn: pr.width * sx, hIn: pr.height * sy,
            data: dataUrlToBytes(dataUrl), ext: "jpeg",
            cornerAdj: cornerAdjFromPx(parseFloat(pcs.borderTopLeftRadius) || 0, pr.width, pr.height),
            name: "Picture",
          });
        } catch (e) {}
      }
      figcaps.forEach(e => { e.style.visibility = ""; });

      // Boxes
      slide.querySelectorAll(".card,.feature,.metric,.phase,.callout,.takeaway,.label,.stage-step,.number,figcaption").forEach(el => {
        const cs = win.getComputedStyle(el);
        if (cs.display === "none" || cs.visibility === "hidden") return;
        const r = el.getBoundingClientRect();
        if (r.width <= 1 || r.height <= 1) return;
        const grad = parseLinearGradient(cs.backgroundImage);
        const fill = parseCssRgba(cs.backgroundColor);
        const bw = parseFloat(cs.borderTopWidth) || 0;
        const bbw = parseFloat(cs.borderBottomWidth) || 0;
        const border = (bw > 0 && bbw > 0) ? parseCssRgba(cs.borderTopColor) : { hex: null, alpha: 0 };
        const rad = parseFloat(cs.borderTopLeftRadius) || 0;
        const isCircle = rad >= Math.min(r.width, r.height) / 2 - 1;
        const geom = isCircle ? "ellipse" : (rad > 0.5 ? "roundRect" : "rect");

        if (grad.stops || (fill.hex && fill.alpha > 0) || (border.hex && border.alpha > 0)) {
          pptSlide.shapes.push({
            xIn: r.left * sx, yIn: r.top * sy, wIn: r.width * sx, hIn: r.height * sy,
            geom, cornerAdj: geom === "roundRect" ? cornerAdjFromPx(rad, r.width, r.height) : null,
            fillColor: grad.stops ? null : fill.hex, fillAlpha: fill.alpha,
            gradStops: grad.stops, gradAngleDeg: grad.angle,
            lineColor: border.alpha > 0 ? border.hex : null,
            lineWidthPt: border.hex ? Math.max(0.75, bw * 0.75) : 0,
            lineAlpha: border.alpha, name: "Box",
          });
        }
        const rw = parseFloat(cs.borderRightWidth) || 0;
        const lw = parseFloat(cs.borderLeftWidth) || 0;
        if (rw >= 2 && lw < rw) {
          const rc = parseCssRgba(cs.borderRightColor);
          if (rc.hex && rc.alpha > 0) {
            pptSlide.shapes.push({
              xIn: (r.left + r.width - rw) * sx, yIn: (r.top + 2) * sy,
              wIn: rw * sx, hIn: Math.max(2, r.height - 4) * sy,
              geom: "rect", fillColor: rc.hex, fillAlpha: rc.alpha, name: "AccentRight",
            });
          }
        }
        if (bw >= 2.5 && bbw < bw) {
          const tc = parseCssRgba(cs.borderTopColor);
          if (tc.hex && tc.alpha > 0) {
            pptSlide.shapes.push({
              xIn: (r.left + 2) * sx, yIn: r.top * sy,
              wIn: Math.max(2, r.width - 4) * sx, hIn: bw * sy,
              geom: "rect", fillColor: tc.hex, fillAlpha: tc.alpha, name: "AccentTop",
            });
          }
        }
      });

      // Slide right accent bar
      if (bef && bef.content !== "none" && parseFloat(bef.width) > 0) {
        const bw = parseFloat(bef.width);
        const bg = parseLinearGradient(bef.backgroundImage);
        const bc = parseCssRgba(bef.backgroundColor);
        pptSlide.shapes.push({
          xIn: (spec.vpW - bw) * sx, yIn: 0, wIn: bw * sx, hIn: spec.pptHIn,
          geom: "rect", fillColor: bg.stops ? null : bc.hex, fillAlpha: bc.alpha,
          gradStops: bg.stops, gradAngleDeg: bg.angle, name: "SlideAccentBar",
        });
      }

      // Bullet dots
      slide.querySelectorAll(".bullets li").forEach(li => {
        const cs = win.getComputedStyle(li);
        if (cs.display === "none") return;
        const r = li.getBoundingClientRect();
        const bfs = win.getComputedStyle(li, "::before");
        const sz = parseFloat(bfs.width) || 8;
        const bc = parseCssRgba(bfs.backgroundColor);
        pptSlide.shapes.push({
          xIn: (r.right - sz) * sx, yIn: (r.top + (parseFloat(cs.fontSize) || 15) * 0.72) * sy,
          wIn: sz * sx, hIn: sz * sy, geom: "ellipse", fillColor: bc.hex || "C69A50", name: "BulletDot",
        });
      });

      // Editable textboxes
      const candidates = [...slide.querySelectorAll(
        "h1,h2,h3,p,li,.bismillah,.subtitle,.kicker,.slide-no,.number,.days,.quote-mark,.label,.feature b,.feature span,.metric b,.metric span,.meta div,.takeaway,.cover-caption,figcaption"
      )];
      const chosen = new Set();
      const textEls = candidates.filter(el => {
        if (el.closest(".controls, #progress, .keyboard-hint")) return false;
        const cs = win.getComputedStyle(el);
        if (cs.display === "none" || cs.visibility === "hidden") return false;
        const r = el.getBoundingClientRect();
        if (r.width <= 1 || r.height <= 1) return false;
        let p = el.parentElement;
        while (p && p !== slide) { if (chosen.has(p)) return false; p = p.parentElement; }
        if (el.classList.contains("callout") && el.querySelector("p")) return false;
        if (!(el.innerText || "").trim()) return false;
        chosen.add(el);
        return true;
      });

      const extractRuns = (node, inh, runs) => {
        if (node.nodeType === 3) {
          const txt = node.nodeValue.replace(/\s+/g, " ");
          if (txt) runs.push({ text: txt, ...inh });
          return;
        }
        if (node.nodeType !== 1) return;
        const tag = node.tagName.toLowerCase();
        if (tag === "br") { runs.push({ text: "\n", ...inh }); return; }
        const cs = win.getComputedStyle(node);
        if (cs.display === "none") return;
        const st = {
          fontSize: parseFloat(cs.fontSize) || inh.fontSize,
          bold: (parseInt(cs.fontWeight, 10) || 400) >= 600 || tag === "strong" || tag === "b",
          italic: cs.fontStyle === "italic" || tag === "em",
          color: cs.color || inh.color,
          href: tag === "a" ? (node.href || null) : inh.href,
          fontFamily: (cs.fontFamily || "Vazirmatn").split(",")[0].replace(/['"]/g, "").trim(),
        };
        for (const ch of node.childNodes) extractRuns(ch, st, runs);
      };

      for (const el of textEls) {
        const r = el.getBoundingClientRect();
        const cs = win.getComputedStyle(el);
        const pl = parseFloat(cs.paddingLeft) || 0, pr = parseFloat(cs.paddingRight) || 0;
        const pt = parseFloat(cs.paddingTop) || 0, pb = parseFloat(cs.paddingBottom) || 0;
        const rawRuns = [];
        extractRuns(el, {
          fontSize: parseFloat(cs.fontSize) || 15,
          bold: (parseInt(cs.fontWeight, 10) || 400) >= 600,
          italic: cs.fontStyle === "italic",
          color: cs.color || "rgb(29,45,53)",
          href: null,
          fontFamily: (cs.fontFamily || "Vazirmatn").split(",")[0].replace(/['"]/g, "").trim(),
        }, rawRuns);
        if (rawRuns.length) {
          rawRuns[0].text = rawRuns[0].text.replace(/^\s+/, "");
          rawRuns[rawRuns.length - 1].text = rawRuns[rawRuns.length - 1].text.replace(/\s+$/, "");
        }
        const nonEmpty = rawRuns.filter(x => x.text.length > 0);
        if (!nonEmpty.length) continue;

        let align = "r";
        if (cs.textAlign === "center") align = "ctr";
        else if (cs.textAlign === "left") align = "l";
        else if (cs.textAlign === "right") align = "r";
        else if (cs.direction === "ltr") align = "l";
        const isCenterBox = el.classList.contains("number") || el.classList.contains("label");
        if (isCenterBox) align = "ctr";

        const fullTxt = nonEmpty.map(x => x.text).join("");
        const arCnt = (fullTxt.match(/[\u0600-\u06FF]/g) || []).length;
        const latCnt = (fullTxt.match(/[A-Za-z]/g) || []).length;
        const isRtl = cs.direction !== "ltr" && (arCnt >= latCnt || arCnt > latCnt * 0.4);

        const pptRuns = nonEmpty.map(x => ({
          text: x.text,
          fontName: x.fontFamily.toLowerCase().includes("georgia") ? "Georgia" : "Vazirmatn",
          fontSizePt: Math.max(7, x.fontSize * 0.75 * fontScale),
          bold: x.bold,
          italic: x.italic,
          color: parseCssRgba(x.color).hex || "1D2D35",
          hyperlink: x.href,
        }));

        const boxX = isCenterBox ? r.left : (r.left + pl);
        const boxY = isCenterBox ? r.top : (r.top + pt);
        const boxW = Math.max(8, isCenterBox ? r.width : (r.width - pl - pr));
        const boxH = Math.max(8, isCenterBox ? r.height : (r.height - pt - pb));

        pptSlide.shapes.push({
          xIn: Math.max(0, boxX * sx - 0.03),
          yIn: boxY * sy,
          wIn: boxW * sx + 0.06,
          hIn: boxH * sy + 0.04,
          geom: "rect",
          paragraphs: [{ runs: pptRuns, align, rtl: isRtl }],
          marginIn: [0, 0, 0, 0],
          valign: isCenterBox ? "ctr" : "t",
          name: "TextBox",
        });
      }

      const notesLines = [];
      slide.querySelectorAll("h1,h2,h3,.takeaway,.callout p").forEach(el => {
        const t = (el.innerText || "").trim();
        if (t && !notesLines.includes(t)) notesLines.push(t);
      });
      pptSlide.notes = notesLines.join("\n");
      pptSlides.push(pptSlide);
    }

    return buildPptx(pptSlides, { slideWIn: spec.pptWIn, slideHIn: spec.pptHIn, title: doc.title || "Presentation" });
  }
}
