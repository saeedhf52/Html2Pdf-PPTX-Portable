/**
 * Zero-dependency pure-JS binary builders:
 * 1) ZIP archive builder (CRC32 + STORE)
 * 2) Multi-page PDF builder (/DCTDecode JPEG streams)
 * 3) OOXML PowerPoint (.pptx) builder (images, shapes, gradients, RTL/LTR text, links, speaker notes)
 */

const TEX = new TextEncoder();

// ---- CRC32 & Pure-JS ZIP Builder ----
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    t[i] = c >>> 0;
  }
  return t;
})();

function crc32(bytes) {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

export function buildZipStore(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;

  for (const { name, data } of entries) {
    const nameBytes = TEX.encode(name);
    const body = data instanceof Uint8Array ? data : TEX.encode(String(data));
    const crc = crc32(body);

    const local = new Uint8Array(30 + nameBytes.length + body.length);
    const lv = new DataView(local.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true); // UTF-8
    lv.setUint16(8, 0, true); // STORE
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, body.length, true);
    lv.setUint32(22, body.length, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    local.set(nameBytes, 30);
    local.set(body, 30 + nameBytes.length);
    locals.push(local);

    const central = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(central.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, body.length, true);
    cv.setUint32(24, body.length, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    central.set(nameBytes, 46);
    centrals.push(central);

    offset += local.length;
  }

  let cdSize = 0;
  for (const c of centrals) cdSize += c.length;
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, cdSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  const total = offset + cdSize + eocd.length;
  const out = new Uint8Array(total);
  let pos = 0;
  for (const l of locals) { out.set(l, pos); pos += l.length; }
  for (const c of centrals) { out.set(c, pos); pos += c.length; }
  out.set(eocd, pos);
  return out;
}

// ---- JPEG Helper ----
export function dataUrlToBytes(dataUrl) {
  const b64 = dataUrl.split(",", 2)[1] || "";
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

export function readJpegSize(jpg) {
  let pos = 2;
  while (pos + 4 <= jpg.length) {
    if (jpg[pos] !== 0xff) { pos++; continue; }
    const marker = jpg[pos + 1];
    pos += 2;
    if (marker === 0xd8 || marker === 0xd9 || marker === 0x00 || (marker >= 0xd0 && marker <= 0xd7)) continue;
    if (pos + 2 > jpg.length) break;
    const segLen = (jpg[pos] << 8) | jpg[pos + 1];
    if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
      const h = (jpg[pos + 3] << 8) | jpg[pos + 4];
      const w = (jpg[pos + 5] << 8) | jpg[pos + 6];
      const comp = jpg[pos + 7];
      return { width: w, height: h, components: comp };
    }
    pos += segLen;
  }
  throw new Error("Invalid JPEG header");
}

// ---- Multi-Page Pure-JS PDF Builder ----
export function buildPdfFromJpegs(pages) {
  // pages: [{ jpegBytes, pageWpt, pageHpt }]
  const objs = [];
  const catalogId = 1;
  const pagesId = 2;
  const pageIds = [];

  objs.push(null); // 1: catalog placeholder
  objs.push(null); // 2: pages placeholder

  for (let i = 0; i < pages.length; i++) {
    const { jpegBytes, pageWpt, pageHpt } = pages[i];
    const { width, height, components } = readJpegSize(jpegBytes);
    const cs = components === 1 ? "/DeviceGray" : "/DeviceRGB";

    const pageId = objs.length + 1;
    const imgId = pageId + 1;
    const contentId = pageId + 2;
    pageIds.push(pageId);

    const pageDict = `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${pageWpt.toFixed(4)} ${pageHpt.toFixed(4)}] /Resources << /XObject << /Im0 ${imgId} 0 R >> >> /Contents ${contentId} 0 R >>`;
    const imgHead = `<< /Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace ${cs} /BitsPerComponent 8 /Filter /DCTDecode /Length ${jpegBytes.length} >>\nstream\n`;
    const contentStr = `q ${pageWpt.toFixed(4)} 0 0 ${pageHpt.toFixed(4)} 0 0 cm /Im0 Do Q\n`;
    const contentObj = `<< /Length ${contentStr.length} >>\nstream\n${contentStr}endstream`;

    objs.push(TEX.encode(pageDict));
    objs.push({ head: TEX.encode(imgHead), bin: jpegBytes, tail: TEX.encode("\nendstream") });
    objs.push(TEX.encode(contentObj));
  }

  objs[0] = TEX.encode(`<< /Type /Catalog /Pages ${pagesId} 0 R >>`);
  objs[1] = TEX.encode(`<< /Type /Pages /Kids [${pageIds.map(id => `${id} 0 R`).join(" ")}] /Count ${pageIds.length} >>`);

  const chunks = [];
  const header = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x34, 0x0a, 0x25, 0xe2, 0xe3, 0xcf, 0xd3, 0x0a]);
  chunks.push(header);
  let pos = header.length;
  const offsets = [0];

  const pushBytes = (b) => { chunks.push(b); pos += b.length; };

  for (let i = 0; i < objs.length; i++) {
    offsets.push(pos);
    pushBytes(TEX.encode(`${i + 1} 0 obj\n`));
    const body = objs[i];
    if (body instanceof Uint8Array) {
      pushBytes(body);
    } else {
      pushBytes(body.head);
      pushBytes(body.bin);
      pushBytes(body.tail);
    }
    pushBytes(TEX.encode("\nendobj\n"));
  }

  const xrefPos = pos;
  let xref = `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objs.length; i++) {
    xref += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  xref += `trailer\n<< /Size ${objs.length + 1} /Root ${catalogId} 0 R >>\nstartxref\n${xrefPos}\n%%EOF\n`;
  pushBytes(TEX.encode(xref));

  const out = new Uint8Array(pos);
  let cur = 0;
  for (const ch of chunks) { out.set(ch, cur); cur += ch.length; }
  return out;
}

// ---- Pure-JS OOXML PowerPoint (.pptx) Builder ----
const EMU_PER_INCH = 914400;
const EMU_PER_PT = 12700;
const ARABIC_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;

const emu = (inches) => Math.round(inches * EMU_PER_INCH);
const esc = (s) => String(s)
  .replace(/&/g, "&amp;")
  .replace(/</g, "&lt;")
  .replace(/>/g, "&gt;")
  .replace(/"/g, "&quot;")
  .replace(/'/g, "&apos;");
const hex6 = (c, def = "000000") => {
  if (!c) return def;
  let s = String(c).trim().replace(/^#/, "");
  if (s.length === 3) s = s.split("").map(x => x + x).join("");
  return s.length >= 6 ? s.slice(0, 6).toUpperCase() : def;
};

function gradFillXml(stops, angleDeg = 115) {
  const ooxmlDeg = ((angleDeg - 90) % 360 + 360) % 360;
  const ang = Math.round(ooxmlDeg * 60000);
  const gs = stops.map(([pos, col]) =>
    `<a:gs pos="${Math.max(0, Math.min(100000, pos))}"><a:srgbClr val="${hex6(col)}"/></a:gs>`
  ).join("");
  return `<a:gradFill rotWithShape="1"><a:gsLst>${gs}</a:gsLst><a:lin ang="${ang}" scaled="1"/></a:gradFill>`;
}

function solidFillXml(colorHex, alpha = 100000) {
  if (alpha < 100000) {
    return `<a:solidFill><a:srgbClr val="${hex6(colorHex)}"><a:alpha val="${Math.max(0, Math.min(100000, alpha))}"/></a:srgbClr></a:solidFill>`;
  }
  return `<a:solidFill><a:srgbClr val="${hex6(colorHex)}"/></a:solidFill>`;
}

const THEME1_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="102B3A"/></a:dk2><a:lt2><a:srgbClr val="F7F7F3"/></a:lt2>
      <a:accent1><a:srgbClr val="1D7880"/></a:accent1><a:accent2><a:srgbClr val="C69A50"/></a:accent2>
      <a:accent3><a:srgbClr val="5B8E70"/></a:accent3><a:accent4><a:srgbClr val="173D4B"/></a:accent4>
      <a:accent5><a:srgbClr val="61727A"/></a:accent5><a:accent6><a:srgbClr val="DCEFEE"/></a:accent6>
      <a:hlink><a:srgbClr val="1D7880"/></a:hlink><a:folHlink><a:srgbClr val="173D4B"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Vazirmatn"/><a:ea typeface=""/><a:cs typeface="Vazirmatn"/></a:majorFont>
      <a:minorFont><a:latin typeface="Vazirmatn"/><a:ea typeface=""/><a:cs typeface="Vazirmatn"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/>
</a:theme>`;

const SLIDE_MASTER_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles><p:titleStyle><a:lvl1pPr algn="r"><a:defRPr sz="3200"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr algn="r"><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr algn="r"><a:defRPr sz="1600"/></a:lvl1pPr></p:otherStyle></p:txStyles>
</p:sldMaster>`;

const SLIDE_LAYOUT_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

const NOTES_MASTER_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="457200"/><a:ext cx="5486400" cy="4114800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>
      <p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4953000"/><a:ext cx="5486400" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>
    </p:spTree>
  </p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
</p:notesMaster>`;

export function buildPptx(slides, { slideWIn = 13.333333, slideHIn = 7.5, title = "Presentation" } = {}) {
  const wEmu = emu(slideWIn);
  const hEmu = emu(slideHIn);
  const hasNotes = slides.some(s => (s.notes || "").trim().length > 0);
  const nowIso = new Date().toISOString().replace(/\.\d+Z$/, "Z");

  const mediaExts = new Set();
  const entries = [];
  const slideRelsXmls = [];
  const notesItems = [];
  let mediaCounter = 1;
  let notesCounter = 1;

  slides.forEach((spec, idx) => {
    const sIdx = idx + 1;
    const rels = [
      ["rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout", "../slideLayouts/slideLayout1.xml", null],
    ];
    let nextRid = 2;
    const hlinkCache = new Map();

    const addRel = (rtype, target, tmode = null) => {
      const rid = `rId${nextRid++}`;
      rels.push([rid, rtype, target, tmode]);
      return rid;
    };
    const getHlinkRid = (url) => {
      if (!hlinkCache.has(url)) {
        hlinkCache.set(url, addRel("http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", url, "External"));
      }
      return hlinkCache.get(url);
    };

    const spParts = [
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>',
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>',
    ];
    let spId = 2;

    for (const img of (spec.images || [])) {
      const ext = (img.ext || "jpeg").toLowerCase() === "png" ? "png" : "jpeg";
      mediaExts.add(ext);
      const fname = `image${mediaCounter++}.${ext}`;
      entries.push({ name: `ppt/media/${fname}`, data: img.data });
      const imgRid = addRel("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", `../media/${fname}`);
      const geomXml = img.cornerAdj != null
        ? `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${img.cornerAdj}"/></a:avLst></a:prstGeom>`
        : '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
      spParts.push(
        `<p:pic><p:nvPicPr><p:cNvPr id="${spId++}" name="${esc(img.name || "Picture")}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
        `<p:blipFill><a:blip r:embed="${imgRid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
        `<p:spPr><a:xfrm><a:off x="${emu(img.xIn)}" y="${emu(img.yIn)}"/><a:ext cx="${Math.max(1, emu(img.wIn))}" cy="${Math.max(1, emu(img.hIn))}"/></a:xfrm>${geomXml}</p:spPr></p:pic>`
      );
    }

    for (const shp of (spec.shapes || [])) {
      let geomXml = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
      if (shp.geom === "roundRect") {
        const adj = shp.cornerAdj != null ? `<a:gd name="adj" fmla="val ${shp.cornerAdj}"/>` : "";
        geomXml = `<a:prstGeom prst="roundRect"><a:avLst>${adj}</a:avLst></a:prstGeom>`;
      } else if (shp.geom === "ellipse") {
        geomXml = '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>';
      }

      let fillXml = "<a:noFill/>";
      if (shp.gradStops && shp.gradStops.length >= 2) fillXml = gradFillXml(shp.gradStops, shp.gradAngleDeg || 115);
      else if (shp.fillColor) fillXml = solidFillXml(shp.fillColor, shp.fillAlpha ?? 100000);

      let lnXml = '<a:ln><a:noFill/></a:ln>';
      if (shp.lineColor && (shp.lineWidthPt || 0) > 0) {
        const lw = Math.round(shp.lineWidthPt * EMU_PER_PT);
        lnXml = `<a:ln w="${lw}">${solidFillXml(shp.lineColor, shp.lineAlpha ?? 100000)}</a:ln>`;
      }

      const hlinkNv = shp.hyperlink ? `<a:hlinkClick r:id="${getHlinkRid(shp.hyperlink)}"/>` : "";

      let txBody = '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>';
      if (shp.paragraphs && shp.paragraphs.length) {
        const [ml, mr, mt, mb] = (shp.marginIn || [0, 0, 0, 0]).map(emu);
        const pXml = shp.paragraphs.map(p => {
          const hasRtl = (p.runs || []).some(r => ARABIC_RE.test(r.text || ""));
          const rtlAttr = p.rtl && hasRtl ? ' rtl="1"' : ' rtl="0"';
          const rXml = (p.runs || []).map(r => {
            const sz = Math.max(400, Math.round((r.fontSizePt || 14) * 100));
            const bAttr = r.bold ? ' b="1"' : "";
            const iAttr = r.italic ? ' i="1"' : "";
            const rHlink = r.hyperlink ? `<a:hlinkClick r:id="${getHlinkRid(r.hyperlink)}"/>` : "";
            const fn = esc(r.fontName || "Vazirmatn");
            const lang = ARABIC_RE.test(r.text || "") ? "fa-IR" : "en-US";
            return `<a:r><a:rPr lang="${lang}" sz="${sz}"${bAttr}${iAttr} dirty="0"><a:solidFill><a:srgbClr val="${hex6(r.color)}"/></a:solidFill><a:latin typeface="${fn}"/><a:cs typeface="${fn}"/>${rHlink}</a:rPr><a:t>${esc(r.text)}</a:t></a:r>`;
          }).join("");
          return `<a:p><a:pPr algn="${p.align || "r"}"${rtlAttr}/>${rXml || '<a:endParaRPr lang="en-US"/>'}</a:p>`;
        }).join("");
        txBody = `<p:txBody><a:bodyPr wrap="square" rtlCol="0" lIns="${ml}" rIns="${mr}" tIns="${mt}" bIns="${mb}" anchor="${shp.valign || "t"}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${pXml}</p:txBody>`;
      }

      spParts.push(
        `<p:sp><p:nvSpPr><p:cNvPr id="${spId++}" name="${esc(shp.name || "Shape")}">${hlinkNv}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
        `<p:spPr><a:xfrm><a:off x="${emu(shp.xIn)}" y="${emu(shp.yIn)}"/><a:ext cx="${Math.max(1, emu(shp.wIn))}" cy="${Math.max(1, emu(shp.hIn))}"/></a:xfrm>${geomXml}${fillXml}${lnXml}</p:spPr>${txBody}</p:sp>`
      );
    }

    let bgXml = "";
    if (spec.bgGradStops && spec.bgGradStops.length >= 2) bgXml = `<p:bg><p:bgPr>${gradFillXml(spec.bgGradStops, spec.bgGradAngleDeg || 115)}<a:effectLst/></p:bgPr></p:bg>`;
    else if (spec.bgColor) bgXml = `<p:bg><p:bgPr>${solidFillXml(spec.bgColor)}<a:effectLst/></p:bgPr></p:bg>`;

    if ((spec.notes || "").trim()) {
      const nNum = notesCounter++;
      addRel("http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide", `../notesSlides/notesSlide${nNum}.xml`);
      const paras = spec.notes.trim().split(/\r?\n/).filter(l => l.trim()).map(l => {
        const isRtl = ARABIC_RE.test(l);
        return `<a:p><a:pPr algn="${isRtl ? "r" : "l"}" rtl="${isRtl ? 1 : 0}"/><a:r><a:rPr lang="${isRtl ? "fa-IR" : "en-US"}" sz="1200"/><a:t>${esc(l)}</a:t></a:r></a:p>`;
      }).join("");
      const nXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="3" sz="quarter"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>' + paras + '</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>';
      const nRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide${sIdx}.xml"/></Relationships>`;
      notesItems.push({ nNum, nXml, nRels });
    }

    const sldXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld>${bgXml}<p:spTree>${spParts.join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
    const sldRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.map(([id, t, tg, tm]) => `<Relationship Id="${id}" Type="${t}" Target="${esc(tg)}"${tm ? ` TargetMode="${tm}"` : ""}/>`).join("")}</Relationships>`;
    slideRelsXmls.push({ sIdx, sldXml, sldRels });
  });

  const presRels = [
    ["rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster", "slideMasters/slideMaster1.xml"],
    ["rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps", "presProps.xml"],
    ["rId3", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps", "viewProps.xml"],
    ["rId4", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme", "theme/theme1.xml"],
    ["rId5", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles", "tableStyles.xml"],
  ];
  let prNext = 6;
  if (hasNotes) presRels.push([`rId${prNext++}`, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster", "notesMasters/notesMaster1.xml"]);

  const sldIds = slides.map((_, i) => {
    const rid = `rId${prNext++}`;
    presRels.push([rid, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide", `slides/slide${i + 1}.xml`]);
    return `<p:sldId id="${256 + i}" r:id="${rid}"/>`;
  }).join("");

  const presXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1" autoCompressPictures="0"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${sldIds}</p:sldIdLst><p:sldSz cx="${wEmu}" cy="${hEmu}"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr></p:defaultTextStyle></p:presentation>`;
  const presRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels.map(([id, t, tg]) => `<Relationship Id="${id}" Type="${t}" Target="${tg}"/>`).join("")}</Relationships>`;

  const ctDef = [
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    mediaExts.has("jpeg") ? '<Default Extension="jpeg" ContentType="image/jpeg"/>' : "",
    mediaExts.has("png") ? '<Default Extension="png" ContentType="image/png"/>' : "",
  ].join("");
  const ctOv = [
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-officedocument.core-properties+xml"/>',
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
    '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
    '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>',
    '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>',
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    hasNotes ? '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>' : "",
    ...slideRelsXmls.map(s => `<Override PartName="/ppt/slides/slide${s.sIdx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`),
    ...notesItems.map(n => `<Override PartName="/ppt/notesSlides/notesSlide${n.nNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`),
  ].join("");

  entries.push(
    { name: "[Content_Types].xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${ctDef}${ctOv}</Types>` },
    { name: "_rels/.rels", data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>' },
    { name: "docProps/core.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${esc(title)}</dc:title><dc:creator>Html2Pdf &amp; PPTX PWA</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified></cp:coreProperties>` },
    { name: "docProps/app.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Html2Pdf &amp; PPTX PWA</Application><Slides>${slides.length}</Slides></Properties>` },
    { name: "ppt/presentation.xml", data: presXml },
    { name: "ppt/_rels/presentation.xml.rels", data: presRelsXml },
    { name: "ppt/presProps.xml", data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>' },
    { name: "ppt/viewProps.xml", data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>' },
    { name: "ppt/tableStyles.xml", data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>' },
    { name: "ppt/theme/theme1.xml", data: THEME1_XML },
    { name: "ppt/slideMasters/slideMaster1.xml", data: SLIDE_MASTER_XML },
    { name: "ppt/slideMasters/_rels/slideMaster1.xml.rels", data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>' },
    { name: "ppt/slideLayouts/slideLayout1.xml", data: SLIDE_LAYOUT_XML },
    { name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels", data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>' },
  );

  if (hasNotes) {
    entries.push(
      { name: "ppt/notesMasters/notesMaster1.xml", data: NOTES_MASTER_XML },
      { name: "ppt/notesMasters/_rels/notesMaster1.xml.rels", data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>' },
    );
  }
  for (const s of slideRelsXmls) {
    entries.push(
      { name: `ppt/slides/slide${s.sIdx}.xml`, data: s.sldXml },
      { name: `ppt/slides/_rels/slide${s.sIdx}.xml.rels`, data: s.sldRels },
    );
  }
  for (const n of notesItems) {
    entries.push(
      { name: `ppt/notesSlides/notesSlide${n.nNum}.xml`, data: n.nXml },
      { name: `ppt/notesSlides/_rels/notesSlide${n.nNum}.xml.rels`, data: n.nRels },
    );
  }

  return buildZipStore(entries);
}
