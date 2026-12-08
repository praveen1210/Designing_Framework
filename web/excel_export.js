/*
 * Export Excel: fills the real "PROP_Calculator(Square).xlsx" (embedded in
 * excel_template.js) with the values from the page and returns a new .xlsx.
 *
 *  - only the chosen prop type's sheet is kept (opts.only); the other sheets, their
 *    drawings, print areas and unused pictures are removed from the file
 *  - values only: every formula on the drawing (table, slope lengths, linked
 *    title-block cells) is replaced by the value the engine calculated, and the
 *    calculation rows under the drawing (row 85 down) are removed, so the file,
 *    its print-out and its PDF show the drawing only
 *  - pictures, shapes and print settings are untouched (XML-level edit)
 *  - the client logo picture is swapped for the chosen logo, per sheet
 *  - the empty balloon circle next to the angle size gets its number (51)
 *  - doc. no.: the 20 strip cells are merged and hold up to 25 characters spread evenly
 *  - client name / Job No.: font made smaller when the page had to shrink them
 *    (opts.fontScale), so a long name stays clear of the logo
 *
 * Which cell holds which value comes from prop_engine.js (SHEET_CELLS).
 * No libraries: reads the zip with the browser's DecompressionStream and writes
 * changed parts uncompressed (valid .xlsx, Excel opens it normally).
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.ExcelExport = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const NUMERIC = ["top_of_stub_height", "conc_to_gl", "stub_below_gl", "leg_width", "plate_dim_1", "plate_dim_2",
    "hole_gap", "slope_vertical", "slope_horizontal", "base_width_conc_lvl", "rc_conc_to_gl", "rc_height"];
  const TEXT = ["leg_size_text_2", "leg_size_text_3", "hole_text", "slotted_hole_text", "angle_size_text"];
  // title-block text, written as the page shows it (links already followed)
  const LABELS = ["tower_slope_label", "rev_date", "rev_desc", "rev_designed", "rev_checked", "rev_drawn",
    "rev_checked_2", "rev_approved", "client", "project", "dsgn_name", "drwn_name", "chkd_name", "appd_name",
    "dsgn_date", "drwn_date", "chkd_date", "appd_date", "job_no", "title"];
  // calculated labels on the drawing -> result field
  const CALC = { gauge_half: "gauge_half", gauge_half_2: "gauge_half", slope_horizontal_2: "slope_horizontal_2",
    slope_face_length: "slope_face_length", slope_develop_length: "slope_develop_length" };
  const LAST_DRAWING_ROW = 84;   // print area ends here; the calculation block sits below
  const AUTO = ["rev_no"];   // number if it looks like one (Excel stores 0 as a number)

  // ---------------- zip ----------------
  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
    return t;
  })();
  function crc32(bytes) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function readZip(buf) {
    const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
    let eocd = -1;
    for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error("Excel template is not a valid .xlsx");
    const count = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const dec = new TextDecoder();
    const entries = [];
    for (let k = 0; k < count; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) throw new Error("Bad zip directory");
      const method = dv.getUint16(p + 10, true), time = dv.getUint16(p + 12, true), date = dv.getUint16(p + 14, true);
      const crc = dv.getUint32(p + 16, true), csize = dv.getUint32(p + 20, true), usize = dv.getUint32(p + 24, true);
      const nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
      const off = dv.getUint32(p + 42, true);
      const name = dec.decode(buf.subarray(p + 46, p + 46 + nlen));
      const start = off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true);
      entries.push({ name, method, time, date, crc, csize, usize, raw: buf.subarray(start, start + csize) });
      p += 46 + nlen + xlen + clen;
    }
    return entries;
  }

  async function inflate(entry) {
    if (entry.method === 0) return entry.raw;
    if (entry.method !== 8) throw new Error("Unsupported zip compression in template");
    const ds = new DecompressionStream("deflate-raw");
    const out = await new Response(new Blob([entry.raw]).stream().pipeThrough(ds)).arrayBuffer();
    return new Uint8Array(out);
  }

  function writeZip(entries) {
    const enc = new TextEncoder();
    const parts = [], central = [];
    let offset = 0;
    for (const e of entries) {
      const name = enc.encode(e.name);
      const h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0, true);
      h.setUint16(8, e.method, true); h.setUint16(10, e.time, true); h.setUint16(12, e.date, true);
      h.setUint32(14, e.crc, true); h.setUint32(18, e.raw.length, true); h.setUint32(22, e.usize, true);
      h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
      parts.push(new Uint8Array(h.buffer), name, e.raw);
      const c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0, true);
      c.setUint16(10, e.method, true); c.setUint16(12, e.time, true); c.setUint16(14, e.date, true);
      c.setUint32(16, e.crc, true); c.setUint32(20, e.raw.length, true); c.setUint32(24, e.usize, true);
      c.setUint16(28, name.length, true); c.setUint32(42, offset, true);
      central.push(new Uint8Array(c.buffer), name);
      offset += 30 + name.length + e.raw.length;
    }
    const cdSize = central.reduce((n, a) => n + a.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, entries.length, true); end.setUint16(10, entries.length, true);
    end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
    return new Blob([...parts, ...central, new Uint8Array(end.buffer)],
      { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }

  // ---------------- xml edits ----------------
  const esc = s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const looksNumber = v => /^-?\d+(\.\d+)?$/.test(String(v).trim());
  const isBlank = v => v == null || String(v).trim() === "";

  function setCell(xml, ref, value, how) {   // how: "num" | "text"
    const re = new RegExp(`<c r="${ref}"(\\s+s="\\d+")?[^>]*?(?:/>|>[\\s\\S]*?</c>)`);
    const m = xml.match(re);
    if (!m) throw new Error("Cell " + ref + " not found in template");
    const style = m[1] || "";
    let cell;
    if (isBlank(value)) cell = `<c r="${ref}"${style}/>`;
    else if (how === "num") cell = `<c r="${ref}"${style}><v>${Number(value)}</v></c>`;
    else cell = `<c r="${ref}"${style} t="inlineStr"><is><t xml:space="preserve">${esc(value)}</t></is></c>`;
    return xml.replace(re, cell);
  }

  const rowOf = ref => Number(ref.replace(/[A-Z]/g, ""));

  // ---------------- styles: copies of a cell style with a smaller font / other alignment ----------------
  function styleTools(stylesXml) {
    let xml = stylesXml;
    const xfBlock = () => xml.match(/<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/);
    const fontBlock = () => xml.match(/<fonts count="(\d+)"([^>]*)>([\s\S]*?)<\/fonts>/);
    const xfs = () => xfBlock()[2].match(/<xf [^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g);
    const fonts = () => fontBlock()[3].match(/<font>[\s\S]*?<\/font>|<font\/>/g);
    function addFont(fontXml) {
      const m = fontBlock(), n = Number(m[1]);
      xml = xml.replace(m[0], `<fonts count="${n + 1}"${m[2]}>${m[3]}${fontXml}</fonts>`);
      return n;
    }
    function addXf(xfXml) {
      const m = xfBlock(), n = Number(m[1]);
      xml = xml.replace(m[0], `<cellXfs count="${n + 1}">${m[2]}${xfXml}</cellXfs>`);
      return n;
    }
    return {
      // copy of style `s` with its font scaled by k (font size in 0.5 pt steps)
      scaledFont(s, k) {
        const xf = xfs()[s], fid = Number((xf.match(/fontId="(\d+)"/) || [0, 0])[1]);
        const font = fonts()[fid];
        const sz = Number((font.match(/<sz val="([\d.]+)"/) || [0, 11])[1]);
        const nsz = Math.max(6, Math.floor(sz * k * 2) / 2);
        const nf = addFont(/<sz /.test(font) ? font.replace(/<sz val="[\d.]+"\/>/, `<sz val="${nsz}"/>`) : font.replace("<font>", `<font><sz val="${nsz}"/>`));
        let nxf = xf.replace(/fontId="\d+"/, `fontId="${nf}"`);
        if (!/applyFont=/.test(nxf)) nxf = nxf.replace("<xf ", '<xf applyFont="1" ');
        return addXf(nxf);
      },
      // copy of style `s` with a new <alignment>
      aligned(s, alignment) {
        let xf = xfs()[s];
        xf = /<alignment[^>]*\/>/.test(xf) ? xf.replace(/<alignment[^>]*\/>/, alignment)
          : xf.endsWith("/>") ? xf.replace(/\/>$/, `>${alignment}</xf>`) : xf.replace("</xf>", `${alignment}</xf>`);
        if (!/applyAlignment=/.test(xf)) xf = xf.replace("<xf ", '<xf applyAlignment="1" ');
        return addXf(xf);
      },
      get xml() { return xml; }
    };
  }
  const styleOf = (xml, ref) => Number(((xml.match(new RegExp(`<c r="${ref}"(?:\\s+s="(\\d+)")?`)) || [])[1]) || 0);
  const restyle = (xml, ref, s) => xml.replace(new RegExp(`<c r="${ref}"(\\s+s="\\d+")?`), `<c r="${ref}" s="${s}"`);

  function fillSheet(xml, inputs, cells, sheet, res, styles, fontScale) {
    // inputs
    for (const key of NUMERIC) {
      if (!cells[key] || rowOf(cells[key]) > LAST_DRAWING_ROW) continue;   // F91 lives in the removed block
      const v = key === "conc_to_gl" ? res.conc_to_gl : inputs[key];      // RC: blank C25 = C27 + C29
      if (!isFinite(Number(v)) || isBlank(v)) throw new Error(key + " must be a number");
      xml = setCell(xml, cells[key], v, "num");
    }
    for (const key of TEXT) if (cells[key]) xml = setCell(xml, cells[key], inputs[key] ?? "", "text");
    for (const key of AUTO) if (cells[key]) xml = setCell(xml, cells[key], inputs[key] ?? "", looksNumber(inputs[key]) ? "num" : "text");
    for (const key of LABELS) if (cells[key]) xml = setCell(xml, cells[key], res.labels[key], "text");
    // doc. no.: the 20 strip cells become one merged cell; the characters (up to 25) are spread
    // evenly across it ("distributed" alignment, one character per word)
    const docCells = cells.doc_no, first = docCells[0], last = docCells[docCells.length - 1];
    const chars = res.labels.doc_no.filter(ch => ch !== "");
    docCells.forEach((ref, i) => { xml = setCell(xml, ref, i === 0 ? chars.join(" ") : "", "text"); });
    xml = restyle(xml, first, styles.aligned(styleOf(xml, first), '<alignment horizontal="distributed" vertical="center" indent="1"/>'));
    xml = /<mergeCells /.test(xml)
      ? xml.replace(/<mergeCells count="(\d+)">/, (m, n) => `<mergeCells count="${Number(n) + 1}"><mergeCell ref="${first}:${last}"/>`)
      : xml.replace(/<\/sheetData>/, `</sheetData><mergeCells count="1"><mergeCell ref="${first}:${last}"/></mergeCells>`);
    // long client name / Job No.: same smaller font as on the page
    for (const key of ["client", "job_no"]) {
      const k = fontScale && fontScale[key];
      if (cells[key] && k && k < 0.999) xml = restyle(xml, cells[key], styles.scaledFont(styleOf(xml, cells[key]), k));
    }
    // calculated values instead of formulas
    for (const [key, field] of Object.entries(CALC)) if (cells[key]) xml = setCell(xml, cells[key], res[field], "num");
    res.rows.forEach((row, i) => {
      for (const [col, key] of cells.table) xml = setCell(xml, `${col}${74 + i}`, row[key], "num");
    });
    // any formula still on the drawing (none expected): keep Excel's saved result as a plain value
    xml = xml.replace(/<c ([^>]*?)>(<f[^>]*(?:\/>|>[^<]*<\/f>))(<v>[^<]*<\/v>)?<\/c>/g, (all, attrs, f, v) => {
      if (typeof console !== "undefined") console.warn("Excel export: formula left on sheet", attrs);
      return v ? `<c ${attrs}>${v}</c>` : `<c ${attrs.replace(/\s+t="[^"]*"/, "")}/>`;
    });
    // remove the calculation rows under the drawing, and their merged cells
    xml = xml.replace(/<row r="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g, (row, r) => (Number(r) > LAST_DRAWING_ROW ? "" : row));
    xml = xml.replace(/<mergeCell ref="[A-Z]+(\d+):[A-Z]+(\d+)"\/>/g, (m, r1, r2) => (Math.max(r1, r2) > LAST_DRAWING_ROW ? "" : m));
    const merges = (xml.match(/<mergeCell /g) || []).length;
    xml = xml.replace(/<mergeCells count="\d+">/, `<mergeCells count="${merges}">`).replace(/<mergeCells count="0"><\/mergeCells>/, "");
    xml = xml.replace(/<dimension ref="([A-Z]+\d+):([A-Z]+)\d+"\/>/, `<dimension ref="$1:$2${LAST_DRAWING_ROW}"/>`);
    return xml;
  }

  function fillBalloon(xml, mark) {
    const i = xml.indexOf('prst="flowChartConnector"');
    if (i < 0 || isBlank(mark)) return xml;
    const end = xml.indexOf("</xdr:sp>", i);
    let sp = xml.slice(i, end);
    sp = sp.replace(/<a:bodyPr[^>]*\/>/, '<a:bodyPr vertOverflow="overflow" horzOverflow="overflow" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="ctr"/>')
           .replace(/<a:p>[\s\S]*<\/a:p>/, `<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-IN" sz="2800"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial Narrow"/></a:rPr><a:t>${esc(mark)}</a:t></a:r></a:p>`);
    return xml.slice(0, i) + sp + xml.slice(end);
  }

  // r:embed id of the picture anchored on the client row (the client logo)
  function logoRelId(drawingXml, clientRow) {
    const re = /<xdr:(twoCellAnchor|oneCellAnchor)[^>]*>([\s\S]*?)<\/xdr:\1>/g;
    let m;
    while ((m = re.exec(drawingXml))) {
      const emb = m[2].match(/r:embed="([^"]+)"/), row = m[2].match(/<xdr:from>[\s\S]*?<xdr:row>(\d+)<\/xdr:row>/);
      if (emb && row && Number(row[1]) + 1 === clientRow) return emb[1];
    }
    return null;
  }

  function sheetParts(wb, wbRels, rels, sheets) {
    const out = {};
    for (const [key, info] of Object.entries(sheets)) {
      const rid = (wb.match(new RegExp(`<sheet [^>]*name="${info.title}"[^>]*r:id="([^"]+)"`)) || [])[1];
      if (!rid) continue;   // sheet not in this workbook
      const target = (wbRels.match(new RegExp(`<Relationship [^>]*Id="${rid}"[^>]*Target="([^"]+)"`)) ||
                      wbRels.match(new RegExp(`<Relationship [^>]*Target="([^"]+)"[^>]*Id="${rid}"`)) || [])[1];
      const sheet = "xl/" + target.replace(/^\/?xl\//, "");
      const relXml = rels(sheet.replace("worksheets/", "worksheets/_rels/") + ".rels") || "";
      const d = (relXml.match(/Target="[^"]*drawings\/([^"]+)"/) || [])[1];
      out[key] = { sheet, drawing: d ? "xl/drawings/" + d : null };
    }
    return out;
  }

  // ---------------- keep one sheet ----------------
  const relTarget = (rels, id) => (rels.match(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*Target="([^"]+)"`)) ||
                                   rels.match(new RegExp(`<Relationship [^>]*Target="([^"]+)"[^>]*Id="${id}"`)) || [])[1];
  const resolve = (base, target) => {   // "xl/worksheets/sheet1.xml" + "../drawings/drawing1.xml"
    if (target.startsWith("/")) return target.slice(1);
    const parts = base.split("/").slice(0, -1);
    for (const seg of target.split("/")) { if (seg === "..") parts.pop(); else if (seg !== ".") parts.push(seg); }
    return parts.join("/");
  };
  const relsPathOf = part => part.replace(/([^/]+)$/, "_rels/$1.rels");

  // parts removed with a sheet: the sheet, its rels and everything those rels point to
  // (drawing, printer settings), plus the drawing's rels; media only if no kept part uses it
  function dropSheets(edits, removed, entries, relsCache, keptName) {
    const drop = new Set();
    const keptTargets = new Set();
    const walk = (part, into) => {
      const rp = relsPathOf(part), rels = relsCache[rp] || edits[rp];
      into.add(part); if (rels) into.add(rp);
      if (!rels) return;
      for (const m of rels.matchAll(/Target="([^"]+)"[^>]*?(TargetMode="External")?/g)) {
        if (m[2]) continue;
        const t = resolve(part, m[1]);
        if (!into.has(t)) (t.includes("/media/") ? into.add(t) : walk(t, into));
      }
    };
    for (const part of removed) walk(part, drop);
    // media still used by a kept drawing stays (only media is shared between sheets)
    for (const e of entries) if (e.name.endsWith(".rels") && !drop.has(e.name) && e.name !== "xl/_rels/workbook.xml.rels") {
      const rels = edits[e.name] || relsCache[e.name] || "";
      const owner = e.name.replace("_rels/", "").replace(/\.rels$/, "");
      for (const m of rels.matchAll(/Target="([^"]+)"/g)) keptTargets.add(resolve(owner, m[1]));
    }
    for (const t of keptTargets) if (t.includes("/media/")) drop.delete(t);
    // workbook.xml: sheets, print areas (renumbered), active tab
    let wb = edits["xl/workbook.xml"];
    const sheetTags = [...wb.matchAll(/<sheet [^>]*\/>/g)].map(m => m[0]);
    const keepIdx = sheetTags.findIndex(t => t.includes(`name="${keptName}"`));
    for (const t of sheetTags) if (!t.includes(`name="${keptName}"`)) wb = wb.replace(t, "");
    wb = wb.replace(/<definedName [^>]*?localSheetId="(\d+)"[^>]*>[\s\S]*?<\/definedName>/g,
      (m, id) => (Number(id) === keepIdx ? m.replace(/localSheetId="\d+"/, 'localSheetId="0"') : ""));
    wb = wb.replace(/<definedNames>\s*<\/definedNames>/, "");
    wb = wb.replace(/<workbookView ([^>]*?)\/>/, (m, a) => `<workbookView ${a.replace(/\s*(activeTab|firstSheet)="\d+"/g, "")} activeTab="0"/>`);
    edits["xl/workbook.xml"] = wb;
    // workbook rels: drop the removed sheets' relationships
    let wbRels = edits["xl/_rels/workbook.xml.rels"];
    wbRels = wbRels.replace(/<Relationship [^>]*\/>/g, r => {
      const t = (r.match(/Target="([^"]+)"/) || [])[1];
      return t && removed.includes(resolve("xl/workbook.xml", t)) ? "" : r;
    });
    edits["xl/_rels/workbook.xml.rels"] = wbRels;
    // content types: no overrides for removed parts
    edits["[Content_Types].xml"] = edits["[Content_Types].xml"].replace(/<Override PartName="\/([^"]+)"[^>]*\/>/g,
      (m, name) => (drop.has(name) ? "" : m));
    // docProps/app.xml lists sheet names and print areas
    if (edits["docProps/app.xml"]) {
      edits["docProps/app.xml"] = edits["docProps/app.xml"]
        .replace(/<HeadingPairs>[\s\S]*?<\/HeadingPairs>/, '<HeadingPairs><vt:vector size="4" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant><vt:variant><vt:lpstr>Named Ranges</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>')
        .replace(/<TitlesOfParts>[\s\S]*?<\/TitlesOfParts>/, `<TitlesOfParts><vt:vector size="2" baseType="lpstr"><vt:lpstr>${esc(keptName)}</vt:lpstr><vt:lpstr>'${esc(keptName)}'!Print_Area</vt:lpstr></vt:vector></TitlesOfParts>`);
    }
    return drop;
  }

  /**
   * engine: PropEngine (SHEETS, SHEET_CELLS)
   * states: { "SST-BODY": inputs, "SST-LEG": inputs, "SST-RC": inputs }
   * logoPngs: optional { sheetKey: Uint8Array PNG } — logo to put in that sheet's title block
   * opts.only: keep only this prop type's sheet (e.g. "SST-LEG"); omit to keep all three
   * -> Promise<Blob>
   */
  async function build(templateBase64, states, engine, logoPngs, opts) {
    opts = opts || {};
    const bin = atob(templateBase64);
    const buf = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) buf[i] = bin.charCodeAt(i);
    let entries = readZip(buf).filter(e => e.name !== "xl/calcChain.xml");
    const dec = new TextDecoder(), enc = new TextEncoder();
    const text = async name => { const e = entries.find(x => x.name === name); return e ? dec.decode(await inflate(e)) : null; };
    const relsCache = {};
    for (const e of entries) if (e.name.endsWith(".rels")) relsCache[e.name] = await text(e.name);

    const edits = {}, added = [];
    let styles = null;
    const wb = await text("xl/workbook.xml");
    const parts = sheetParts(wb, relsCache["xl/_rels/workbook.xml.rels"], n => relsCache[n], engine.SHEETS);
    for (const [key, p] of Object.entries(parts)) {
      if (!states[key] || (opts.only && key !== opts.only)) continue;
      const cells = engine.SHEET_CELLS[key];
      const res = engine.calculate(states[key], key);
      styles = styles || styleTools(await text("xl/styles.xml"));
      edits[p.sheet] = fillSheet(await text(p.sheet), res.inputs, cells, key, res, styles, opts.fontScale);
      if (!p.drawing) continue;
      const drawingXml = await text(p.drawing);
      edits[p.drawing] = fillBalloon(drawingXml, states[key].balloon_mark);
      const png = logoPngs && logoPngs[key];
      const rid = png && logoRelId(drawingXml, Number(cells.client.replace(/[A-Z]/g, "")));
      if (rid) {
        const media = `df_logo_${key.toLowerCase().replace(/[^a-z]/g, "")}.png`;
        const relPath = p.drawing.replace("drawings/", "drawings/_rels/") + ".rels";
        edits[relPath] = relsCache[relPath].replace(new RegExp(`(<Relationship [^>]*Id="${rid}"[^>]*Target=")[^"]*(")`), `$1../media/${media}$2`);
        added.push({ name: "xl/media/" + media, data: png });
      }
    }
    let ct = (await text("[Content_Types].xml")).replace(/<Override PartName="\/xl\/calcChain.xml"[^>]*\/>/, "");
    if (!/Extension="png"/i.test(ct)) ct = ct.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>');
    edits["[Content_Types].xml"] = ct;
    edits["xl/_rels/workbook.xml.rels"] = relsCache["xl/_rels/workbook.xml.rels"].replace(/<Relationship [^>]*calcChain[^>]*\/>/, "");
    edits["xl/workbook.xml"] = edits["xl/workbook.xml"] || wb;
    if (styles) edits["xl/styles.xml"] = styles.xml;
    if (opts.only) {
      if (!parts[opts.only]) throw new Error("Sheet not in the workbook: " + opts.only);
      if (entries.some(e => e.name === "docProps/app.xml")) edits["docProps/app.xml"] = await text("docProps/app.xml");
      for (const e of entries) if (e.name.endsWith(".rels") && !(e.name in edits)) edits[e.name] = relsCache[e.name];
      const removed = Object.entries(parts).filter(([k]) => k !== opts.only).map(([, p]) => p.sheet);
      const drop = dropSheets(edits, removed, entries, relsCache, engine.SHEETS[opts.only].title);
      const kept = parts[opts.only].sheet;   // the only tab is the selected one
      edits[kept] = edits[kept].replace(/<sheetView ([^>]*?)(\/?)>/, (m, a, close) =>
        `<sheetView ${a.replace(/\s*tabSelected="\d+"/, "")} tabSelected="1"${close}>`);
      entries = entries.filter(e => !drop.has(e.name));
      for (const n of drop) delete edits[n];
    }

    const stamp = entries[0];
    entries = entries.map(e => {
      if (!(e.name in edits)) return e;
      const data = enc.encode(edits[e.name]);
      return { name: e.name, method: 0, time: e.time, date: e.date, crc: crc32(data), usize: data.length, raw: data };
    });
    for (const a of added) entries.push({ name: a.name, method: 0, time: stamp.time, date: stamp.date, crc: crc32(a.data), usize: a.data.length, raw: a.data });
    return writeZip(entries);
  }

  // ONE_SHEET: this version honours opts.only (the page checks it, so a stale cached copy can't export all sheets)
  return { build, ONE_SHEET: true, _readZip: readZip, _inflate: inflate };   // _ = for tests
});
