/*
 * Minimal PDF writer: one page holding one RGB image, compressed losslessly
 * (FlateDecode) so thin drawing lines stay sharp. No libraries; uses the
 * browser's CompressionStream("deflate") (zlib format, which PDF expects).
 *
 *   PdfExport.fromRgb(rgb, width, height, { pageW, pageH, title }) -> Promise<Blob>
 *     rgb   Uint8Array of width*height*3 bytes
 *     pageW / pageH   page size in points (A3 landscape = 1190.55 x 841.89)
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.PdfExport = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  async function deflate(bytes) {
    const cs = new CompressionStream("deflate");
    const out = await new Response(new Blob([bytes]).stream().pipeThrough(cs)).arrayBuffer();
    return new Uint8Array(out);
  }

  const pdfString = s => "(" + String(s).replace(/[\\()]/g, m => "\\" + m).replace(/[^\x20-\x7e]/g, "?") + ")";

  async function fromRgb(rgb, width, height, opts) {
    opts = opts || {};
    const pageW = opts.pageW || 1190.55, pageH = opts.pageH || 841.89;
    const img = await deflate(rgb);
    const enc = new TextEncoder();
    const content = enc.encode(`q\n${pageW} 0 0 ${pageH} 0 0 cm\n/Im0 Do\nQ\n`);
    const now = new Date(), pad = n => String(n).padStart(2, "0");
    const date = `D:${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;

    // objects: 1 catalog, 2 pages, 3 page, 4 image, 5 content, 6 info
    const objs = [
      enc.encode("<< /Type /Catalog /Pages 2 0 R >>"),
      enc.encode("<< /Type /Pages /Kids [3 0 R] /Count 1 >>"),
      enc.encode(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pageW} ${pageH}] /Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>`),
      [enc.encode(`<< /Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length ${img.length} >>\nstream\n`), img, enc.encode("\nendstream")],
      [enc.encode(`<< /Length ${content.length} >>\nstream\n`), content, enc.encode("endstream")],
      enc.encode(`<< /Title ${pdfString(opts.title || "Drawing")} /Producer (Design Framework) /CreationDate (${date}) >>`),
    ];
    const parts = [enc.encode("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n")];
    let offset = parts[0].length;
    const offsets = [];
    objs.forEach((o, i) => {
      offsets.push(offset);
      const chunks = [enc.encode(`${i + 1} 0 obj\n`), ...(Array.isArray(o) ? o : [o]), enc.encode("\nendobj\n")];
      for (const c of chunks) { parts.push(c); offset += c.length; }
    });
    let xref = `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
    for (const off of offsets) xref += String(off).padStart(10, "0") + " 00000 n \n";
    xref += `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R /Info 6 0 R >>\nstartxref\n${offset}\n%%EOF\n`;
    parts.push(enc.encode(xref));
    return new Blob(parts, { type: "application/pdf" });
  }

  return { fromRgb };
});
