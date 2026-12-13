// 최소 XLSX 작성기: 외부 라이브러리 없이 수식, 캐시값, 서식, 열 너비, 틀 고정, 병합을 지원
(function (root) {
  "use strict";
  const enc = (s) => new TextEncoder().encode(s);
  const xmlEsc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]))
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "");

  // ---------- zip (store)
  const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(b) { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function zip(files, date) {
    const d = date || new Date();
    const dosT = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    const dosD = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    const parts = [], central = []; let off = 0;
    for (const f of files) {
      const name = enc(f.name), data = typeof f.data === "string" ? enc(f.data) : f.data, crc = crc32(data);
      const h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true);
      h.setUint16(10, dosT, true); h.setUint16(12, dosD, true); h.setUint32(14, crc, true);
      h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
      parts.push(new Uint8Array(h.buffer), name, data);
      const c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true);
      c.setUint16(12, dosT, true); c.setUint16(14, dosD, true); c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true);
      c.setUint16(28, name.length, true); c.setUint32(42, off, true);
      central.push(new Uint8Array(c.buffer), name);
      off += 30 + name.length + data.length;
    }
    const cdSize = central.reduce((a, b) => a + b.length, 0);
    const e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
    e.setUint32(12, cdSize, true); e.setUint32(16, off, true);
    const all = parts.concat(central, [new Uint8Array(e.buffer)]);
    const out = new Uint8Array(all.reduce((a, b) => a + b.length, 0)); let p = 0;
    for (const a of all) { out.set(a, p); p += a.length; }
    return out;
  }

  // ---------- addresses
  function col(n) { let s = ""; n++; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; } // 0 → A
  function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }
  function parse(ref) { const m = /^([A-Z]+)(\d+)$/.exec(ref); return { c: colNum(m[1]), r: +m[2] }; }

  // ---------- styles
  const FONT = {
    base: { color: "FF000000" }, input: { color: "FF0000FF" }, link: { color: "FF00803C" },
    head: { color: "FFFFFFFF", bold: true }, title: { color: "FF26215C", bold: true, sz: 14 }, sub: { color: "FF26215C", bold: true, sz: 11 },
    bold: { color: "FF000000", bold: true }, note: { color: "FF6B6B6B" }, warn: { color: "FFC00000" }, ok: { color: "FF00803C", bold: true },
    big: { color: "FF26215C", bold: true, sz: 13 }, bandv: { color: "FFFFFFFF", bold: true, sz: 13 }, bandk: { color: "FFAFA9EC" },
  };
  const FILL = { input: "FFFFF5D6", head: "FF26215C", sec: "FFEEEDF5", na: "FFF2F2F2", band: "FF26215C", key: "FFF7F6FB" };
  const NUMFMT = {
    usd: "#,##0.0;(#,##0.0);\"–\"", usd2: "#,##0.00;(#,##0.00);\"–\"", usd3: "#,##0.000;(#,##0.000);0.000", pct: "0.0%", pct2: "0.00%", pct0: "0%",
    yr: "0.00", y1: "0.0", year: "0", int: "#,##0", krw: "#,##0", x: "0.000", x2: "0.00\"x\"", f4: "0.0000", e: "0.00E+00",
  };

  class Book {
    constructor() { this.sheets = []; this.st = new Map(); this.stList = []; this.style({}); }
    sheet(name) { const s = new Sheet(this, name); this.sheets.push(s); return s; }
    style(o) {
      const k = JSON.stringify([o.font || "base", o.fill || "", o.fmt || "", !!o.wrap, o.align || "", o.valign || "", !!o.border, o.indent || 0]);
      if (!this.st.has(k)) { this.st.set(k, this.stList.length); this.stList.push(o); }
      return this.st.get(k);
    }
    stylesXml() {
      const fonts = [], fontIdx = new Map(), fills = [], fillIdx = new Map(), fmts = [], fmtIdx = new Map();
      const fontOf = (k) => { if (!fontIdx.has(k)) { fontIdx.set(k, fonts.length); const f = FONT[k]; fonts.push(`<font>${f.bold ? "<b/>" : ""}<sz val="${f.sz || 10}"/><color rgb="${f.color}"/><name val="맑은 고딕"/><family val="3"/><charset val="129"/></font>`); } return fontIdx.get(k); };
      fontOf("base");
      const fillOf = (k) => { if (!k) return 0; if (!fillIdx.has(k)) { fillIdx.set(k, fills.length + 2); fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="${FILL[k]}"/><bgColor indexed="64"/></patternFill></fill>`); } return fillIdx.get(k); };
      const fmtOf = (k) => { if (!k) return 0; if (k === "text") return 49; if (!fmtIdx.has(k)) { fmtIdx.set(k, 164 + fmts.length); fmts.push(`<numFmt numFmtId="${164 + fmts.length}" formatCode="${xmlEsc(NUMFMT[k] || k)}"/>`); } return fmtIdx.get(k); };
      const xfs = this.stList.map((o) => {
        const fo = fontOf(o.font || "base"), fi = fillOf(o.fill), nf = fmtOf(o.fmt);
        const al = (o.wrap || o.align || o.valign || o.indent) ? `<alignment${o.align ? ` horizontal="${o.align}"` : ""}${o.valign ? ` vertical="${o.valign}"` : ' vertical="top"'}${o.wrap ? ' wrapText="1"' : ""}${o.indent ? ` indent="${o.indent}"` : ""}/>` : "";
        return `<xf numFmtId="${nf}" fontId="${fo}" fillId="${fi}" borderId="${o.border ? 1 : 0}" xfId="0"${nf ? ' applyNumberFormat="1"' : ""} applyFont="1"${fi ? ' applyFill="1"' : ""}${o.border ? ' applyBorder="1"' : ""}${al ? ' applyAlignment="1">' + al + "</xf>" : "/>"}`;
      });
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
        + (fmts.length ? `<numFmts count="${fmts.length}">${fmts.join("")}</numFmts>` : "")
        + `<fonts count="${fonts.length}">${fonts.join("")}</fonts>`
        + `<fills count="${fills.length + 2}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fills.join("")}</fills>`
        + `<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color rgb="FFBFBCD9"/></bottom><diagonal/></border></borders>`
        + `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`
        + `<cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs>`
        + `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
    }
    build(meta = {}) {
      const files = [];
      const n = this.sheets.length;
      files.push({ name: "[Content_Types].xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${this.sheets.map((s, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>` });
      files.push({ name: "_rels/.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>` });
      const now = (meta.date || new Date()).toISOString().replace(/\.\d+Z$/, "Z");
      files.push({ name: "docProps/core.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${xmlEsc(meta.title || "")}</dc:title><dc:creator>${xmlEsc(meta.creator || "")}</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>` });
      files.push({ name: "docProps/app.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>` });
      files.push({ name: "xl/workbook.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets>${this.sheets.map((s, i) => `<sheet name="${xmlEsc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>` });
      files.push({ name: "xl/_rels/workbook.xml.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${this.sheets.map((s, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` });
      this.sheets.forEach((s, i) => files.push({ name: `xl/worksheets/sheet${i + 1}.xml`, data: s.xml(i === 0, meta.noCache) }));
      files.push({ name: "xl/styles.xml", data: this.stylesXml() });
      return zip(files, meta.date);
    }
  }

  class Sheet {
    constructor(book, name) { this.book = book; this.name = name; this.cells = new Map(); this.widths = {}; this.merges = []; this.freeze = null; this.heights = {}; this.tab = null; this.dv = []; }
    q() { return "'" + this.name.replace(/'/g, "''") + "'"; }
    // 다른 시트에서 이 시트의 셀을 가리킬 때 쓰는 주소 ($ 절대참조)
    abs(ref) { const p = parse(ref); return this.q() + "!$" + col(p.c) + "$" + p.r; }
    range(a, b) { const p = parse(a), q = parse(b); return this.q() + "!$" + col(p.c) + "$" + p.r + ":$" + col(q.c) + "$" + q.r; }
    set(ref, val, style) {
      // val: number | string | null | {f, v}
      let o = style || {};
      if (val && typeof val === "object" && "f" in val && !o.font) o = Object.assign({}, o, { font: val.f.includes("!") ? "link" : "base" });
      this.cells.set(ref, { val, s: this.book.style(o) });
      return ref;
    }
    width(c, w) { this.widths[typeof c === "string" ? colNum(c) : c] = w; }
    merge(a, b) { this.merges.push(a + ":" + b); }
    // 데이터 유효성: list(목록) 또는 whole(정수 범위)
    validate(ref, o) { this.dv.push(Object.assign({ ref }, o)); }
    height(r, h) { this.heights[r] = h; }
    xml(selected, noCache) {
      const rows = new Map();
      for (const [ref, c] of this.cells) { const p = parse(ref); if (!rows.has(p.r)) rows.set(p.r, []); rows.get(p.r).push([p.c, ref, c]); }
      const rnums = [...rows.keys()].sort((a, b) => a - b);
      let maxC = 0;
      const body = rnums.map((r) => {
        const cs = rows.get(r).sort((a, b) => a[0] - b[0]);
        maxC = Math.max(maxC, cs[cs.length - 1][0]);
        return `<row r="${r}"${this.heights[r] ? ` ht="${this.heights[r]}" customHeight="1"` : ""}>` + cs.map(([, ref, c]) => cellXml(ref, c, noCache)).join("") + "</row>";
      }).join("");
      const ws = Object.keys(this.widths).map(Number).sort((a, b) => a - b);
      const cols = ws.length ? "<cols>" + ws.map((c) => `<col min="${c + 1}" max="${c + 1}" width="${this.widths[c]}" customWidth="1"/>`).join("") + "</cols>" : "";
      let pane = "";
      if (this.freeze) { const p = parse(this.freeze); const xs = p.c, ys = p.r - 1; pane = `<pane${xs ? ` xSplit="${xs}"` : ""}${ys ? ` ySplit="${ys}"` : ""} topLeftCell="${this.freeze}" activePane="${xs && ys ? "bottomRight" : ys ? "bottomLeft" : "topRight"}" state="frozen"/>`; }
      const dim = rnums.length ? `A1:${col(maxC)}${rnums[rnums.length - 1]}` : "A1";
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
        + ((this.tab || this.fit) ? `<sheetPr>${this.tab ? `<tabColor rgb="${this.tab}"/>` : ""}${this.fit ? '<pageSetUpPr fitToPage="1"/>' : ""}</sheetPr>` : "")
        + `<dimension ref="${dim}"/><sheetViews><sheetView workbookViewId="0" showGridLines="0"${selected ? ' tabSelected="1"' : ""}>${pane}</sheetView></sheetViews>`
        + `<sheetFormatPr defaultRowHeight="16.5"/>${cols}<sheetData>${body}</sheetData>`
        + (this.merges.length ? `<mergeCells count="${this.merges.length}">${this.merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` : "")
        + (this.dv.length ? `<dataValidations count="${this.dv.length}">${this.dv.map((d) => d.list
          ? `<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="입력값 확인" error="${xmlEsc(d.msg || "목록에서 고르십시오.")}" sqref="${d.ref}"><formula1>"${xmlEsc(d.list.join(","))}"</formula1></dataValidation>`
          : `<dataValidation type="${d.type || "whole"}" operator="between" allowBlank="1" showErrorMessage="1" errorTitle="입력값 확인" error="${xmlEsc(d.msg || "")}" sqref="${d.ref}"><formula1>${d.min}</formula1><formula2>${d.max}</formula2></dataValidation>`).join("")}</dataValidations>` : "")
        + `<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape"${this.fit ? ' fitToWidth="1" fitToHeight="0"' : ""}/></worksheet>`;
    }
  }

  function cellXml(ref, c, noCache) {
    const v = c.val, s = c.s ? ` s="${c.s}"` : "";
    if (v === null || v === undefined || v === "") return `<c r="${ref}"${s}/>`;
    if (typeof v === "number") return isFinite(v) ? `<c r="${ref}"${s}><v>${num(v)}</v></c>` : `<c r="${ref}"${s}/>`;
    if (typeof v === "string") return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
    const f = `<f>${xmlEsc(v.f.replace(/^=/, ""))}</f>`;
    if (noCache || v.v === undefined || v.v === null || (typeof v.v === "number" && !isFinite(v.v))) return `<c r="${ref}"${s}>${f}</c>`;
    if (typeof v.v === "string") return `<c r="${ref}"${s} t="str">${f}<v>${xmlEsc(v.v)}</v></c>`;
    if (typeof v.v === "boolean") return `<c r="${ref}"${s} t="b">${f}<v>${v.v ? 1 : 0}</v></c>`;
    return `<c r="${ref}"${s}>${f}<v>${num(v.v)}</v></c>`;
  }
  function num(x) { return String(Object.is(x, -0) ? 0 : x); }

  const api = { Book, col, colNum, parse, zip, crc32 };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.XLSXW = api;
})(typeof window !== "undefined" ? window : globalThis);
