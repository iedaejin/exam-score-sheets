/* Minimal .xlsx access with JSZip + DOMParser: read cell values, write cells in place.
 *
 * Writing edits only the cells it touches (inside the sheet XML), so styles, formulas,
 * conditional formatting, comments and defined names of the template are kept.
 */
(function (SS) {
  "use strict";
  const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

  function colName(c) {
    let s = "";
    while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); }
    return s;
  }
  function colNum(letters) {
    let n = 0;
    for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }
  function splitRef(ref) {
    const m = /^([A-Z]+)(\d+)$/.exec(ref);
    return { col: colNum(m[1]), row: +m[2] };
  }
  const kids = (el, name) => Array.from(el.childNodes).filter((n) => n.nodeType === 1 && (n.localName || n.nodeName) === name);
  const kid = (el, name) => kids(el, name)[0] || null;
  const textOf = (el) => (el ? el.textContent : "");

  function resolveTarget(target, base = "xl/") {
    if (target.startsWith("/")) return target.slice(1);
    const parts = (base + target).split("/"), out = [];
    for (const p of parts) { if (p === "..") out.pop(); else if (p !== "." && p !== "") out.push(p); }
    return out.join("/");
  }
  const xmlEsc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
  const REL_VML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
  const CT_COMMENTS = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
  const CT_VML = "application/vnd.openxmlformats-officedocument.vmlDrawing";
  const PKG_RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
  // Elements that must come after <legacyDrawing> in a worksheet
  const AFTER_LEGACY = ["legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"];

  class Workbook {
    static async open(data) {
      const wb = new Workbook();
      wb.zip = await SS.JSZip().loadAsync(data);
      wb.parser = new (SS.DOMParser())();
      const wbXml = await wb.xml("xl/workbook.xml");
      const rels = await wb.xml("xl/_rels/workbook.xml.rels");
      const relMap = {};
      for (const r of Array.from(rels.getElementsByTagName("Relationship"))) relMap[r.getAttribute("Id")] = r.getAttribute("Target");
      wb.sheets = {};
      for (const s of Array.from(wbXml.getElementsByTagName("sheet"))) {
        const rid = s.getAttributeNS(RNS, "id") || s.getAttribute("r:id");
        wb.sheets[s.getAttribute("name")] = resolveTarget(relMap[rid]);
      }
      wb.workbookXml = wbXml;
      wb.shared = [];
      const sst = wb.zip.file("xl/sharedStrings.xml");
      if (sst) {
        const doc = wb.parser.parseFromString(await sst.async("string"), "application/xml");
        for (const si of Array.from(doc.getElementsByTagName("si"))) {
          wb.shared.push(Array.from(si.getElementsByTagName("t")).map((t) => t.textContent).join(""));
        }
      }
      wb.cache = {};
      return wb;
    }

    async xml(path) {
      const f = this.zip.file(path);
      if (!f) throw new Error(`Not a valid .xlsx file (missing ${path})`);
      return this.parser.parseFromString(await f.async("string"), "application/xml");
    }

    has(name) { return name in this.sheets; }

    async sheet(name) {
      if (!this.has(name)) throw new Error(`This workbook has no "${name}" tab. Use a copy of the current score-sheet-template.xlsx.`);
      if (!this.cache[name]) {
        const sh = new Sheet(this, name, await this.xml(this.sheets[name]));
        await sh.loadComments();
        this.cache[name] = sh;
      }
      return this.cache[name];
    }

    async save() {
      const ser = new (SS.XMLSerializer())();
      for (const name of Object.keys(this.cache)) {
        const sh = this.cache[name];
        if (sh.commentsDirty) await sh.saveComments(ser);
        if (sh.dirty) this.zip.file(this.sheets[name], ser.serializeToString(sh.doc));
      }
      // Ask Excel to recalculate everything when the file is opened (like openpyxl's fullCalcOnLoad)
      let calc = this.workbookXml.getElementsByTagName("calcPr")[0];
      if (!calc) {
        calc = this.workbookXml.createElementNS(NS, "calcPr");
        this.workbookXml.documentElement.appendChild(calc);
      }
      calc.setAttribute("fullCalcOnLoad", "1");
      this.zip.file("xl/workbook.xml", ser.serializeToString(this.workbookXml));
      return this.zip.generateAsync({ type: "uint8array", compression: "DEFLATE",
        mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    }
  }

  class Sheet {
    constructor(wb, name, doc) {
      this.wb = wb; this.name = name; this.doc = doc; this.dirty = false;
      this.data = doc.getElementsByTagName("sheetData")[0];
      this.rows = new Map();
      for (const r of kids(this.data, "row")) this.rows.set(+r.getAttribute("r"), r);
    }

    cellEl(row, col, create) {
      const ref = colName(col) + row;
      let r = this.rows.get(row);
      if (!r) {
        if (!create) return null;
        r = this.doc.createElementNS(NS, "row");
        r.setAttribute("r", String(row));
        const after = Array.from(this.rows.keys()).filter((k) => k > row).sort((a, b) => a - b)[0];
        this.data.insertBefore(r, after ? this.rows.get(after) : null);
        this.rows.set(row, r);
      }
      let before = null;
      for (const c of kids(r, "c")) {
        const cr = c.getAttribute("r");
        if (cr === ref) return c;
        if (!before && splitRef(cr).col > col) before = c;
      }
      if (!create) return null;
      const c = this.doc.createElementNS(NS, "c");
      c.setAttribute("r", ref);
      r.insertBefore(c, before);
      return c;
    }

    /** Typed value of a cell: number, string, boolean or null. Formulas give their cached value. */
    get(row, col) {
      const c = this.cellEl(row, col, false);
      if (!c) return null;
      const t = c.getAttribute("t") || "n";
      if (t === "inlineStr") {
        const is = kid(c, "is");
        return is ? Array.from(is.getElementsByTagName("t")).map((x) => x.textContent).join("") : null;
      }
      const v = kid(c, "v");
      if (!v || v.textContent === "") return null;
      const txt = v.textContent;
      if (t === "s") return this.wb.shared[+txt] ?? "";
      if (t === "str" || t === "e") return txt;
      if (t === "b") return txt === "1";
      const n = Number(txt);
      return Number.isNaN(n) ? txt : n;
    }

    getRef(ref) { const { row, col } = splitRef(ref); return this.get(row, col); }

    get path() { return this.wb.sheets[this.name]; }
    get relsPath() { const p = this.path, i = p.lastIndexOf("/"); return `${p.slice(0, i)}/_rels/${p.slice(i + 1)}.rels`; }

    /** Load the sheet's notes (legacy comments): Map ref -> {author, text, xml}. */
    async loadComments() {
      this.comments = new Map();
      this.commentsDirty = false;
      this.relsDoc = null; this.commentsPath = null; this.vmlPath = null; this.idmap = "1";
      const relsFile = this.wb.zip.file(this.relsPath);
      if (!relsFile) return;
      this.relsDoc = this.wb.parser.parseFromString(await relsFile.async("string"), "application/xml");
      const base = this.path.slice(0, this.path.lastIndexOf("/") + 1);
      for (const r of Array.from(this.relsDoc.getElementsByTagName("Relationship"))) {
        const t = r.getAttribute("Type");
        if (t === REL_COMMENTS) this.commentsPath = resolveTarget(r.getAttribute("Target"), base);
        if (t === REL_VML) { this.vmlPath = resolveTarget(r.getAttribute("Target"), base); this.vmlRelId = r.getAttribute("Id"); }
      }
      if (this.vmlPath && this.wb.zip.file(this.vmlPath)) {
        const m = /idmap[^>]*data="(\d+)/.exec(await this.wb.zip.file(this.vmlPath).async("string"));
        if (m) this.idmap = m[1];
      }
      if (!this.commentsPath || !this.wb.zip.file(this.commentsPath)) return;
      const doc = await this.wb.xml(this.commentsPath);
      const authors = Array.from(doc.getElementsByTagName("author")).map((a) => a.textContent);
      const ser = new (SS.XMLSerializer())();
      for (const c of Array.from(doc.getElementsByTagName("comment"))) {
        const t = kid(c, "text");
        this.comments.set(c.getAttribute("ref"), {
          author: authors[+c.getAttribute("authorId")] || "",
          text: t ? Array.from(t.getElementsByTagName("t")).map((x) => x.textContent).join("") : "",
          xml: t ? ser.serializeToString(t) : null,   // keeps rich text of notes we do not change
        });
      }
    }

    getComment(row, col) { const c = this.comments.get(colName(col) + row); return c ? c.text : null; }

    /** Set (or with null, remove) the note on a cell. */
    setComment(row, col, text, author = "") {
      const ref = colName(col) + row;
      if (text === null || text === undefined || text === "") {
        if (this.comments.delete(ref)) this.commentsDirty = true;
        return;
      }
      const old = this.comments.get(ref);
      if (old && old.text === text && old.author === author) return;
      this.comments.set(ref, { author, text: String(text), xml: null });
      this.commentsDirty = true;
    }

    /** Write comments XML + VML drawing (all note shapes are rebuilt), creating the parts if needed. */
    async saveComments(ser) {
      const zip = this.wb.zip;
      if (!this.commentsPath || !this.vmlPath) await this.createCommentParts(ser);
      const authors = [];
      const aid = (a) => { let i = authors.indexOf(a); if (i < 0) { authors.push(a); i = authors.length - 1; } return i; };
      const refs = [...this.comments.keys()].sort((a, b) => { const p = splitRef(a), q = splitRef(b); return p.row - q.row || p.col - q.col; });
      const items = refs.map((ref) => {
        const c = this.comments.get(ref);
        const text = c.xml || `<text><t xml:space="preserve">${xmlEsc(c.text)}</t></text>`;
        return `<comment ref="${ref}" authorId="${aid(c.author)}" shapeId="0">${text}</comment>`;
      });
      zip.file(this.commentsPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="${NS}"><authors>` +
        authors.map((a) => `<author>${xmlEsc(a)}</author>`).join("") + `</authors><commentList>${items.join("")}</commentList></comments>`);
      const base = 1024 * (+this.idmap || 1);
      const shapes = refs.map((ref, i) => {
        const { row, col } = splitRef(ref);
        return `<v:shape id="_x0000_s${base + 1 + i}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:144pt;height:79pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
          `<v:fill color2="#ffffe1"/><v:shadow color="black" obscured="t"/><v:path o:connecttype="none"/>` +
          `<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>` +
          `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill>` +
          `<x:Row>${row - 1}</x:Row><x:Column>${col - 1}</x:Column></x:ClientData></v:shape>`;
      });
      zip.file(this.vmlPath, `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">` +
        `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${this.idmap}"/></o:shapelayout>` +
        `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>` +
        shapes.join("") + `</xml>`);
      this.commentsDirty = false;
    }

    async createCommentParts(ser) {
      const zip = this.wb.zip;
      const free = (pre, ext) => { let i = 1; while (zip.file(`${pre}${i}.${ext}`)) i++; return `${pre}${i}.${ext}`; };
      if (!this.relsDoc) this.relsDoc = this.wb.parser.parseFromString(`<Relationships xmlns="${PKG_RELS}"/>`, "application/xml");
      const root = this.relsDoc.documentElement;
      const ids = new Set(Array.from(root.getElementsByTagName("Relationship")).map((r) => r.getAttribute("Id")));
      const newId = () => { let i = 1; while (ids.has(`rId${i}`)) i++; ids.add(`rId${i}`); return `rId${i}`; };
      const addRel = (type, path) => {
        const r = this.relsDoc.createElementNS(PKG_RELS, "Relationship");
        const id = newId();
        r.setAttribute("Id", id); r.setAttribute("Type", type); r.setAttribute("Target", "/" + path);
        root.appendChild(r);
        return id;
      };
      const ct = await this.wb.xml("[Content_Types].xml");
      const CTNS = "http://schemas.openxmlformats.org/package/2006/content-types";
      if (!this.commentsPath) {
        this.commentsPath = free("xl/comments", "xml");
        addRel(REL_COMMENTS, this.commentsPath);
        const o = ct.createElementNS(CTNS, "Override");
        o.setAttribute("PartName", "/" + this.commentsPath); o.setAttribute("ContentType", CT_COMMENTS);
        ct.documentElement.appendChild(o);
      }
      if (!this.vmlPath) {
        this.vmlPath = free("xl/drawings/vmlDrawing", "vml");
        this.vmlRelId = addRel(REL_VML, this.vmlPath);
        const hasVml = Array.from(ct.getElementsByTagName("Default")).some((d) => d.getAttribute("Extension") === "vml");
        if (!hasVml) {
          const d = ct.createElementNS(CTNS, "Default");
          d.setAttribute("Extension", "vml"); d.setAttribute("ContentType", CT_VML);
          ct.documentElement.insertBefore(d, ct.documentElement.firstChild);
        }
      }
      zip.file("[Content_Types].xml", ser.serializeToString(ct));
      zip.file(this.relsPath, ser.serializeToString(this.relsDoc));
      // <legacyDrawing r:id="..."/> in the worksheet, in schema order
      const ws = this.doc.documentElement;
      let ld = kid(ws, "legacyDrawing");
      if (!ld) {
        ld = this.doc.createElementNS(NS, "legacyDrawing");
        const before = Array.from(ws.childNodes).find((n) => n.nodeType === 1 && AFTER_LEGACY.includes(n.localName || n.nodeName)) || null;
        ws.insertBefore(ld, before);
      }
      ld.setAttributeNS(RNS, "r:id", this.vmlRelId);
      this.dirty = true;
    }

    /** Set a value (number, string or null); keeps the cell style. */
    set(row, col, value) {
      const c = this.cellEl(row, col, value !== null && value !== undefined && value !== "");
      if (!c) return;
      this.dirty = true;
      for (const ch of Array.from(c.childNodes)) c.removeChild(ch);
      c.removeAttribute("t");
      if (value === null || value === undefined || value === "") return;
      if (typeof value === "number") {
        const v = this.doc.createElementNS(NS, "v");
        v.appendChild(this.doc.createTextNode(String(value)));
        c.appendChild(v);
      } else {
        c.setAttribute("t", "inlineStr");
        const is = this.doc.createElementNS(NS, "is");
        const t = this.doc.createElementNS(NS, "t");
        const s = String(value);
        if (/^\s|\s$/.test(s)) t.setAttribute("xml:space", "preserve");
        t.appendChild(this.doc.createTextNode(s));
        is.appendChild(t);
        c.appendChild(is);
      }
    }
  }

  SS.xlsx = { Workbook, colName, colNum };
})(globalThis.SS = globalThis.SS || {});
