/* Setup and Key tabs: same rules as scripts/make_score_sheets.py and scripts/import_key.py. */
(function (SS) {
  "use strict";

  // Libraries: globals in the browser; the tests inject them.
  SS.JSZip = SS.JSZip || (() => globalThis.JSZip);
  SS.jsPDF = SS.jsPDF || (() => globalThis.jspdf.jsPDF);
  SS.qrcode = SS.qrcode || (() => globalThis.qrcode);
  SS.DOMParser = SS.DOMParser || (() => globalThis.DOMParser);
  SS.XMLSerializer = SS.XMLSerializer || (() => globalThis.XMLSerializer);
  SS.jsQR = SS.jsQR || (() => globalThis.jsQR);

  const LETTERS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
  const KEY_Q0 = 3, KEY_ROW0 = 7, KEY_ROWS = 100, MAX_ITEMS = 120;
  const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  /** Python's f"{x:g}" for the numbers we show (points, grades). */
  function fmt(x) {
    return String(parseFloat(Number(x).toPrecision(6)));
  }
  function safeName(s, fallback) {
    return String(s).replace(/[^A-Za-z0-9]+/g, "-").replace(/^-+|-+$/g, "") || fallback;
  }
  function cellText(v) {
    if (v === null || v === undefined) return "";
    return String(v).trim();
  }
  function excelDate(v) {
    if (typeof v !== "number") return null;
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v * 86400000));
    return d;
  }
  function dateText(d) {
    return `${String(d.getUTCDate()).padStart(2, "0")} ${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}`;
  }

  class Section {
    constructor(name, n, points, first) {
      this.name = name; this.n = n; this.points = points; this.first = first; this.qpoints = [];
    }
    pts(k) { return k < this.qpoints.length ? this.qpoints[k] : this.points; }
    get maxPoints() { let s = 0; for (let k = 0; k < this.n; k++) s += this.pts(k); return s; }
    get pointsEach() {
      const vals = new Set();
      for (let k = 0; k < this.n; k++) vals.add(this.pts(k));
      return vals.size === 1 ? fmt([...vals][0]) : "varies";
    }
  }

  class Setup {
    qlabel(q) { return (q <= this.labels.length ? this.labels[q - 1] : "") || String(q); }
    qrange(s) {
      const pre = (x) => (/^\d+$/.test(x) ? `Q${x}` : x);
      const a = this.qlabel(s.first), b = this.qlabel(s.first + s.n - 1);
      return s.n === 1 ? pre(a) : `${pre(a)}–${pre(b)}`;
    }
    versionList() {
      if (this.keyVersions.length) return this.keyVersions;
      return Array.from(LETTERS.slice(0, this.versions)).map((c) => [c, ""]);
    }
    get totalQ() { return this.sections.reduce((a, s) => a + s.n, 0); }
    get totalPoints() { return this.sections.reduce((a, s) => a + s.maxPoints, 0); }
    get active() { return this.sections.filter((s) => s.n > 0); }
    infoBits(withCounts) {
      const bits = [];
      if (this.date) bits.push(dateText(this.date));
      if (this.minutes) bits.push(`${this.minutes} minutes`);
      if (withCounts) bits.push(`${this.totalQ} questions`, `${fmt(this.totalPoints)} points`);
      return bits;
    }
    /** Exam form rows: {w: column widths (cm), pairs: [[label, value], …]}. Empty values are written by hand. */
    formRows() {
      const w2 = [2.6, 5.6, 3.8, 5.0];
      return [
        { w: [2.6, 14.4], pairs: [["Program:", this.program || ""]] },
        { w: w2, pairs: [["Subject:", this.course || ""], ["Year/ Campus/ Group:", this.group || ""]] },
        { w: w2, pairs: [["Type of Exam:", this.exam || ""], ["Date:", this.date ? dateText(this.date) : ""]] },
      ];
    }
    get safeExam() { return safeName(this.exam, "exam"); }
  }

  async function readSetup(wb) {
    const ws = await wb.sheet("Setup");
    const num = (ref, d) => { const v = ws.getRef(ref); return v === null || v === "" ? d : Number(v); };
    const st = new Setup();
    st.sections = [];
    let q = 1;
    for (let r = 15; r <= 18; r++) {
      const s = new Section(String(ws.getRef(`A${r}`)), Math.trunc(num(`B${r}`, 0)), num(`C${r}`, 0), q);
      q += s.n;
      st.sections.push(s);
    }
    st.course = cellText(ws.getRef("B4"));
    st.exam = cellText(ws.getRef("B5")) || "Exam";
    st.program = cellText(ws.getRef("F4"));   // exam form; empty = written by hand
    st.group = cellText(ws.getRef("F5"));
    st.date = excelDate(ws.getRef("B6"));
    st.minutes = Math.trunc(num("B7", 0));
    st.versions = Math.trunc(num("B8", 1));
    st.options = Math.trunc(num("B9", 4));
    st.maxGrade = num("B10", 10);
    st.openPlace = cellText(ws.getRef("B11")) || "Exam booklet";
    st.openLines = Math.trunc(num("B12", 6));
    st.keyVersions = [];
    st.labels = [];
    if (wb.has("Key")) readKey(await wb.sheet("Key"), st);
    if (!st.keyVersions.length && !(st.versions >= 1 && st.versions <= 26)) throw new Error("Number of versions must be 1–26 (or list the versions on the Key tab)");
    if (!(st.options >= 2 && st.options <= 6)) throw new Error("Options per MCQ must be 2–6");
    if (st.totalQ === 0) throw new Error("No questions in Setup (all counts are 0)");
    return st;
  }

  function readKey(ws, st) {
    let rows = [];
    for (let r = KEY_ROW0; r < KEY_ROW0 + KEY_ROWS; r++) {
      const v = cellText(ws.get(r, 1)), c = cellText(ws.get(r, 2));
      if (v || c) rows.push([v || c, v ? c : ""]);
    }
    if (rows.length && rows.every(([v]) => /^\d+$/.test(v))) {
      const w = Math.max(...rows.map(([v]) => v.length));
      rows = rows.map(([v, c]) => [v.padStart(w, "0"), c]);
    }
    st.keyVersions = rows;
    st.labels = [];
    for (let k = 0; k < st.totalQ; k++) st.labels.push(cellText(ws.get(6, KEY_Q0 + k)));
    for (const s of st.sections) {
      s.qpoints = [];
      for (let k = 0; k < s.n; k++) {
        const v = ws.get(3, KEY_Q0 + s.first - 1 + k);
        s.qpoints.push(typeof v === "number" ? v : s.points);
      }
    }
  }

  /** Minimal RFC 4180 CSV parser (quotes, commas, newlines in quotes, BOM). */
  function parseCSV(text) {
    text = text.replace(/^﻿/, "");
    const rows = []; let row = [], cur = "", inQ = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQ) {
        if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else inQ = false; }
        else cur += ch;
      } else if (ch === '"') inQ = true;
      else if (ch === ",") { row.push(cur); cur = ""; }
      else if (ch === "\n" || ch === "\r") {
        if (ch === "\r" && text[i + 1] === "\n") i++;
        row.push(cur); rows.push(row); row = []; cur = "";
      } else cur += ch;
    }
    if (cur !== "" || row.length) { row.push(cur); rows.push(row); }
    return rows;
  }

  /** Copy a versions-key.csv into the Key tab. Returns {messages, warnings}. Throws on errors. */
  async function importKey(wb, csvText, { labels = true } = {}) {
    const rows = parseCSV(csvText);
    if (rows.length < 2) throw new Error("The CSV has no data rows.");
    const head = rows[0].map((h) => h.trim());
    const low = head.map((h) => h.toLowerCase());
    const vCol = low.includes("version") ? low.indexOf("version") : 0;
    const cCol = low.includes("code") ? low.indexOf("code") : null;
    const ansCols = low.map((h, i) => i).filter((i) => i !== vCol && i !== cCol && !["seed", "pages"].includes(low[i]) && !low[i].endsWith("_orig"));
    if (!ansCols.length) throw new Error("No answer columns found in the CSV.");
    if (ansCols.length > MAX_ITEMS) throw new Error(`${ansCols.length} answer columns; the template holds ${MAX_ITEMS}.`);
    let data = rows.slice(1).filter((r) => r.some((x) => x.trim()));
    const ver = (r) => (r[vCol] || "").trim();
    const ptsRows = data.filter((r) => ver(r).toLowerCase() === "points");
    data = data.filter((r) => ver(r).toLowerCase() !== "points");
    if (data.length > KEY_ROWS) throw new Error(`${data.length} versions; the Key tab holds ${KEY_ROWS}.`);

    const st = await wb.sheet("Setup");
    const ws = await wb.sheet("Key");
    const n = [15, 16, 17, 18].map((r) => Math.trunc(Number(st.getRef(`B${r}`) || 0)));
    const options = Math.trunc(Number(st.getRef("B9") || 4));
    const auto = n[0] + n[1];
    const total = n.reduce((a, b) => a + b, 0);
    if (ansCols.length > total) throw new Error(`The key has ${ansCols.length} answers but Setup has only ${total} questions. Fix Setup first.`);

    for (let r = KEY_ROW0; r < KEY_ROW0 + KEY_ROWS; r++) for (let c = 1; c < KEY_Q0 + MAX_ITEMS; c++) ws.set(r, c, null);
    for (let c = KEY_Q0; c < KEY_Q0 + MAX_ITEMS; c++) {
      ws.set(6, c, null);
      if (ptsRows.length) ws.set(3, c, null);
    }
    const pad = (r) => r.concat(Array(Math.max(0, head.length - r.length)).fill(""));
    if (ptsRows.length) {
      const r = pad(ptsRows[0]);
      ansCols.forEach((i, k) => {
        const x = r[i].trim();
        if (x && Number.isNaN(Number(x))) throw new Error(`points row: '${r[i]}' (${head[i]}) is not a number`);
        ws.set(3, KEY_Q0 + k, x ? Number(x) : null);
      });
    }
    if (labels) ansCols.forEach((i, k) => ws.set(6, KEY_Q0 + k, head[i]));
    const asNum = (x) => (/^\d+$/.test(x.trim()) ? Number(x.trim()) : x.trim());
    const bad = [];
    const letters = LETTERS.slice(0, options);
    data.forEach((r0, j) => {
      const r = pad(r0);
      ws.set(KEY_ROW0 + j, 1, asNum(r[vCol]));
      if (cCol !== null) ws.set(KEY_ROW0 + j, 2, asNum(r[cCol]));
      ansCols.forEach((i, k) => {
        const a = r[i].trim().toUpperCase();
        ws.set(KEY_ROW0 + j, KEY_Q0 + k, a || null);
        const q = k + 1;
        if (q <= n[0] && !(a.length === 1 && letters.includes(a))) bad.push(`version ${r[vCol]}, Q${q} (${head[i]}): '${a}' is not one of ${letters}`);
        else if (q > n[0] && q <= auto && !["T", "F"].includes(a.slice(0, 1))) bad.push(`version ${r[vCol]}, Q${q} (${head[i]}): '${a}' is not T or F`);
      });
    });
    const messages = [`Imported ${data.length} versions × ${ansCols.length} answers into the Key tab`];
    const warnings = [];
    if (ansCols.length !== auto) warnings.push(`The key has ${ansCols.length} answers, but Setup has ${n[0]} MCQ + ${n[1]} T/F = ${auto}. Check the question counts in Setup.`);
    warnings.push(...bad.slice(0, 10));
    if (bad.length > 10) warnings.push(`… and ${bad.length - 10} more`);
    return { messages, warnings };
  }

  SS.setup = { readSetup, importKey, parseCSV, fmt, safeName, dateText, LETTERS, KEY_Q0, KEY_ROW0, KEY_ROWS };
})(globalThis.SS = globalThis.SS || {});
