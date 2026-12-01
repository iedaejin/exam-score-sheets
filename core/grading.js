/* Scan results -> Grading tab and report (port of write_grading / read_key_map / the report in read_scans.py). */
(function (SS) {
  "use strict";
  const GR_Q0 = 12, GR_ROW0 = 7, GR_ROWS = 200;
  const AUTHOR = "read_scans";
  const empty = (v) => v === null || v === undefined || v === "";
  const txt = (v) => (empty(v) ? "" : String(v).trim());
  const asKey = (v) => (/^\d+$/.test(v) ? Number(v) : v);

  /** {key: Map code -> version, labels} from the Key tab (for exam-grid pages and question names). */
  async function readKeyMap(wb) {
    const key = new Map(), labels = [];
    if (!wb.has("Key")) return { key, labels };
    const ws = await wb.sheet("Key");
    const { KEY_Q0, KEY_ROW0, KEY_ROWS } = SS.setup;
    for (let c = KEY_Q0; c < KEY_Q0 + 120; c++) labels.push(txt(ws.get(6, c)));
    while (labels.length && !labels[labels.length - 1]) labels.pop();
    for (let r = KEY_ROW0; r < KEY_ROW0 + KEY_ROWS; r++) {
      const v = txt(ws.get(r, 1)), c = txt(ws.get(r, 2));
      if (c) key.set(/^\d+$/.test(c) ? c.padStart(6, "0") : c, v);
    }
    return { key, labels };
  }

  /** Same student ID read twice: note it on the later page. */
  function markDuplicates(sheets, dryRun) {
    const seen = new Map();
    for (const sh of sheets) {
      if (!sh.studentId || sh.studentId.includes("?")) continue;
      if (seen.has(sh.studentId)) sh.issues.push(`same student ID as ${seen.get(sh.studentId)}` + (dryRun ? "" : ": the later page replaced the earlier one"));
      else seen.set(sh.studentId, sh.source);
    }
  }

  /** Write the read pages into the Grading tab. Returns Map sheet -> row. */
  async function writeGrading(wb, sheets) {
    if (!wb.has("Grading")) throw new Error("This workbook has no Grading tab. Use a copy of the current score-sheet-template.xlsx.");
    const g = await wb.sheet("Grading");
    const rows = Array.from({ length: GR_ROWS }, (_, i) => GR_ROW0 + i);
    const byId = new Map(), bySrc = new Map(), used = new Set();
    for (const r of rows) {
      const id = g.get(r, 2), a = g.get(r, 1);
      if (!empty(id)) { byId.set(txt(id), r); used.add(r); }
      if (typeof a === "string" && a.startsWith("(scan ")) bySrc.set(a, r);
      if (!empty(a) || !empty(g.get(r, 3))) used.add(r);
    }
    const free = rows.filter((r) => !used.has(r));
    const placed = new Map();
    for (const sh of sheets) {
      if (!sh.lay) continue;
      const grid = sh.lay instanceof SS.omr.GridLayout;
      let r = sh.studentId && !sh.studentId.includes("?") ? byId.get(sh.studentId) : undefined;
      if (r === undefined && !sh.studentId) r = bySrc.get(`(scan ${sh.source})`);
      if (r === undefined) {
        r = free.shift();
        if (r === undefined) throw new Error(`The Grading tab is full (${GR_ROWS} rows).`);
        if (sh.studentId) byId.set(sh.studentId, r);
      }
      if (empty(g.get(r, 1))) g.set(r, 1, `(scan ${sh.source})`);
      if (sh.studentId || !grid) g.set(r, 2, sh.studentId || null);
      g.set(r, 3, asKey(sh.lay.code ? sh.lay.code : sh.lay.version));
      sh.answers.forEach((a, q) => {
        g.set(r, GR_Q0 + q, a || null);
        g.setComment(r, GR_Q0 + q, sh.cellNotes.has(q) ? `Scan: ${sh.cellNotes.get(q)}` : null, AUTHOR);
      });
      let issues = sh.issues;
      if (grid && !empty(g.get(r, 2))) issues = issues.filter((i) => !i.startsWith("student ID: handwritten"));
      const note = issues.join("; ");
      g.setComment(r, 2, note ? `Scan (${sh.source}): ${note}` : null, AUTHOR);
      placed.set(sh, r);
    }
    return placed;
  }

  function csvCell(v) {
    const s = String(v);
    return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  }

  /** scan-report.csv, same columns as the Python tool. */
  function reportCsv(sheets, skipped, placed) {
    const lines = [["page", "grading_row", "student_id", "version", "code", "answers", "issues"]];
    for (const sh of sheets) {
      const notes = sh.lay ? sh.issues.concat([...sh.cellNotes].map(([q, n]) => `${sh.lay.label(q)}: ${n}`)) : sh.issues;
      lines.push([sh.source, placed.get(sh) || "", sh.studentId, sh.lay ? sh.lay.version : "", sh.lay ? sh.lay.code : "",
        sh.answers.map((a) => a || "-").join(" "), notes.join(" | ")]);
    }
    for (const s of skipped) lines.push([s.source, "", "", "", "", "", "skipped: " + s.issues.join(" | ")]);
    return lines.map((l) => l.map(csvCell).join(",")).join("\r\n") + "\r\n";
  }

  /** Issues that need a look (the handwritten-ID reminder does not count). */
  const realIssues = (sh) => sh.issues.filter((i) => i !== SS.omr.HAND);
  const needsCheck = (sh) => realIssues(sh).length > 0 || sh.cellNotes.size > 0;

  SS.grading = { readKeyMap, writeGrading, reportCsv, markDuplicates, realIssues, needsCheck, GR_Q0, GR_ROW0, GR_ROWS };
})(globalThis.SS = globalThis.SS || {});
