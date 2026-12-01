/* One Word score sheet per version, written as raw WordprocessingML (same layout as make_score_sheets.py). */
(function (SS) {
  "use strict";
  const { fmt, safeName, LETTERS } = SS.setup;
  const NAVY = "1F3864", SOFT = "D9E2F3", GREY = "808080";
  const TYPE_SHADE = { "Multiple choice": "DEEAF6", "True/False": "E2EFDA", "Fill in the blank": "FCE4D6", "Open-ended": "EDE7F6" };
  const CM = 567; // twips per cm

  const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

  function run(text, { size = 10, bold = false, color = null, italic = false } = {}) {
    const pr = [`<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/>`];
    if (bold) pr.push("<w:b/>");
    if (italic) pr.push("<w:i/>");
    if (color) pr.push(`<w:color w:val="${color}"/>`);
    pr.push(`<w:sz w:val="${Math.round(size * 2)}"/><w:szCs w:val="${Math.round(size * 2)}"/>`);
    return `<w:r><w:rPr>${pr.join("")}</w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
  }
  function para(runs, { align = null, before = 0, after = 0, keepNext = false } = {}) {
    const pr = [];
    if (keepNext) pr.push("<w:keepNext/>");
    pr.push(`<w:spacing w:before="${Math.round(before * 20)}" w:after="${Math.round(after * 20)}"/>`);
    if (align) pr.push(`<w:jc w:val="${align}"/>`);
    return `<w:p><w:pPr>${pr.join("")}</w:pPr>${[].concat(runs).join("")}</w:p>`;
  }
  function cell(widthCm, paras, { fill = null, borders = null } = {}) {
    const pr = [`<w:tcW w:w="${Math.round(widthCm * CM)}" w:type="dxa"/>`];
    if (borders) pr.push(borders);
    if (fill) pr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`);
    pr.push(`<w:vAlign w:val="center"/>`);
    return `<w:tc><w:tcPr>${pr.join("")}</w:tcPr>${[].concat(paras).join("") || para([])}</w:tc>`;
  }
  function row(cells, { heightCm = null, header = false, cantSplit = false } = {}) {
    const pr = [];
    if (cantSplit) pr.push(`<w:cantSplit/>`);
    if (heightCm) pr.push(`<w:trHeight w:val="${Math.round(heightCm * CM)}"/>`);
    if (header) pr.push(`<w:tblHeader/>`);
    return `<w:tr>${pr.length ? `<w:trPr>${pr.join("")}</w:trPr>` : ""}${cells.join("")}</w:tr>`;
  }
  const GRID_BORDERS = ["top", "left", "bottom", "right", "insideH", "insideV"]
    .map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("");
  const NO_BORDERS = ["top", "left", "bottom", "right", "insideH", "insideV"].map((e) => `<w:${e} w:val="nil"/>`).join("");
  function table(widths, rows, { borders = true } = {}) {
    const total = widths.reduce((a, b) => a + b, 0);
    return `<w:tbl><w:tblPr><w:tblW w:w="${Math.round(total * CM)}" w:type="dxa"/><w:jc w:val="center"/>` +
      `<w:tblBorders>${borders ? GRID_BORDERS : NO_BORDERS}</w:tblBorders><w:tblLayout w:type="fixed"/>` +
      `<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
      `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${Math.round(w * CM)}"/>`).join("")}</w:tblGrid>${rows.join("")}</w:tbl>`;
  }
  function headerRow(widths, labels) {
    return row(labels.map((l, i) => cell(widths[i], para(run(l, { size: 9.5, bold: true, color: "FFFFFF" }), { align: "center" }), { fill: NAVY })), { header: true });
  }

  function answerText(sec, st) {
    if (sec.name === "Multiple choice") return LETTERS.slice(0, st.options).split("").map((c) => `○ ${c}`).join("     ");
    if (sec.name === "True/False") return "○ True          ○ False";
    if (sec.name === "Fill in the blank") return "_".repeat(34);
    return st.openPlace === "Exam booklet" ? "Answer in the exam booklet" : "";
  }

  function body(st, letter, code) {
    const out = [];
    // Header block: title left, version box right
    const bits = st.infoBits(true);
    const left = cell(12.5, [
      para(run(st.course, { size: 13, bold: true, color: NAVY })),
      para(run(`${st.exam} — Score sheet`, { size: 12, bold: true })),
      para(run(bits.join("   ·   "), { size: 9, color: "595959" })),
    ]);
    const box = ["top", "left", "bottom", "right"].map((e) => `<w:${e} w:val="single" w:sz="12" w:space="0" w:color="${NAVY}"/>`).join("");
    const vparas = [
      para(run("VERSION", { size: 9, bold: true, color: NAVY }), { align: "center" }),
      para(run(letter, { size: letter.length <= 3 ? 36 : 22, bold: true, color: NAVY }), { align: "center" }),
    ];
    if (code) vparas.push(para(run(`Code ${code}`, { size: 10, bold: true, color: NAVY }), { align: "center" }));
    const right = cell(4.5, vparas, { fill: SOFT, borders: `<w:tcBorders>${box}</w:tcBorders>` });
    out.push(table([12.5, 4.5], [row([left, right])], { borders: false }));
    out.push(para([]));
    out.push(para([run("Name: ", { size: 10.5, bold: true }), run("_".repeat(40) + "   ", { size: 10.5 }),
      run("Student ID: ", { size: 10.5, bold: true }), run("_".repeat(16), { size: 10.5 })], { after: 8 }));

    // Section summary
    const active = st.active;
    const sw = [5.0, 3.2, 2.6, 2.6, 3.6];
    const C = (i, text, o = {}, fill = null) => cell(sw[i], para(run(text, o), { align: i ? "center" : null }), { fill });
    const srows = [headerRow(sw, ["Section", "Questions", "Points each", "Max points", "Score"])];
    for (const s of active) {
      srows.push(row([C(0, s.name, { bold: true }, TYPE_SHADE[s.name] || "FFFFFF"), C(1, `${s.n}  (${st.qrange(s)})`, { size: 9.5 }),
        C(2, s.pointsEach), C(3, fmt(s.maxPoints)), C(4, "")], { heightCm: 0.6 }));
    }
    srows.push(row([C(0, "Total", { bold: true }, SOFT), C(1, String(st.totalQ), { bold: true }, SOFT), C(2, "", {}, SOFT),
      C(3, fmt(st.totalPoints), { bold: true }, SOFT), C(4, "", {}, SOFT)], { heightCm: 0.8 }));
    srows.push(row([C(0, `Grade (out of ${fmt(st.maxGrade)})`, { bold: true }, SOFT), C(1, "", {}, SOFT), C(2, "", {}, SOFT),
      C(3, "", {}, SOFT), C(4, "", {}, SOFT)], { heightCm: 0.8 }));
    out.push(table(sw, srows));
    out.push(para(run("For the grader. Leave the Score column empty.", { size: 8, color: GREY }), { after: 6 }));

    // One item table per section
    const iw = [1.4, 11.6, 2.0, 2.0];
    for (const s of active) {
      out.push(para(run(`${s.name}  ·  ${st.qrange(s)}`, { size: 11, bold: true, color: NAVY }), { before: 10, after: 3, keepNext: true }));
      const openLines = s.name === "Open-ended" && st.openPlace !== "Exam booklet";
      const text = answerText(s, st);
      const rows = [headerRow(iw, ["Q", "Answer", "Points", "Score"])];
      for (let k = 0; k < s.n; k++) {
        let ans;
        if (openLines) {
          ans = [para(run(" "))];
          for (let i = 0; i < st.openLines; i++) ans.push(para(run("_".repeat(54), { color: "A6A6A6" }), { before: 9 }));
          ans.push(para([]));
        } else {
          ans = para(run(text, { size: ["Multiple choice", "True/False"].includes(s.name) ? 11 : 10, italic: s.name === "Open-ended" }));
        }
        rows.push(row([
          cell(iw[0], para(run(st.qlabel(s.first + k), { bold: true }), { align: "center" })),
          cell(iw[1], ans),
          cell(iw[2], para(run(fmt(s.pts(k))), { align: "center" })),
          cell(iw[3], para([])),
        ], { heightCm: 0.75, cantSplit: true }));
      }
      out.push(table(iw, rows));
    }
    return out.join("");
  }

  const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`;
  const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
  const DOC_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>`;
  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>`;
  const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;

  function footerText(st, letter, code) {
    return `${st.exam} · Version ${letter}` + (code ? ` · Code ${code}` : "");
  }

  /** Returns {name, data: Uint8Array}. */
  async function buildDocx(st, letter, code = "") {
    const sect = `<w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11906" w:h="16838"/>` +
      `<w:pgMar w:top="907" w:right="1134" w:bottom="907" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>`;
    const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document ${W}><w:body>${body(st, letter, code)}${sect}</w:body></w:document>`;
    const footer = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr ${W}>${para(run(footerText(st, letter, code), { size: 8, color: GREY }), { align: "center" })}</w:ftr>`;
    const zip = new (SS.JSZip())();
    zip.file("[Content_Types].xml", CONTENT_TYPES);
    zip.file("_rels/.rels", RELS);
    zip.file("word/_rels/document.xml.rels", DOC_RELS);
    zip.file("word/document.xml", doc);
    zip.file("word/styles.xml", STYLES);
    zip.file("word/footer1.xml", footer);
    const data = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    return { name: `score-sheet-${st.safeExam}-${safeName(letter, "v")}.docx`, data };
  }

  SS.docx = { buildDocx, footerText };
})(globalThis.SS = globalThis.SS || {});
