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
  function para(runs, { align = null, before = 0, after = 0, keepNext = false, lineCm = 0 } = {}) {
    const pr = [];
    if (keepNext) pr.push("<w:keepNext/>");
    const line = lineCm ? ` w:line="${Math.round(lineCm * CM)}" w:lineRule="exact"` : "";
    pr.push(`<w:spacing w:before="${Math.round(before * 20)}" w:after="${Math.round(after * 20)}"${line}/>`);
    if (align) pr.push(`<w:jc w:val="${align}"/>`);
    return `<w:p><w:pPr>${pr.join("")}</w:pPr>${[].concat(runs).join("")}</w:p>`;
  }
  function cell(widthCm, paras, { fill = null, borders = null, valign = "center" } = {}) {
    const pr = [`<w:tcW w:w="${Math.round(widthCm * CM)}" w:type="dxa"/>`];
    if (borders) pr.push(borders);
    if (fill) pr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`);
    pr.push(`<w:vAlign w:val="${valign}"/>`);
    return `<w:tc><w:tcPr>${pr.join("")}</w:tcPr>${[].concat(paras).join("") || para([])}</w:tc>`;
  }
  function row(cells, { heightCm = null, header = false, cantSplit = false, exact = false } = {}) {
    const pr = [];
    if (cantSplit) pr.push(`<w:cantSplit/>`);
    if (heightCm) pr.push(`<w:trHeight w:val="${Math.round(heightCm * CM)}"${exact ? ` w:hRule="exact"` : ""}/>`);
    if (header) pr.push(`<w:tblHeader/>`);
    return `<w:tr>${pr.length ? `<w:trPr>${pr.join("")}</w:trPr>` : ""}${cells.join("")}</w:tr>`;
  }
  const GRID_BORDERS = ["top", "left", "bottom", "right", "insideH", "insideV"]
    .map((e) => `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("");
  const NO_BORDERS = ["top", "left", "bottom", "right", "insideH", "insideV"].map((e) => `<w:${e} w:val="nil"/>`).join("");
  function table(widths, rows, { borders = true, mar = 108 } = {}) {
    const total = widths.reduce((a, b) => a + b, 0);
    return `<w:tbl><w:tblPr><w:tblW w:w="${Math.round(total * CM)}" w:type="dxa"/><w:jc w:val="center"/>` +
      `<w:tblBorders>${borders ? GRID_BORDERS : NO_BORDERS}</w:tblBorders><w:tblLayout w:type="fixed"/>` +
      `<w:tblCellMar><w:left w:w="${mar}" w:type="dxa"/><w:right w:w="${mar}" w:type="dxa"/></w:tblCellMar></w:tblPr>` +
      `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${Math.round(w * CM)}"/>`).join("")}</w:tblGrid>${rows.join("")}</w:tbl>`;
  }
  function headerRow(widths, labels) {
    return row(labels.map((l, i) => cell(widths[i], para(run(l, { size: 9.5, bold: true, color: "FFFFFF" }), { align: "center" }), { fill: NAVY })), { header: true });
  }

  // Item tables: two blocks of [Q, Answer, Pts, Score] side by side, with a narrow gap column.
  const HALF = [1.3, 4.5, 1.0, 1.4], GAP = 0.6;
  const IW2 = [...HALF, GAP, ...HALF];
  const IW1 = [1.2, 12.4, 1.6, 1.8];
  const ROW_H = 0.6;
  const edges = (list, v) => list.map((e) => v === "nil" ? `<w:${e} w:val="nil"/>` : `<w:${e} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("");
  const GAP_BORDERS = `<w:tcBorders>${edges(["top", "bottom"], "nil")}</w:tcBorders>`;
  const EMPTY_BORDERS = `<w:tcBorders>${edges(["left", "bottom", "right"], "nil")}</w:tcBorders>`;
  const twoCols = (s, st) => s.name === "True/False" || s.name === "Fill in the blank" ||
    (s.name === "Multiple choice" && st.options <= 5) || (s.name === "Open-ended" && st.openPlace === "Exam booklet");

  function answerText(sec, st, narrow) {
    if (sec.name === "Multiple choice") return LETTERS.slice(0, st.options).split("").map((c) => `○ ${c}`).join(narrow ? "   " : "     ");
    if (sec.name === "True/False") return "○ True       ○ False";
    if (sec.name === "Fill in the blank") return "_".repeat(narrow ? 18 : 34);
    return "";
  }
  const sectionTitle = (s, st) => `${s.name}  ·  ${st.qrange(s)}` +
    (s.name === "Open-ended" && st.openPlace === "Exam booklet" ? "  ·  answer in the exam booklet" : "");

  function itemCells(widths, s, st, k, text) {
    const size = ["Multiple choice", "True/False"].includes(s.name) ? 10 : 9.5;
    return [
      cell(widths[0], para(run(st.qlabel(s.first + k), { bold: true, size: 9.5 }), { align: "center" })),
      cell(widths[1], para(text ? run(text, { size }) : [])),
      cell(widths[2], para(run(fmt(s.pts(k)), { size: 9.5 }), { align: "center" })),
      cell(widths[3], para([])),
    ];
  }

  // Logo: 3.6 cm wide, inline picture (rId3 -> word/media/logo.png)
  const LOGO_W = 3.4, EMU = 360000;
  function logoRun() {
    const L = SS.logo;
    return L ? pictureRun("rId3", 1, "logo.png", L.alt, LOGO_W, LOGO_W * L.h / L.w) : "";
  }
  /** Inline picture of w x h cm (rel: its relationship id in document.xml.rels). */
  function pictureRun(rel, id, file, alt, w, h) {
    const cx = Math.round(w * EMU), cy = Math.round(h * EMU);
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/>` +
      `<wp:docPr id="${id}" name="${file}" descr="${esc(alt)}"/>` +
      `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="${file}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rel}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
      `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  }

  // Student ID grid (SS.pdf.idGeom, the same as in the PDF): black corner squares for the scan reader,
  // a box per digit to write it, then one bubble column (0-9) per digit. Exact row heights keep the geometry.
  const ID_W = 4.3;
  function idGrid(n) {
    const g = SS.pdf.idGeom(n), MS = g.MS / 10, DW = g.DW / 10;
    const box = `<w:tcBorders>${edges(["top", "left", "bottom", "right"], "single")}</w:tcBorders>`;
    const digits = (f) => Array.from({ length: n }, f);
    const empty = (w, o) => cell(w, para([], { lineCm: 0.1 }), o);
    const markRow = () => row([empty(MS, { fill: "000000" }), ...digits(() => empty(DW)), empty(MS, { fill: "000000" })], { heightCm: MS, exact: true });
    const rows = [markRow(), row([empty(MS), ...digits(() => empty(DW, { borders: box })), empty(MS)], { heightCm: g.BOX / 10, exact: true })];
    for (let d = 0; d < 10; d++) {
      rows.push(row([cell(MS, para(run(String(d), { size: 7.5, color: GREY }), { align: "center", lineCm: g.RH / 10 })),
        ...digits(() => cell(DW, para(run("○", { size: 12 }), { align: "center", lineCm: g.RH / 10 }))), empty(MS)],
      { heightCm: g.RH / 10, exact: true }));
    }
    rows.push(markRow());
    return table([MS, ...digits(() => DW), MS], rows, { borders: false, mar: 0 });
  }

  const QR_CM = 1.6;
  /** The QR code as a GIF (base64), 2 modules of white margin. */
  function qrGif(text) {
    const q = SS.qrcode()(0, "M");
    q.addData(text, "Byte");
    q.make();
    return q.createDataURL(8, 16).split(",")[1];
  }

  function body(st, letter, code, idDigits = 8) {
    const out = [];
    // Header block: logo, title, version box
    const bits = st.infoBits(true);
    const logo = cell(4.0, para(logoRun()));
    const left = cell(8.2, [
      para(run(st.course, { size: 11, bold: true, color: NAVY })),
      para(run(`${st.exam} — Score sheet`, { size: 11, bold: true })),
      para(run(bits.join("  ·  "), { size: 8.5, color: "595959" })),
    ]);
    const edge = (list) => `<w:tcBorders>${list.map((e) => `<w:${e} w:val="single" w:sz="12" w:space="0" w:color="${NAVY}"/>`).join("")}</w:tcBorders>`;
    const vparas = [
      para(run("VERSION", { size: 8, bold: true, color: NAVY }), { align: "center" }),
      para(run(letter, { size: letter.length <= 3 ? 26 : 18, bold: true, color: NAVY }), { align: "center" }),
    ];
    if (code) vparas.push(para(run(`Code ${code}`, { size: 9, bold: true, color: NAVY }), { align: "center" }));
    // Version box: QR code (for the scan reader) on the left, version and code on the right
    const qr = cell(2.0, para(pictureRun("rId4", 2, "qr.gif", "QR code for the scan reader", QR_CM, QR_CM), { align: "center" }),
      { fill: SOFT, borders: edge(["top", "left", "bottom"]) });
    const right = cell(2.8, vparas, { fill: SOFT, borders: edge(["top", "bottom", "right"]) });
    out.push(table([4.0, 8.2, 2.0, 2.8], [row([logo, left, qr, right])], { borders: false }));
    out.push(para([], { after: 4 }));

    // Exam form: label + value on a line (blank values are written by hand)
    const line = `<w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="808080"/></w:tcBorders>`;
    for (const { w, pairs } of st.formRows()) {
      out.push(table(w, [row(pairs.flatMap(([lab, val], i) => [
        cell(w[2 * i], para(run(lab, { size: 9, bold: true, color: NAVY })), { valign: "bottom" }),
        cell(w[2 * i + 1], para(run(val, { size: 9 })), { valign: "bottom", borders: line }),
      ]), { heightCm: 0.6 })], { borders: false }));
    }
    out.push(para([], { after: 4 }));

    // Section summary
    const active = st.active;
    const sw = [3.4, 2.8, 1.9, 1.9, 2.4];
    // Taller rows (up to 1.5x) so the summary column is about as tall as the Student ID grid
    const f = Math.min(1.5, Math.max(1, 3.8 / (active.length * 0.5 + 1.3)));
    const C = (i, text, o = {}, fill = null) => cell(sw[i], para(run(text, { size: 9.5, ...o }), { align: i ? "center" : null }), { fill });
    const srows = [headerRow(sw, ["Section", "Questions", "Pts each", "Max pts", "Score"])];
    for (const s of active) {
      srows.push(row([C(0, s.name, { bold: true }, TYPE_SHADE[s.name] || "FFFFFF"), C(1, `${s.n}  (${st.qrange(s)})`, { size: 9 }),
        C(2, s.pointsEach), C(3, fmt(s.maxPoints)), C(4, "")], { heightCm: 0.5 * f }));
    }
    srows.push(row([C(0, "Total", { bold: true }, SOFT), C(1, String(st.totalQ), { bold: true }, SOFT), C(2, "", {}, SOFT),
      C(3, fmt(st.totalPoints), { bold: true }, SOFT), C(4, "", {}, SOFT)], { heightCm: 0.65 * f }));
    srows.push(row([C(0, `Grade (out of ${fmt(st.maxGrade)})`, { bold: true }, SOFT), C(1, "", {}, SOFT), C(2, "", {}, SOFT),
      C(3, "", {}, SOFT), C(4, "", {}, SOFT)], { heightCm: 0.65 * f }));
    // Summary (left) and Student ID grid (right), side by side in a borderless outer table
    const name = para([run("Name: ", { size: 10, bold: true }), run("_".repeat(56), { size: 10 })], { before: 2, after: 6 });
    const sumCell = cell(12.4, [name, table(sw, srows), para(run("For the grader. Leave the Score column empty.", { size: 7.5, color: GREY }))], { valign: "top" });
    const idCell = cell(ID_W, [para(run("Student ID", { size: 9, bold: true, color: NAVY }), { align: "center", after: 2 }), idGrid(idDigits),
      para(run("Fill one bubble per column.", { size: 7, color: GREY }), { align: "center", before: 2 })], { valign: "top" });
    out.push(table([12.4, 0.3, ID_W], [row([sumCell, cell(0.3, para([])), idCell])], { borders: false, mar: 0 }));

    // One item table per section
    for (const s of active) {
      out.push(para(run(sectionTitle(s, st), { size: 10, bold: true, color: NAVY }), { before: 7, after: 2, keepNext: true }));
      const rows = [];
      if (twoCols(s, st)) {
        const text = answerText(s, st, true), m = Math.ceil(s.n / 2);
        const labels = ["Q", "Answer", "Pts", "Score"];
        const hdr = labels.map((l, i) => cell(HALF[i], para(run(l, { size: 9, bold: true, color: "FFFFFF" }), { align: "center" }), { fill: NAVY }));
        rows.push(row([...hdr, cell(GAP, para([]), { borders: GAP_BORDERS }), ...hdr], { header: true }));
        for (let k = 0; k < m; k++) {
          const right = k + m < s.n ? itemCells(HALF, s, st, k + m, text)
            : HALF.map((w) => cell(w, para([]), { borders: EMPTY_BORDERS }));
          rows.push(row([...itemCells(HALF, s, st, k, text), cell(GAP, para([]), { borders: GAP_BORDERS }), ...right],
            { heightCm: ROW_H, cantSplit: true }));
        }
        out.push(table(IW2, rows));
      } else {
        const openLines = s.name === "Open-ended";
        const text = answerText(s, st, false);
        rows.push(headerRow(IW1, ["Q", "Answer", "Points", "Score"]));
        for (let k = 0; k < s.n; k++) {
          const c = itemCells(IW1, s, st, k, text);
          if (openLines) {
            const ans = [para([])];
            for (let i = 0; i < st.openLines; i++) ans.push(para(run("_".repeat(58), { color: "A6A6A6" }), { before: 8 }));
            ans.push(para([]));
            c[1] = cell(IW1[1], ans);
          }
          rows.push(row(c, { heightCm: ROW_H, cantSplit: true }));
        }
        out.push(table(IW1, rows));
      }
    }
    return out.join("");
  }

  const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="gif" ContentType="image/gif"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`;
  const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
  const DOC_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/qr.gif"/></Relationships>`;
  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>`;
  const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"`;

  function footerText(st, letter, code) {
    return `${st.exam} · Version ${letter}` + (code ? ` · Code ${code}` : "");
  }

  /** Returns {name, data: Uint8Array}. */
  async function buildDocx(st, letter, code = "", idDigits = 8) {
    const sect = `<w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11906" w:h="16838"/>` +
      `<w:pgMar w:top="907" w:right="1134" w:bottom="907" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>`;
    const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document ${W}><w:body>${body(st, letter, code, idDigits)}${sect}</w:body></w:document>`;
    const footer = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr ${W}>${para(run(footerText(st, letter, code), { size: 8, color: GREY }), { align: "center" })}</w:ftr>`;
    const zip = new (SS.JSZip())();
    zip.file("[Content_Types].xml", CONTENT_TYPES);
    zip.file("_rels/.rels", RELS);
    zip.file("word/_rels/document.xml.rels", DOC_RELS);
    zip.file("word/document.xml", doc);
    zip.file("word/styles.xml", STYLES);
    zip.file("word/footer1.xml", footer);
    if (SS.logo) zip.file("word/media/logo.png", SS.logo.png, { base64: true });
    zip.file("word/media/qr.gif", qrGif(SS.pdf.sheetPayload(letter, code, idDigits)), { base64: true });
    const data = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    return { name: `score-sheet-${st.safeExam}-${safeName(letter, "v")}.docx`, data };
  }

  SS.docx = { buildDocx, footerText };
})(globalThis.SS = globalThis.SS || {});
