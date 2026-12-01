/* PDFs with jsPDF (units: mm, origin top-left):
 *   - score sheets of every version (layout of scripts/pdf_sheets.py)
 *   - scan (OMR) sheets (geometry of scripts/omr_sheets.py, so scripts/read_scans.py reads them too)
 */
(function (SS) {
  "use strict";
  const { fmt, LETTERS } = SS.setup;
  const PT = 25.4 / 72; // mm per point
  const NAVY = "#1F3864", SOFT = "#D9E2F3", GRID = "#404040", GREY = "#808080";
  const TYPE_SHADE = { "Multiple choice": "#DEEAF6", "True/False": "#E2EFDA", "Fill in the blank": "#FCE4D6", "Open-ended": "#EDE7F6" };
  const PAD = 6 * PT; // reportlab cell padding (left/right)

  function newDoc(title, author) {
    const doc = new (SS.jsPDF())({ unit: "mm", format: "a4", compress: true });
    doc.setProperties({ title, author: author || "" });
    return doc;
  }
  function font(doc, size, style = "normal", color = "#000000") {
    doc.setFont("helvetica", style);
    doc.setFontSize(size);
    doc.setTextColor(color);
  }
  /** Baseline that centres a line of text of `size` pt in a box [top, top+h]. */
  const mid = (top, h, size) => top + h / 2 + size * PT * 0.35;

  // ---------------- score sheets ----------------

  /** Student ID grid of the score sheets (mm, from its top-left corner), the same in Word and PDF:
   *  black 3.5 mm squares in the corners (for the scan reader), a box per digit, bubbles 0-9 per digit. */
  function idGeom(n) {
    const MS = 3.5, BOX = 5.5, RH = 4.2, DW = Math.min(4.5, 36 / n);
    const W = 2 * MS + n * DW, H = 2 * MS + BOX + 10 * RH;
    return { n, MS, BOX, RH, DW, W, H, R: Math.min(1.5, DW / 2 - 0.4),
      marks: [[MS / 2, MS / 2], [W - MS / 2, MS / 2], [W - MS / 2, H - MS / 2], [MS / 2, H - MS / 2]],
      bubble: (j, d) => [MS + j * DW + DW / 2, MS + BOX + d * RH + RH / 2] };
  }
  /** QR text of a score sheet: "SS2;version;code;idDigits". */
  const sheetPayload = (v, code, idDigits) => `SS2;${v};${code || ""};${idDigits}`;


  function scoreSheetsPdf(st, idDigits = 8) {
    const versions = st.versionList();
    const doc = newDoc(`${st.exam} — Score sheets`, st.course);
    const BOTTOM = 297 - 16, X0 = 20, W = 170;
    let y = 16, tag = "";

    const footer = () => {
      font(doc, 8, "normal", GREY);
      doc.text(tag, 105, 287, { align: "center" });
    };
    const newPage = () => { doc.addPage(); y = 16; footer(); };

    function gridTable(x, top, widths, heights) {
      doc.setDrawColor(GRID);
      doc.setLineWidth(0.5 * PT);
      const w = widths.reduce((a, b) => a + b, 0), h = heights.reduce((a, b) => a + b, 0);
      let yy = top;
      for (const hh of [0, ...heights]) { yy += hh; doc.line(x, yy, x + w, yy); }
      let xx = x;
      for (const ww of [0, ...widths]) { xx += ww; doc.line(xx, top, xx, top + h); }
    }
    function headRow(x, top, widths, labels, h, size = 9.5) {
      doc.setFillColor(NAVY);
      doc.rect(x, top, widths.reduce((a, b) => a + b, 0), h, "F");
      font(doc, size, "bold", "#FFFFFF");
      let xx = x;
      labels.forEach((l, i) => { doc.text(l, xx + widths[i] / 2, mid(top, h, size), { align: "center" }); xx += widths[i]; });
    }
    function bubbles(x, cy, labels, gap, r = 1.5, size = 10) {
      doc.setDrawColor("#000000");
      doc.setLineWidth(0.8 * PT);
      font(doc, size);
      labels.forEach((lab, i) => {
        const bx = x + i * gap + r + 1 * PT;
        doc.circle(bx, cy, r, "S");
        doc.text(lab, bx + r + 3.5 * PT, cy + size * 0.34 * PT);
      });
    }
    /** One question row: label, answer, points (score cell left empty). */
    function itemRow(x, y, widths, s, k, rowH, narrow, openLines) {
      font(doc, 9.5, "bold"); doc.text(st.qlabel(s.first + k), x + widths[0] / 2, mid(y, rowH, 9.5), { align: "center" });
      font(doc, 9.5); doc.text(fmt(s.pts(k)), x + widths[0] + widths[1] + widths[2] / 2, mid(y, rowH, 9.5), { align: "center" });
      const ax = x + widths[0] + PAD, cy = y + rowH / 2;
      if (s.name === "Multiple choice") bubbles(ax, cy, LETTERS.slice(0, st.options).split(""), narrow ? 8.5 : 12.5);
      else if (s.name === "True/False") bubbles(ax, cy, ["True", "False"], 18);
      else if (s.name === "Fill in the blank") { font(doc, 9.5); doc.text("_".repeat(narrow ? 20 : 46), ax, mid(y, rowH, 9.5)); }
      else if (openLines) {
        font(doc, 10, "normal", "#A6A6A6");
        for (let i = 0; i < st.openLines; i++) doc.text("_".repeat(56), ax, y + (3 + 4 + 21 * (i + 1) - 4) * PT);
      }
    }

    /** Student ID grid (mm): title, then the grid of idGeom (corner marks, a box per digit, bubbles 0-9). Returns its bottom y. */
    function idGrid(x, top, w, n) {
      const g = idGeom(n), gx = x + (w - g.W) / 2, gy = top + 4.6;
      font(doc, 9, "bold", NAVY); doc.text("Student ID", x + w / 2, top + 3.4, { align: "center" });
      doc.setFillColor("#000000");
      for (const [mx, my] of g.marks) doc.rect(gx + mx - g.MS / 2, gy + my - g.MS / 2, g.MS, g.MS, "F");
      doc.setDrawColor("#000000"); doc.setLineWidth(0.5 * PT);
      for (let j = 0; j < n; j++) doc.rect(gx + g.MS + j * g.DW, gy + g.MS, g.DW, g.BOX, "S");
      for (let d = 0; d < 10; d++) {
        const [, cy] = g.bubble(0, d);
        font(doc, 7.5, "normal", GREY); doc.text(String(d), gx + g.MS / 2, gy + cy + 7.5 * 0.34 * PT, { align: "center" });
        doc.setLineWidth(0.6 * PT);
        for (let j = 0; j < n; j++) { const [bx] = g.bubble(j, d); doc.circle(gx + bx, gy + cy, g.R, "S"); }
      }
      const end = gy + g.H;
      font(doc, 7, "normal", GREY); doc.text("Fill one bubble per column.", x + w / 2, end + 2.8, { align: "center" });
      return end + 3.6;
    }

    function version(letter, code) {
      // Title block + version box
      const H = 20;
      const bits = st.infoBits(true);
      const L = SS.logo, LW = 36;
      if (L) doc.addImage("data:image/png;base64," + L.png, "PNG", X0 + PAD, y + (H - LW * L.h / L.w) / 2, LW, LW * L.h / L.w, "logo");
      const TX = X0 + 40 + PAD, bx = X0 + 122, bw = 48, tw = bx - TX - 2;
      const fit = (t, size, style) => { font(doc, size, style); while (size > 6 && doc.getTextWidth(t) > tw) font(doc, size -= 0.25, style); };
      let b = y + (H - 34.2 * PT) / 2;
      fit(st.course, 11, "bold"); doc.setTextColor(NAVY); doc.text(st.course, TX, b + 11 * PT * 0.9);
      b += 13.2 * PT;
      fit(`${st.exam} — Score sheet`, 11, "bold"); doc.text(`${st.exam} — Score sheet`, TX, b + 11 * PT * 0.9);
      b += 13.2 * PT;
      fit(bits.join("   ·   "), 8.5, "normal"); doc.setTextColor("#595959"); doc.text(bits.join("   ·   "), TX, b + 8.5 * PT * 0.9);
      // Version box: QR code (for the scan reader) on the left, version and code on the right
      doc.setFillColor(SOFT); doc.setDrawColor(NAVY); doc.setLineWidth(1.5 * PT);
      doc.rect(bx, y, bw, H, "FD");
      qr(doc, sheetPayload(letter, code, idDigits), bx + 2, y + 2, H - 4);
      const cx = bx + H - 2 + (bw - H + 2) / 2;
      const big = letter.length <= 3 ? 26 : 18;
      const total = (9.6 + big * 1.1 + (code ? 10.8 : 0)) * PT;
      let vb = y + (H - total) / 2;
      font(doc, 8, "bold", NAVY); doc.text("VERSION", cx, vb + 9.6 * PT * 0.8, { align: "center" });
      vb += 9.6 * PT;
      font(doc, big, "bold", NAVY); doc.text(letter, cx, vb + big * 1.1 * PT * 0.82, { align: "center" });
      vb += big * 1.1 * PT;
      if (code) { font(doc, 9, "bold", NAVY); doc.text(`Code ${code}`, cx, vb + 10.8 * PT * 0.8, { align: "center" }); }
      y += H + 3.5;

      // Exam form: label + value on a line (blank values are written by hand)
      const FH = 6;
      for (const { w, pairs } of st.formRows()) {
        let fx = X0;
        pairs.forEach(([lab, val], i) => {
          const lw = w[2 * i] * 10, vw = w[2 * i + 1] * 10;
          font(doc, 9, "bold", NAVY); doc.text(lab, fx + PAD, y + FH - 1.6);
          let size = 9;   // shrink a long value so it stays on its line
          font(doc, size, "normal");
          while (size > 6 && doc.getTextWidth(val) > vw - 2 * PAD) { size -= 0.5; font(doc, size, "normal"); }
          doc.text(val, fx + lw + PAD, y + FH - 1.6);
          doc.setDrawColor(GREY); doc.setLineWidth(0.5 * PT); doc.line(fx + lw, y + FH, fx + lw + vw, y + FH);
          fx += lw + vw;
        });
        y += FH;
      }
      y += 3;

      // Left: name line, section summary. Right: Student ID grid from the name line down.
      const SW = 124, gTop = y;
      const gEnd = idGrid(X0 + SW + 3, gTop, W - SW - 3, idDigits);
      let x = X0;
      const seg = (t, style) => { font(doc, 10, style); doc.text(t, x, y + 3.5); x += doc.getTextWidth(t); };
      seg("Name: ", "bold"); seg("_".repeat(56), "normal");
      y += 10 * 1.2 * PT + 2.5;

      // Section summary
      const active = st.active;
      const sw = [34, 28, 19, 19, 24];
      // Taller rows (up to 1.5x) when the grid is taller than the summary, so no space is left empty
      const base = active.length * 5 + 13, f = Math.min(1.5, Math.max(1, (gEnd - y - 16 * PT - 4.2) / base));
      const heights = [16 * PT, ...active.map(() => 5 * f), 6.5 * f, 6.5 * f];
      const top = y;
      headRow(X0, top, sw, ["Section", "Questions", "Pts each", "Max pts", "Score"], heights[0], 9);
      let ry = top + heights[0];
      const rowsData = active.map((s) => [s.name, `${s.n}  (${st.qrange(s)})`, s.pointsEach, fmt(s.maxPoints), ""]);
      rowsData.push(["Total", String(st.totalQ), "", fmt(st.totalPoints), ""]);
      rowsData.push([`Grade (out of ${fmt(st.maxGrade)})`, "", "", "", ""]);
      rowsData.forEach((cells, i) => {
        const h = heights[i + 1];
        const isTotal = i >= active.length;
        if (isTotal) { doc.setFillColor(SOFT); doc.rect(X0, ry, SW, h, "F"); }
        else { doc.setFillColor(TYPE_SHADE[active[i].name] || "#FFFFFF"); doc.rect(X0, ry, sw[0], h, "F"); }
        let xx = X0;
        cells.forEach((t, j) => {
          font(doc, 9, j === 0 || isTotal ? "bold" : "normal");
          if (j === 0) doc.text(t, xx + PAD, mid(ry, h, 9));
          else doc.text(t, xx + sw[j] / 2, mid(ry, h, 9), { align: "center" });
          xx += sw[j];
        });
        ry += h;
      });
      gridTable(X0, top, sw, heights);
      font(doc, 7.5, "normal", GREY); doc.text("For the grader. Leave the Score column empty.", X0, ry + 3.6);
      y = Math.max(ry + 4.2, gEnd);

      // Item tables: two blocks side by side when the answer fits in half the width
      const IW1 = [12, 124, 16, 18], HALF = [13, 45, 10, 14], GAP = 6, X2 = X0 + 82 + GAP;
      const headH = 15 * PT, headingH = 10 * 1.2 * PT;
      for (const s of active) {
        const two = s.name === "True/False" || s.name === "Fill in the blank" ||
          (s.name === "Multiple choice" && st.options <= 5) || (s.name === "Open-ended" && st.openPlace === "Exam booklet");
        const openLines = s.name === "Open-ended" && !two;
        const rowH = openLines ? (16 + 21 * st.openLines) * PT : 6;
        const nRows = two ? Math.ceil(s.n / 2) : s.n;
        if (BOTTOM - y < 25) newPage();
        y += 2.5;
        const block = headingH + 1 + headH + rowH * nRows;
        if ((nRows <= 3 && y + block > BOTTOM) || y + headingH + 1 + headH + rowH > BOTTOM) newPage();
        let title = `${s.name}  ·  ${st.qrange(s)}`;
        if (s.name === "Open-ended" && two) title += "  ·  answer in the exam booklet";
        font(doc, 10, "bold", NAVY); doc.text(title, X0, y + 10 * PT * 0.85);
        y += headingH + 1;
        const labels = two ? ["Q", "Answer", "Pts", "Score"] : ["Q", "Answer", "Points", "Score"];
        let tTop, hL, hR;
        const head = () => {
          tTop = y; hL = [headH]; hR = [headH];
          if (two) { headRow(X0, y, HALF, labels, headH, 9); headRow(X2, y, HALF, labels, headH, 9); }
          else headRow(X0, y, IW1, labels, headH, 9);
          y += headH;
        };
        const grids = () => {
          if (two) { gridTable(X0, tTop, HALF, hL); if (hR.length > 1) gridTable(X2, tTop, HALF, hR); }
          else gridTable(X0, tTop, IW1, hL);
        };
        head();
        for (let k = 0; k < nRows; k++) {
          if (y + rowH > BOTTOM) { grids(); newPage(); head(); }
          if (two) {
            itemRow(X0, y, HALF, s, k, rowH, true, false);
            if (k + nRows < s.n) { itemRow(X2, y, HALF, s, k + nRows, rowH, true, false); hR.push(rowH); }
          } else itemRow(X0, y, IW1, s, k, rowH, false, openLines);
          hL.push(rowH);
          y += rowH;
        }
        grids();
      }
    }

    versions.forEach(([v, code], i) => {
      tag = SS.docx.footerText(st, v, code);
      if (i) newPage(); else footer();
      version(v, code);
    });
    return { name: `score-sheets-${st.safeExam}-all.pdf`, data: new Uint8Array(doc.output("arraybuffer")) };
  }

  // ---------------- scan (OMR) sheets ----------------

  const PAGE_H = 297, MARK = 7, R = 2.1;
  const MARKS = [[12, 12], [198, 12], [198, 285], [12, 285]];
  const QR_BOX = [158, 15, 26];
  const ID_X0 = 24, ID_DX = 6.2, ID_Y0 = 79, ID_DY = 5.4;
  const ANS_Y0 = 140, ANS_Y1 = 277, ANS_X0 = 18, ANS_X1 = 194, OPT_DX = 6.6, LABEL_W = 11;

  class Layout {
    constructor(version, code, idDigits, options, nMcq, nTf, labels) {
      Object.assign(this, { version, code, idDigits, options, nMcq, nTf, labels: labels || [] });
    }
    payload() { return ["SS1", this.version, this.code, this.idDigits, this.options, this.nMcq, this.nTf].join(";"); }
    get n() { return this.nMcq + this.nTf; }
    choices(q) { return q < this.nMcq ? LETTERS.slice(0, this.options).split("") : ["T", "F"]; }
    grid() {
      const colW = LABEL_W + this.options * OPT_DX + 5;
      const ncols = Math.max(1, Math.floor((ANS_X1 - ANS_X0) / colW));
      let rows = 0;
      for (const dy of [5.6, 5.2, 4.8]) {
        rows = Math.floor((ANS_Y1 - ANS_Y0) / dy);
        if (rows * ncols >= this.n) return { rows, dy, colW, ncols };
      }
      throw new Error(`${this.n} MCQ + T/F questions do not fit on one scan sheet (max ${rows * ncols} with ${this.options} options).`);
    }
    answerRows() {
      const { rows, dy, colW } = this.grid();
      const out = [];
      for (let q = 0; q < this.n; q++) {
        const col = Math.floor(q / rows), row = q % rows;
        const x0 = ANS_X0 + col * colW, y = ANS_Y0 + dy / 2 + row * dy;
        out.push({ q, x0, y, ch: this.choices(q).map((c, k) => [c, x0 + LABEL_W + R + k * OPT_DX, y]) });
      }
      return out;
    }
    label(q) { return (q < this.labels.length ? this.labels[q] : "") || String(q + 1); }
  }

  function layouts(st, idDigits) {
    const find = (name) => (st.sections.find((s) => s.name === name) || { n: 0 }).n;
    const nMcq = find("Multiple choice"), nTf = find("True/False");
    return st.versionList().map(([v, c]) => new Layout(v, c, idDigits, st.options, nMcq, nTf, st.labels.slice(0, nMcq + nTf)));
  }

  function omrBubbles(doc, items) {
    doc.setLineWidth(0.7 * PT);
    doc.setDrawColor("#000000");
    for (const [x, y, t] of items) {
      doc.circle(x, y, R, "S");
      font(doc, 6.5, "normal", "#B8B8B8");
      doc.text(t, x, y + 0.85, { align: "center" });
    }
  }

  function qr(doc, text, x, y, side) {
    const q = SS.qrcode()(0, "M");
    q.addData(text, "Byte");
    q.make();
    const n = q.getModuleCount(), m = side / (n + 4);
    doc.setFillColor("#FFFFFF"); doc.rect(x, y, side, side, "F");
    doc.setFillColor("#000000");
    for (let r = 0; r < n; r++) for (let c = 0; c < n; c++) if (q.isDark(r, c)) doc.rect(x + (c + 2) * m, y + (r + 2) * m, m + 0.01, m + 0.01, "F");
  }

  function omrPage(doc, st, lay) {
    doc.setFillColor("#000000");
    for (const [mx, my] of MARKS) doc.rect(mx - MARK / 2, my - MARK / 2, MARK, MARK, "F");
    font(doc, 13, "bold", NAVY); doc.text(st.course, 22, 20);
    font(doc, 12, "bold"); doc.text(`${st.exam} — Answer sheet (scanned)`, 22, 27);
    font(doc, 9, "normal", "#595959"); doc.text(st.infoBits(false).join("   ·   "), 22, 33);

    doc.setDrawColor(NAVY); doc.setFillColor(SOFT); doc.setLineWidth(1.2 * PT);
    doc.rect(118, 15, 36, 26, "FD");
    font(doc, 8, "bold", NAVY); doc.text("VERSION", 136, 20, { align: "center" });
    font(doc, lay.version.length <= 3 ? 24 : 15, "bold", NAVY); doc.text(lay.version, 136, 31, { align: "center" });
    if (lay.code) { font(doc, 9, "bold", NAVY); doc.text(`Code ${lay.code}`, 136, 37.5, { align: "center" }); }
    qr(doc, lay.payload(), QR_BOX[0], QR_BOX[1], QR_BOX[2]);

    font(doc, 10.5, "bold"); doc.text("Name:", 22, 52);
    font(doc, 10.5); doc.text("_".repeat(62), 35, 52);
    font(doc, 8.5, "normal", "#595959"); doc.text("Fill the bubbles completely with a dark pen or a soft pencil:", 22, 60);
    doc.setFillColor("#000000"); doc.circle(104, 59.3, R, "F");
    font(doc, 8.5, "normal", "#595959"); doc.text("Do not write anything else in the bubble area. Do not fold this sheet.", 108, 60);

    font(doc, 10, "bold", NAVY); doc.text("Student ID", 22, 68);
    font(doc, 7.5, "normal", "#595959"); doc.text("write it in the boxes, then fill one bubble per column", 44, 68);
    doc.setDrawColor("#000000"); doc.setLineWidth(0.6 * PT);
    for (let i = 0; i < lay.idDigits; i++) doc.rect(ID_X0 + i * ID_DX - 2.8, 70.4, 5.6, 5.6, "S");
    const idItems = [];
    for (let i = 0; i < lay.idDigits; i++) for (let d = 0; d < 10; d++) idItems.push([ID_X0 + i * ID_DX, ID_Y0 + d * ID_DY, String(d)]);
    omrBubbles(doc, idItems);

    const gx = ID_X0 + lay.idDigits * ID_DX + 10;
    if (gx < 150) {
      font(doc, 8, "normal", "#595959");
      doc.text("MCQ and True/False are marked by the scanner.", gx, 82);
      const others = st.sections.filter((s) => s.n && !["Multiple choice", "True/False"].includes(s.name));
      if (others.length) {
        doc.text("Other questions (" + others.map((s) => s.name.toLowerCase()).join(", ") + "):", gx, 87);
        doc.text("the grader types the points on the Grading tab.", gx, 92);
      }
    }

    const head = [];
    if (lay.nMcq) head.push(lay.nMcq > 1 ? `Multiple choice ${lay.label(0)}–${lay.label(lay.nMcq - 1)}` : `Multiple choice ${lay.label(0)}`);
    if (lay.nTf) {
      const a = lay.label(lay.nMcq), b = lay.label(lay.n - 1);
      head.push(lay.nTf > 1 ? `True/False ${a}–${b}` : `True/False ${a}`);
    }
    font(doc, 10, "bold", NAVY); doc.text("Answers   ·   " + head.join("   ·   "), 22, ANS_Y0 - 4);
    const rows = lay.answerRows();
    for (const { q, x0, y, ch } of rows) {
      font(doc, 8.5, "bold"); doc.text(lay.label(q), x0 + LABEL_W - 1.5, y + 1.1, { align: "right" });
      omrBubbles(doc, ch.map(([t, x, yy]) => [x, yy, t]));
    }
    if (lay.nMcq && lay.nTf) {
      const { x0, y } = rows[lay.nMcq];
      doc.setDrawColor(NAVY); doc.setLineWidth(0.8 * PT);
      doc.line(x0 + 1, y - 2.9, x0 + LABEL_W + lay.options * OPT_DX, y - 2.9);
    }
    font(doc, 7.5, "normal", "#595959");
    doc.text(`${st.exam} · Version ${lay.version}` + (lay.code ? ` · Code ${lay.code}` : "") + " · scan at 200–300 dpi, black and white or greyscale", 105, 291, { align: "center" });
  }

  function scanSheetsPdf(st, idDigits = 8) {
    const lays = layouts(st, idDigits);
    if (!lays.length || lays[0].n === 0) return null;
    lays[0].grid(); // fail early if it does not fit
    const doc = newDoc(`${st.exam} — Answer sheets (scanned)`, st.course);
    lays.forEach((lay, i) => { if (i) doc.addPage(); omrPage(doc, st, lay); });
    return { name: `scan-sheets-${st.safeExam}-all.pdf`, data: new Uint8Array(doc.output("arraybuffer")) };
  }

  SS.pdf = { scoreSheetsPdf, scanSheetsPdf, Layout, layouts, idGeom, sheetPayload, geometry: { PAGE_H, MARK, MARKS, R, QR_BOX, ID_X0, ID_DX, ID_Y0, ID_DY, ANS_Y0, ANS_Y1, ANS_X0, ANS_X1, OPT_DX, LABEL_W } };
})(globalThis.SS = globalThis.SS || {});
