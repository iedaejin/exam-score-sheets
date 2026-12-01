/* Browser side of reading scans: PDF/image pages -> grey images, check pictures, names.pdf.
   Port of pages(), check_image() and names_pdf() in read_scans.py. Needs a DOM (canvas). */
(function (SS) {
  "use strict";
  const DPI = 200;
  const R = 2.1; // bubble radius (mm), as omr_sheets.py

  function canvas(w, h) {
    const c = document.createElement("canvas");
    c.width = w; c.height = h;
    return c;
  }
  function toGrey(c) {
    const d = c.getContext("2d").getImageData(0, 0, c.width, c.height).data;
    return SS.omr.grey(d, c.width, c.height);
  }
  /** Grey image -> canvas (optionally scaled). */
  function greyCanvas(im, scale = 1) {
    const full = canvas(im.w, im.h), ctx = full.getContext("2d");
    const id = ctx.createImageData(im.w, im.h), px = id.data;
    for (let i = 0, j = 0; i < im.data.length; i++, j += 4) { px[j] = px[j + 1] = px[j + 2] = im.data[i]; px[j + 3] = 255; }
    ctx.putImageData(id, 0, 0);
    if (scale === 1) return full;
    const c = canvas(Math.round(im.w * scale), Math.round(im.h * scale)), cx = c.getContext("2d");
    cx.imageSmoothingQuality = "high";
    cx.drawImage(full, 0, 0, c.width, c.height);
    return c;
  }
  const blob = (c, type = "image/jpeg", q = 0.75) => new Promise((ok) => c.toBlob(ok, type, q));

  let pdfjs = null;
  function pdfLib() {
    if (!pdfjs) {
      pdfjs = globalThis.pdfjsLib;
      if (!pdfjs) throw new Error("pdf.js is not loaded.");
      // pdf.worker.min.js is loaded as a plain <script> (globalThis.pdfjsWorker): pdf.js then parses on the page,
      // which works from file://, in the extension and on any host.
    }
    return pdfjs;
  }

  /** Async generator over the pages of the chosen files: {label, im, ppm, n, of}. */
  async function* pages(files, onCount) {
    const jobs = [];
    for (const f of files) {
      if (/\.pdf$/i.test(f.name) || f.type === "application/pdf") {
        const doc = await pdfLib().getDocument({ data: new Uint8Array(await f.arrayBuffer()), isEvalSupported: false }).promise;
        jobs.push({ f, doc, n: doc.numPages });
      } else jobs.push({ f, doc: null, n: 1 });
    }
    const total = jobs.reduce((s, j) => s + j.n, 0);
    if (onCount) onCount(total);
    for (const j of jobs) {
      if (j.doc) {
        for (let i = 1; i <= j.n; i++) {
          const page = await j.doc.getPage(i);
          const vp = page.getViewport({ scale: DPI / 72 });
          const c = canvas(Math.round(vp.width), Math.round(vp.height)), ctx = c.getContext("2d");
          ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, c.width, c.height);
          await page.render({ canvasContext: ctx, viewport: vp }).promise;
          page.cleanup();
          const widthMm = (page.view[2] - page.view[0]) / 72 * 25.4;
          yield { label: `${j.f.name} p${i}`, im: toGrey(c), ppm: c.width / widthMm };
          c.width = c.height = 0;
        }
        j.doc.destroy();
      } else {
        let bmp;
        try { bmp = await createImageBitmap(j.f); } catch (e) { throw new Error(`Cannot read ${j.f.name} (use PDF, JPG or PNG).`); }
        const c = canvas(bmp.width, bmp.height);
        c.getContext("2d").drawImage(bmp, 0, 0);
        bmp.close && bmp.close();
        const im = toGrey(c);
        c.width = c.height = 0;
        yield { label: j.f.name, im, ppm: SS.omr.ppmOfImage(im.w, im.h) };
      }
    }
  }

  /** Page picture with what was read (green = read as marked, orange = check), half size, as a JPEG blob. */
  async function checkImage(sh) {
    const s = sh.idCircles ? 2 : 0.5, PX = SS.omr.PX * s;   // the score-sheet grid is small: show it larger
    const c = greyCanvas(sh.image, s), ctx = c.getContext("2d");
    ctx.lineWidth = 2;
    if (sh.idCircles) {   // score sheet: the straightened Student ID grid
      const k = c.width / sh.image.w * SS.omr.PX;
      for (const m of sh.idCircles) {
        if (m.box) {
          ctx.strokeStyle = "#ff8c00";
          ctx.strokeRect(m.box[0] * k, m.box[1] * k, (m.box[2] - m.box[0]) * k, (m.box[3] - m.box[1]) * k);
        } else {
          ctx.strokeStyle = "#00aa00";
          ctx.beginPath(); ctx.arc(m.x * k, m.y * k, m.r * k, 0, 2 * Math.PI); ctx.stroke();
        }
      }
    }
    if (sh.lay) {
      for (const { q, ch } of sh.lay.answerRows()) {
        const bad = sh.cellNotes.has(q), a = sh.answers[q] || "";
        for (const [opt, x, y] of ch) {
          if (!a.includes(opt) || a === "?") continue;
          ctx.strokeStyle = bad ? "#ff8c00" : "#00aa00";
          ctx.beginPath(); ctx.arc(x * PX, y * PX, (R + 0.8) * PX, 0, 2 * Math.PI); ctx.stroke();
        }
        if (bad && (!a || a === "?")) {
          const xs = ch.map((c2) => c2[1]), ys = ch.map((c2) => c2[2]);
          const x0 = (Math.min(...xs) - 3) * PX, y0 = (Math.min(...ys) - 2.8) * PX;
          ctx.strokeStyle = "#ff8c00";
          ctx.strokeRect(x0, y0, (Math.max(...xs) + 3) * PX - x0, (Math.max(...ys) + 2.8) * PX - y0);
        }
      }
    }
    const b = await blob(c);
    c.width = c.height = 0;
    return b;
  }

  /** names.pdf: one strip per exam-grid page (Grading row + picture of the name/ID row). */
  function namesPdf(sheets, placed) {
    const doc = new (SS.jsPDF())({ unit: "pt", format: [595, 842], compress: true });
    const perPage = 9, top = 50, gap = 84;
    sheets.forEach((sh, i) => {
      if (i % perPage === 0) {
        if (i) doc.addPage([595, 842]);
        doc.setFontSize(12);
        doc.text("Student IDs to type on the Grading tab (column B)", 40, 30);
      }
      const y = top + (i % perPage) * gap;
      doc.setFontSize(8.5);
      doc.text(`Grading row ${placed.get(sh) || ""}   ·   ${sh.source}   ·   code ${sh.lay ? sh.lay.code : "?"}`, 40, y + 10);
      const c = greyCanvas(sh.nameCrop);
      doc.addImage(c.toDataURL("image/png"), "PNG", 40, y + 14, 515, 515 * sh.nameCrop.h / sh.nameCrop.w);
      c.width = c.height = 0;
    });
    return new Uint8Array(doc.output("arraybuffer"));
  }

  SS.scanio = { pages, checkImage, namesPdf, DPI };
})(globalThis.SS = globalThis.SS || {});
