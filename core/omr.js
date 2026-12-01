/* Read scanned pages: port of scripts/read_scans.py and scripts/exam_grid.py (no OpenCV).
 *
 * Images are greyscale {data: Uint8Array, w, h} (0 = black, 255 = white).
 * Two kinds of page are recognised:
 *   - scan sheets from SS.pdf.scanSheetsPdf / omr_sheets.py (corner squares + QR code);
 *   - page 1 of the exam with its multiple-choice grid and code squares (exam_grid.py);
 *   - Word/PDF score sheets: QR code in the version box + Student ID grid with four black squares.
 */
(function (SS) {
  "use strict";
  const G = () => SS.pdf.geometry;
  const PAGE_W = 210, PAGE_H = 297;
  const PX = 8;                 // pixels per mm in the straightened page
  const DARK = 150;             // grey level below which a pixel is ink
  const FILLED = 0.42, FAINT = 0.18, BOX_INK = 0.05;
  const HAND = "student ID: handwritten, type it from names.pdf";

  // ---------- exam grid geometry (exam_grid.py) ----------
  const EG = (() => {
    const OX = 21.0, OY = 186.54;
    const pageXY = (tx, ty) => [OX + tx, OY - ty];
    const COLS_T = [0, 1, 2].map((i) => 20 + 6.6 * i).concat(Array.from({ length: 14 }, (_, j) => 64 + 6.6 * j));
    const ROWS_T = [["A", 38], ["B", 32], ["C", 26], ["D", 20]];
    return {
      pageXY, COLS_T, ROWS_T, MARK: 6, BOX_T: [12.5, 5.0], BIT_SIDE: 2.8,
      MARKS: [[3, 51], [165, 51], [165, 3], [3, 3]].map(([x, y]) => pageXY(x, y)),
      BITS_T: Array.from({ length: 24 }, (_, k) => [60 + 4 * k, 3]),
      NAME_ROW: [15.0, 70.5, 195.0, 85.5], LONG: 162, SHORT: 48,
    };
  })();

  function codeOk(bits) {
    if (bits.length !== 24 || /[^01]/.test(bits)) return "";
    const n = parseInt(bits.slice(0, 20), 2);
    if (n < 100000 || n > 999999) return "";
    const code = String(n).padStart(6, "0");
    let s = 5;
    for (let i = 0; i < 6; i++) s += (i + 1) * +code[i];
    return (s % 16).toString(2).padStart(4, "0") === bits.slice(20) ? code : "";
  }

  class GridLayout {
    constructor(version, code, labels) { Object.assign(this, { version, code, labels: labels || [], idDigits: 0 }); }
    get n() { return EG.COLS_T.length; }
    get nMcq() { return EG.COLS_T.length; }
    get nTf() { return 0; }
    answerRows() {
      return EG.COLS_T.map((cx, q) => {
        const ch = EG.ROWS_T.map(([c, ty]) => [c, ...EG.pageXY(cx, ty)]);
        return { q, x0: ch[0][1], y: ch[0][2], ch };
      });
    }
    boxes() { return EG.COLS_T.map((cx, q) => [q, ...EG.pageXY(cx, EG.BOX_T[0])]); }
    label(q) { return (q < this.labels.length ? this.labels[q] : "") || String(q + 1); }
  }

  /** Scan-sheet layout from the QR text "SS1;version;code;idDigits;options;nMcq;nTf". */
  function layoutFromPayload(text, labels) {
    const p = text.split(";");
    if (p.length !== 7 || p[0] !== "SS1") throw new Error(`not a score-sheet QR code: '${text}'`);
    const [, v, c, d, o, m, t] = p;
    const num = (x) => { const n = parseInt(x, 10); if (Number.isNaN(n)) throw new Error(`not a score-sheet QR code: '${text}'`); return n; };
    const lay = new (SS.pdf.Layout)(v, c, num(d), num(o), num(m), num(t), labels || []);
    lay.idBubbles = function () {
      const g = G(), out = [];
      for (let i = 0; i < this.idDigits; i++) for (let k = 0; k < 10; k++) out.push([i, String(k), g.ID_X0 + i * g.ID_DX, g.ID_Y0 + k * g.ID_DY]);
      return out;
    };
    return lay;
  }

  // ---------- image basics ----------
  const img = (w, h, fillv) => { const data = new Uint8Array(w * h); if (fillv) data.fill(fillv); return { data, w, h }; };

  /** Separable blur with OpenCV's fixed kernels (ksize 3 or 5, sigma 0); border = reflect101. */
  function blur(im, k) {
    const K = k === 5 ? [0.0625, 0.25, 0.375, 0.25, 0.0625] : [0.25, 0.5, 0.25];
    const r = K.length >> 1, { w, h, data } = im;
    const tmp = new Float32Array(w * h), out = img(w, h);
    const refl = (i, n) => (i < 0 ? -i : i >= n ? 2 * n - 2 - i : i);
    for (let y = 0; y < h; y++) {
      const o = y * w;
      for (let x = 0; x < w; x++) {
        let s = 0;
        if (x >= r && x < w - r) for (let j = -r; j <= r; j++) s += K[j + r] * data[o + x + j];
        else for (let j = -r; j <= r; j++) s += K[j + r] * data[o + refl(x + j, w)];
        tmp[o + x] = s;
      }
    }
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        let s = 0;
        for (let j = -r; j <= r; j++) s += K[j + r] * tmp[refl(y + j, h) * w + x];
        out.data[y * w + x] = Math.min(255, Math.max(0, Math.round(s)));
      }
    }
    return out;
  }

  function otsu(im) {
    const hist = new Float64Array(256);
    for (let i = 0; i < im.data.length; i++) hist[im.data[i]]++;
    const N = im.data.length;
    let sum = 0; for (let t = 0; t < 256; t++) sum += t * hist[t];
    let sumB = 0, wB = 0, best = 0, thr = 0;
    for (let t = 0; t < 256; t++) {
      wB += hist[t]; if (!wB) continue;
      const wF = N - wB; if (!wF) break;
      sumB += t * hist[t];
      const mB = sumB / wB, mF = (sum - sumB) / wF, v = wB * wF * (mB - mF) * (mB - mF);
      if (v > best) { best = v; thr = t; }
    }
    return thr;
  }

  /** Dark connected blobs (8-connected) with size and shape statistics. */
  function blobs(dark, w, h) {
    const lab = new Int32Array(w * h), parent = [0];
    const find = (a) => { while (parent[a] !== a) { parent[a] = parent[parent[a]]; a = parent[a]; } return a; };
    const union = (a, b) => { a = find(a); b = find(b); if (a !== b) { if (a < b) parent[b] = a; else parent[a] = b; } return a < b ? a : b; };
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const i = y * w + x;
        if (!dark[i]) continue;
        let l = 0;
        const nb = [x > 0 ? i - 1 : -1, y > 0 && x > 0 ? i - w - 1 : -1, y > 0 ? i - w : -1, y > 0 && x < w - 1 ? i - w + 1 : -1];
        for (const j of nb) if (j >= 0 && lab[j]) l = l ? union(l, lab[j]) : find(lab[j]);
        if (!l) { l = parent.length; parent.push(l); }
        lab[i] = l;
      }
    }
    const st = new Map();
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const l0 = lab[y * w + x];
        if (!l0) continue;
        const l = find(l0);
        let s = st.get(l);
        if (!s) { s = { n: 0, x0: x, x1: x, y0: y, y1: y, sx: 0, sy: 0, sxx: 0, syy: 0, sxy: 0 }; st.set(l, s); }
        s.n++; s.sx += x; s.sy += y; s.sxx += x * x; s.syy += y * y; s.sxy += x * y;
        if (x < s.x0) s.x0 = x; if (x > s.x1) s.x1 = x; if (y < s.y0) s.y0 = y; if (y > s.y1) s.y1 = y;
      }
    }
    return [...st.values()].map((s) => {
      const cx = s.sx / s.n, cy = s.sy / s.n;
      const a = s.sxx / s.n - cx * cx, c = s.syy / s.n - cy * cy, b = s.sxy / s.n - cx * cy;
      const d = Math.sqrt(((a - c) / 2) ** 2 + b * b), l1 = (a + c) / 2 + d, l2 = Math.max(0, (a + c) / 2 - d);
      // side lengths of the rectangle with the same second moments (rotation-proof, like minAreaRect)
      return { n: s.n, cx, cy, bw: s.x1 - s.x0 + 1, bh: s.y1 - s.y0 + 1, bcx: (s.x0 + s.x1 + 1) / 2, bcy: (s.y0 + s.y1 + 1) / 2,
        rw: Math.sqrt(12 * l1), rh: Math.sqrt(12 * l2) };
    });
  }

  function darkMask(im) {
    const b = blur(im, 5), t = otsu(b), m = new Uint8Array(b.data.length);
    for (let i = 0; i < m.length; i++) m[i] = b.data[i] <= t ? 1 : 0;
    return m;
  }

  // ---------- geometry ----------
  /** Corner squares of a scan sheet, ordered TL, TR, BR, BL as seen in the image. */
  function findMarks(im, ppm) {
    const side = G().MARK * ppm;
    const cands = blobs(darkMask(im), im.w, im.h).filter((b) =>
      b.bw > 0.6 * side && b.bw < 1.6 * side && b.bh > 0.6 * side && b.bh < 1.6 * side &&
      b.n >= 0.8 * b.bw * b.bh && b.bw / b.bh > 0.75 && b.bw / b.bh < 1.33).map((b) => [b.bcx, b.bcy]);
    if (cands.length < 4) return null;
    const { w: W, h: H } = im;
    const out = [];
    for (const [cx, cy] of [[0, 0], [W, 0], [W, H], [0, H]]) {
      let best = null, bd = Infinity;
      for (const p of cands) { const d = (p[0] - cx) ** 2 + (p[1] - cy) ** 2; if (d < bd) { bd = d; best = p; } }
      if (bd > (0.3 * W) ** 2) return null;
      out.push(best);
    }
    return new Set(out).size === 4 ? out : null;
  }

  /** The exam grid's four squares: candidate orderings [TL, TR, BR, BL] (upright, upside down) or []. */
  function findGridMarks(im, ppm) {
    const side = EG.MARK * ppm;
    const cands = blobs(darkMask(im), im.w, im.h).filter((b) =>
      b.rw > 0.65 * side && b.rw < 1.45 * side && b.rh > 0.65 * side && b.rh < 1.45 * side &&
      b.rw / b.rh > 0.8 && b.rw / b.rh < 1.25 && b.n >= 0.85 * b.rw * b.rh).map((b) => [b.cx, b.cy]);
    if (cands.length < 4 || cands.length > 40) return [];
    const L = EG.LONG * ppm, S = EG.SHORT * ppm, dist = (p, q) => Math.hypot(p[0] - q[0], p[1] - q[1]);
    let best = null, bestErr = 0.12;
    const n = cands.length;
    for (let i = 0; i < n; i++) for (let j = i + 1; j < n; j++) for (let k = j + 1; k < n; k++) for (let m = k + 1; m < n; m++) {
      const pts = [cands[i], cands[j], cands[k], cands[m]];
      const c = [(pts[0][0] + pts[1][0] + pts[2][0] + pts[3][0]) / 4, (pts[0][1] + pts[1][1] + pts[2][1] + pts[3][1]) / 4];
      const p = pts.slice().sort((u, v) => Math.atan2(u[1] - c[1], u[0] - c[0]) - Math.atan2(v[1] - c[1], v[0] - c[0]));
      const sides = [0, 1, 2, 3].map((t) => dist(p[t], p[(t + 1) % 4]));
      const diag = [dist(p[0], p[2]), dist(p[1], p[3])];
      for (const shift of [0, 1]) {
        const s = sides.slice(shift).concat(sides.slice(0, shift));
        const scale = (s[0] + s[2]) / (2 * L);
        if (!(scale > 0.8 && scale < 1.25)) continue;
        const err = Math.max(Math.abs(s[0] - L * scale), Math.abs(s[2] - L * scale), Math.abs(s[1] - S * scale),
          Math.abs(s[3] - S * scale), Math.abs(diag[0] - diag[1])) / (S * scale);
        if (err < bestErr) { best = p.slice(shift).concat(p.slice(0, shift)); bestErr = err; }
      }
    }
    if (!best) return [];
    const [a, b, c, d] = best;
    const oriented = (tl, tr, br, bl) => {
      const v1 = [tr[0] - tl[0], tr[1] - tl[1]], v2 = [bl[0] - tl[0], bl[1] - tl[1]];
      return v1[0] * v2[1] - v1[1] * v2[0] > 0 ? [tl, tr, br, bl] : [tr, tl, bl, br];
    };
    return [oriented(a, b, c, d), oriented(c, d, a, b)];
  }

  /** 3×3 homography mapping the four points `from` to `to` (row-major, h33 = 1). */
  function homography(from, to) {
    const A = [], B = [];
    for (let i = 0; i < 4; i++) {
      const [x, y] = from[i], [u, v] = to[i];
      A.push([x, y, 1, 0, 0, 0, -u * x, -u * y]); B.push(u);
      A.push([0, 0, 0, x, y, 1, -v * x, -v * y]); B.push(v);
    }
    for (let c = 0; c < 8; c++) {   // Gaussian elimination with partial pivoting
      let p = c;
      for (let r = c + 1; r < 8; r++) if (Math.abs(A[r][c]) > Math.abs(A[p][c])) p = r;
      [A[c], A[p]] = [A[p], A[c]]; [B[c], B[p]] = [B[p], B[c]];
      for (let r = 0; r < 8; r++) {
        if (r === c) continue;
        const f = A[r][c] / A[c][c];
        if (!f) continue;
        for (let k = c; k < 8; k++) A[r][k] -= f * A[c][k];
        B[r] -= f * B[c];
      }
    }
    return B.map((b, i) => b / A[i][i]).concat([1]);
  }

  /** Straightened page (default A4) at PX px/mm: the marks go to `targets` (mm). */
  function straighten(im, marks, targets, wMm = PAGE_W, hMm = PAGE_H) {
    const W = Math.round(wMm * PX), H = Math.round(hMm * PX), out = img(W, H, 255);
    const M = homography(targets.map(([x, y]) => [x * PX, y * PX]), marks);   // page -> scan
    const { data, w, h } = im;
    for (let Y = 0; Y < H; Y++) {
      for (let X = 0; X < W; X++) {
        const d = M[6] * X + M[7] * Y + 1;
        const sx = (M[0] * X + M[1] * Y + M[2]) / d, sy = (M[3] * X + M[4] * Y + M[5]) / d;
        const x0 = Math.floor(sx), y0 = Math.floor(sy);
        if (x0 < 0 || y0 < 0 || x0 >= w - 1 || y0 >= h - 1) continue;
        const fx = sx - x0, fy = sy - y0, i = y0 * w + x0;
        const top = data[i] + fx * (data[i + 1] - data[i]), bot = data[i + w] + fx * (data[i + w + 1] - data[i + w]);
        out.data[Y * W + X] = Math.round(top + fy * (bot - top));
      }
    }
    return out;
  }

  function rotate180(im) { const o = img(im.w, im.h); o.data.set(im.data); o.data.reverse(); return o; }

  function crop(im, x0, y0, x1, y1) {
    x0 = Math.max(0, Math.round(x0)); y0 = Math.max(0, Math.round(y0));
    x1 = Math.min(im.w, Math.round(x1)); y1 = Math.min(im.h, Math.round(y1));
    const o = img(x1 - x0, y1 - y0);
    for (let y = y0; y < y1; y++) o.data.set(im.data.subarray(y * im.w + x0, y * im.w + x1), (y - y0) * o.w);
    return o;
  }

  /** Area-average downscale (like INTER_AREA) by factor f ≤ 1. */
  function shrink(im, f) {
    if (f >= 1) return im;
    const W = Math.max(1, Math.round(im.w * f)), H = Math.max(1, Math.round(im.h * f)), o = img(W, H);
    for (let Y = 0; Y < H; Y++) {
      const ya = Math.floor(Y * im.h / H), yb = Math.max(ya + 1, Math.floor((Y + 1) * im.h / H));
      for (let X = 0; X < W; X++) {
        const xa = Math.floor(X * im.w / W), xb = Math.max(xa + 1, Math.floor((X + 1) * im.w / W));
        let s = 0;
        for (let y = ya; y < yb; y++) for (let x = xa; x < xb; x++) s += im.data[y * im.w + x];
        o.data[Y * W + X] = Math.round(s / ((yb - ya) * (xb - xa)));
      }
    }
    return o;
  }

  function qrFind(im) {
    const rgba = new Uint8ClampedArray(im.w * im.h * 4);
    for (let i = 0; i < im.data.length; i++) { const v = im.data[i]; rgba[4 * i] = rgba[4 * i + 1] = rgba[4 * i + 2] = v; rgba[4 * i + 3] = 255; }
    return SS.jsQR()(rgba, im.w, im.h, { inversionAttempts: "dontInvert" });
  }
  function qrText(im) { const r = qrFind(im); return r ? r.data : ""; }

  function readQR(page) {
    const [x, y, s] = G().QR_BOX, pad = 6;
    const c = crop(page, (x - pad) * PX, (y - pad) * PX, (x + s + pad) * PX, (y + s + pad) * PX);
    for (const f of [0.5, 1.0, 0.35, 0.75]) {
      const im = shrink(c, f);
      const b = blur(im, 3), t = otsu(b), bin = img(b.w, b.h);
      for (let i = 0; i < bin.data.length; i++) bin.data[i] = b.data[i] > t ? 255 : 0;
      for (const v of [im, bin]) { const txt = qrText(v); if (txt) return txt; }
    }
    return "";
  }

  function inkOf(page) {
    const b = blur(page, 3), ink = new Uint8Array(b.data.length);
    for (let i = 0; i < ink.length; i++) ink[i] = b.data[i] < DARK ? 1 : 0;
    return { data: ink, w: b.w, h: b.h };
  }

  /** Share of ink inside a bubble (inner 65%, so the outline does not count). rr: that radius in mm. */
  function fill(ink, x, y, rr = G().R * 0.65) {
    const r = Math.floor(rr * PX), cx = Math.round(x * PX), cy = Math.round(y * PX);
    let s = 0, n = 0;
    for (let dy = -r; dy <= r; dy++) for (let dx = -r; dx <= r; dx++) {
      if (dx * dx + dy * dy > r * r) continue;
      const X = cx + dx, Y = cy + dy;
      if (X < 0 || Y < 0 || X >= ink.w || Y >= ink.h) continue;
      s += ink.data[Y * ink.w + X]; n++;
    }
    return n ? s / n : 0;
  }

  function squareFill(ink, x, y, side) {
    const h = Math.floor(side / 2 * PX), cx = Math.round(x * PX), cy = Math.round(y * PX);
    let s = 0, n = 0;
    for (let Y = Math.max(0, cy - h); Y <= Math.min(ink.h - 1, cy + h); Y++)
      for (let X = Math.max(0, cx - h); X <= Math.min(ink.w - 1, cx + h); X++) { s += ink.data[Y * ink.w + X]; n++; }
    return n ? s / n : 0;
  }

  /** [answer, note]: '' = blank; two or more strong marks are kept together (count as wrong). */
  function choose(scores) {
    const strong = scores.filter(([, v]) => v >= FILLED).map(([k]) => k);
    const faint = scores.filter(([, v]) => v >= FAINT && v < FILLED).map(([k]) => k);
    if (strong.length === 1) return [strong[0], faint.length ? `also a light mark on ${faint.join(",")} (erased?)` : ""];
    if (strong.length > 1) return [strong.join(""), `two or more marks: ${strong.join(",")}`];
    if (faint.length === 1) return [faint[0], `light mark on ${faint[0]}: check`];
    if (faint.length > 1) return ["", `light marks on ${faint.join(",")}: check`];
    return ["", ""];
  }

  function newSheet(source) {
    return { source, lay: null, skipped: false, nameCrop: null, studentId: "", answers: [], issues: [], cellNotes: new Map(), image: null };
  }

  // ---------- one page ----------
  function readExamGrid(label, im, ppm, key, labels) {
    const orders = findGridMarks(im, ppm);
    if (!orders.length) return null;
    const sh = newSheet(label);
    let page = null, ink = null, code = "";
    for (const marks of orders) {
      page = straighten(im, marks, EG.MARKS);
      ink = inkOf(page);
      const bits = EG.BITS_T.map((b) => (squareFill(ink, ...EG.pageXY(...b), EG.BIT_SIDE * 0.6) > 0.5 ? "1" : "0")).join("");
      code = codeOk(bits);
      if (code) break;
    }
    sh.image = page;
    if (!code) { sh.issues.push("exam grid found, but the code squares are not readable"); return sh; }
    const lay = new GridLayout(key.get(code) || "", code, labels);
    if (!key.has(code)) sh.issues.push(`exam code ${code} is not on the Key tab`);
    sh.lay = lay;
    const boxes = lay.boxes();
    for (const { q, ch } of lay.answerRows()) {
      let [a, note] = choose(ch.map(([c, x, y]) => [c, fill(ink, x, y)]));
      const [, bx, by] = boxes[q];
      if (squareFill(ink, bx, by, EG.BOX_T[1] * 0.7) > BOX_INK) {
        note = `new letter written in the box (bubbles read: ${a || "none"}): type the letter`;
        a = "?";
      }
      sh.answers.push(a);
      if (note) sh.cellNotes.set(q, note);
    }
    const [x0, y0, x1, y1] = EG.NAME_ROW;
    sh.nameCrop = crop(page, x0 * PX, y0 * PX, x1 * PX, y1 * PX);
    sh.issues.push(HAND);
    return sh;
  }

  /** Read one page. key: Map code -> version (Key tab); labels: question labels. */
  function readPage(label, im, ppm, key = new Map(), labels = []) {
    const sh = newSheet(label);
    const marks = findMarks(im, ppm);
    if (!marks) {
      const g = readExamGrid(label, im, ppm, key, labels) || readScoreSheet(label, im, ppm, key, labels);
      if (g) return g;
      sh.skipped = true;
      sh.issues.push("no answer sheet, exam grid or score sheet on this page");
      return sh;
    }
    let page = straighten(im, marks, G().MARKS);
    let text = readQR(page);
    if (!text) { page = rotate180(page); text = readQR(page); }
    if (!text) {
      const g = readExamGrid(label, im, ppm, key, labels);
      if (g) return g;
      sh.issues.push("QR code not readable");
      sh.image = page;
      return sh;
    }
    let lay;
    try { lay = layoutFromPayload(text, labels); } catch (e) { sh.issues.push(e.message); return sh; }
    sh.lay = lay; sh.image = page;
    const ink = inkOf(page);

    const idb = lay.idBubbles();
    readId(sh, lay.idDigits, (i) => idb.filter(([j]) => j === i).map(([, d, x, y]) => [d, fill(ink, x, y)]));

    for (const { q, ch } of lay.answerRows()) {
      const [a, note] = choose(ch.map(([c, x, y]) => [c, fill(ink, x, y)]));
      sh.answers.push(a);
      if (note) sh.cellNotes.set(q, note);
    }
    return sh;
  }

  /** Student ID from the bubble scores of each digit column: scores(i) -> [[digit, fill], ...]. */
  function readId(sh, n, scores) {
    const digits = [];
    for (let i = 0; i < n; i++) {
      const [a, note] = choose(scores(i));
      if (a.length !== 1) {
        digits.push("?");
        if (a || note) sh.issues.push(`student ID digit ${i + 1}: ${note}`);
      } else {
        digits.push(a);
        if (note) sh.issues.push(`student ID digit ${i + 1}: ${note}`);
      }
    }
    sh.idRead = digits;
    const sid = digits.join("").replace(/\?+$/, "");
    if (sid.includes("?") || !sid) sh.issues.push(`student ID incomplete: ${digits.join("")}`);
    sh.studentId = sid;
  }

  // ---------- score sheets (Word / PDF): Student ID grid only ----------
  /** What a score sheet gives: version, code and student ID (no answers: the grader writes the points). */
  class ScoreLayout {
    constructor(version, code, idDigits, labels) { Object.assign(this, { version, code, idDigits, labels: labels || [] }); }
    get n() { return 0; }
    answerRows() { return []; }
    label(q) { return (q < this.labels.length ? this.labels[q] : "") || String(q + 1); }
  }

  /** Score-sheet QR code on the whole page: {text, x, y} (centre, image pixels) or null. */
  function findSheetQR(im) {
    const clean = () => {   // smoothed and black/white: helps with noisy, slightly blurred scans
      const b = blur(im, 3), t = otsu(b), o = img(im.w, im.h);
      for (let i = 0; i < o.data.length; i++) o.data[i] = b.data[i] <= t ? 0 : 255;
      return o;
    };
    for (const make of [() => shrink(im, 0.5), () => im, clean]) {
      const x = make(), r = qrFind(x);
      if (r && r.data) {
        const L = r.location, pts = [L.topLeftCorner, L.topRightCorner, L.bottomRightCorner, L.bottomLeftCorner], k = im.w / x.w;
        return { text: r.data, x: pts.reduce((a, p) => a + p.x, 0) / 4 * k, y: pts.reduce((a, p) => a + p.y, 0) / 4 * k };
      }
    }
    return null;
  }

  /** Binary opening with a k x k square: keeps only dark parts at least k px wide (drops lines, text, outlines). */
  function opening(m, w, h, k) {
    const sat = (src) => {
      const S = new Int32Array((w + 1) * (h + 1));
      for (let y = 0; y < h; y++) { let r = 0; for (let x = 0; x < w; x++) { r += src[y * w + x]; S[(y + 1) * (w + 1) + x + 1] = S[y * (w + 1) + x + 1] + r; } }
      return S;
    };
    const box = (S, x0, y0, x1, y1) => S[y1 * (w + 1) + x1] - S[y0 * (w + 1) + x1] - S[y1 * (w + 1) + x0] + S[y0 * (w + 1) + x0];
    const a = k >> 1, b = k - a, E = sat(m), er = new Uint8Array(w * h), out = new Uint8Array(w * h);
    for (let y = a; y < h - b; y++) for (let x = a; x < w - b; x++) if (box(E, x - a, y - a, x + b, y + b) === k * k) er[y * w + x] = 1;
    const D = sat(er);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++)
      if (box(D, Math.max(0, x - b + 1), Math.max(0, y - b + 1), Math.min(w, x + a + 1), Math.min(h, y + a + 1)) > 0) out[y * w + x] = 1;
    return out;
  }

  /** The four black squares of the Student ID grid, ordered TL, TR, BR, BL (TL-TR is the side nearer the QR code). */
  function findIdMarks(im, ppm, g, qr) {
    const side = g.MS * ppm, t = otsu(im), dark = new Uint8Array(im.data.length);
    for (let i = 0; i < dark.length; i++) dark[i] = im.data[i] <= t ? 1 : 0;
    const cands = blobs(opening(dark, im.w, im.h, Math.max(3, Math.round(0.4 * side))), im.w, im.h).filter((b) =>
      b.rw > 0.6 * side && b.rw < 1.5 * side && b.rh > 0.6 * side && b.rh < 1.5 * side &&
      b.rw / b.rh > 0.75 && b.rw / b.rh < 1.33 && b.n >= 0.8 * b.rw * b.rh).map((b) => [b.cx, b.cy]);
    if (cands.length < 4) return null;
    const S = g.W - g.MS, K = (g.H - g.MS) / S;
    const near = (x, y, tol) => {
      let k = null, bd = tol * tol;
      for (const p of cands) { const d = (p[0] - x) ** 2 + (p[1] - y) ** 2; if (d < bd) { bd = d; k = p; } }
      return k ? [k, Math.sqrt(bd)] : null;
    };
    let best = null, bestErr = Infinity;
    for (const a of cands) for (const b of cands) {
      if (a === b) continue;
      const vx = b[0] - a[0], vy = b[1] - a[1], len = Math.hypot(vx, vy), scale = len / (S * ppm);
      if (scale < 0.75 || scale > 1.33) continue;
      const px = -vy * K, py = vx * K, tol = 0.08 * len;   // a=TL, b=TR: the grid goes "down" from a-b
      const c = near(b[0] + px, b[1] + py, tol), d = near(a[0] + px, a[1] + py, tol);
      if (!c || !d) continue;
      const err = (c[1] + d[1]) / len;
      if (err < bestErr) { bestErr = err; best = [a, b, c[0], d[0]]; }
    }
    if (!best) return null;
    const [a, b, c, d] = best, dq = (p, q) => Math.hypot((p[0] + q[0]) / 2 - qr.x, (p[1] + q[1]) / 2 - qr.y);
    return dq(a, b) <= dq(c, d) ? best : [c, d, a, b];
  }

  /** Where the bubbles really are (Word draws them as a ○ character, so they can be off the cell centres):
   *  the shift (dx, dy) and radius r (mm) that put the most ink on rings round the bubble centres. */
  function bubbleFit(ink, centres, r0) {
    const ring = (a, b) => {
      const o = [], R = Math.ceil(b * PX);
      for (let y = -R; y <= R; y++) for (let x = -R; x <= R; x++) { const d = Math.hypot(x, y) / PX; if (d >= a && d <= b) o.push(y * ink.w + x); }
      return o;
    };
    const mean = (offs, dx, dy) => {
      let s = 0, n = 0;
      for (const [x, y] of centres) {
        const c = Math.round((y + dy) * PX) * ink.w + Math.round((x + dx) * PX);
        for (const o of offs) { const v = ink.data[c + o]; if (v !== undefined) { s += v; n++; } }
      }
      return n ? s / n : 0;
    };
    const rings = [];
    for (let r = 0.6; r <= 2.05; r += 0.1) rings.push([r, ring(r - 0.15, r + 0.15), ring(r + 0.45, r + 0.75)]);
    let best = { s: -1, dx: 0, dy: 0, r: r0 };
    const search = (rs, dxs, dys) => {
      for (const [r, inner, outer] of rs) for (const dx of dxs) for (const dy of dys) {
        const s = mean(inner, dx, dy) - mean(outer, dx, dy);
        if (s > best.s) best = { s, dx, dy, r };
      }
    };
    const steps = (c, h, st) => { const o = []; for (let v = c - h; v <= c + h + 1e-9; v += st) o.push(v); return o; };
    search(rings, steps(0, 1.5, 0.5), steps(0, 1.5, 0.5));
    search(rings.filter(([r]) => Math.abs(r - best.r) < 0.15), steps(best.dx, 0.375, 0.125), steps(best.dy, 0.375, 0.125));
    return best;
  }

  /** A Word/PDF score sheet: QR code "SS2;version;code;idDigits" + Student ID grid. null if the page is not one. */
  function readScoreSheet(label, im, ppm, key, labels) {
    const qr = findSheetQR(im);
    if (!qr) return null;
    const p = qr.text.split(";"), n = parseInt(p[3], 10);
    if (p.length !== 4 || p[0] !== "SS2" || !(n >= 1 && n <= 12)) return null;
    const sh = newSheet(label);
    const code = p[2], g = SS.pdf.idGeom(n), PAD = 4;
    sh.lay = new ScoreLayout(p[1] || key.get(code) || "", code, n, labels);
    const marks = findIdMarks(im, ppm, g, qr);
    if (!marks) {
      sh.image = im;
      sh.issues.push("score sheet: the four black squares of the Student ID grid were not found, type the ID");
      return sh;
    }
    const local = straighten(im, marks, g.marks.map(([x, y]) => [x + PAD, y + PAD]), g.W + 2 * PAD, g.H + 2 * PAD);
    sh.image = local;
    const ink = inkOf(local);
    const centres = [];
    for (let j = 0; j < n; j++) for (let d = 0; d < 10; d++) { const [x, y] = g.bubble(j, d); centres.push([x + PAD, y + PAD]); }
    const { dx, dy, r } = bubbleFit(ink, centres, g.R);
    readId(sh, n, (j) => Array.from({ length: 10 }, (_, d) => [String(d), fill(ink, centres[j * 10 + d][0] + dx, centres[j * 10 + d][1] + dy, r * 0.65)]));
    // for the check picture: the bubble read in each column (mm in sh.image), or the column when unreadable
    sh.idCircles = sh.idRead.map((c, j) => {
      const col = centres.slice(j * 10, j * 10 + 10).map(([x, y]) => [x + dx, y + dy]);
      return c === "?" ? { box: [col[0][0] - g.DW / 2, col[0][1] - g.RH / 2, col[9][0] + g.DW / 2, col[9][1] + g.RH / 2] }
        : { x: col[+c][0], y: col[+c][1], r: r + 0.5 };
    });
    return sh;
  }

  /** Pixels per mm of a photo / image file whose page fills the picture. */
  function ppmOfImage(w, h) { return h >= w ? w / PAGE_W : w / PAGE_H; }

  /** RGBA (canvas ImageData) -> greyscale image. */
  function grey(rgba, w, h) {
    const o = img(w, h);
    for (let i = 0, j = 0; i < o.data.length; i++, j += 4) o.data[i] = Math.round(0.299 * rgba[j] + 0.587 * rgba[j + 1] + 0.114 * rgba[j + 2]);
    return o;
  }

  SS.omr = { readPage, layoutFromPayload, GridLayout, ScoreLayout, codeOk, ppmOfImage, grey, choose, findMarks, findGridMarks,
    straighten, rotate180, crop, PX, HAND, DPI: 200, EG };
})(globalThis.SS = globalThis.SS || {});
