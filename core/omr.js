/* Read scanned pages: port of scripts/read_scans.py and scripts/exam_grid.py (no OpenCV).
 *
 * Images are greyscale {data: Uint8Array, w, h} (0 = black, 255 = white).
 * Two kinds of page are recognised:
 *   - scan sheets from SS.pdf.scanSheetsPdf / omr_sheets.py (corner squares + QR code);
 *   - page 1 of the exam with its multiple-choice grid and code squares (exam_grid.py).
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

  /** Straightened A4 page at PX px/mm: the marks go to `targets` (mm). */
  function straighten(im, marks, targets) {
    const W = PAGE_W * PX, H = PAGE_H * PX, out = img(W, H, 255);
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

  function qrText(im) {
    const rgba = new Uint8ClampedArray(im.w * im.h * 4);
    for (let i = 0; i < im.data.length; i++) { const v = im.data[i]; rgba[4 * i] = rgba[4 * i + 1] = rgba[4 * i + 2] = v; rgba[4 * i + 3] = 255; }
    const r = SS.jsQR()(rgba, im.w, im.h, { inversionAttempts: "dontInvert" });
    return r ? r.data : "";
  }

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

  /** Share of ink inside a bubble (inner 65%, so the outline does not count). */
  function fill(ink, x, y) {
    const r = Math.floor(G().R * 0.65 * PX), cx = Math.round(x * PX), cy = Math.round(y * PX);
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
      const g = readExamGrid(label, im, ppm, key, labels);
      if (g) return g;
      sh.skipped = true;
      sh.issues.push("no answer sheet or exam grid on this page");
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

    const digits = [];
    const idb = lay.idBubbles();
    for (let i = 0; i < lay.idDigits; i++) {
      const [a, note] = choose(idb.filter(([j]) => j === i).map(([, d, x, y]) => [d, fill(ink, x, y)]));
      if (a.length !== 1) {
        digits.push("?");
        if (a || note) sh.issues.push(`student ID digit ${i + 1}: ${note}`);
      } else {
        digits.push(a);
        if (note) sh.issues.push(`student ID digit ${i + 1}: ${note}`);
      }
    }
    const sid = digits.join("").replace(/\?+$/, "");
    if (sid.includes("?") || !sid) sh.issues.push(`student ID incomplete: ${digits.join("")}`);
    sh.studentId = sid;

    for (const { q, ch } of lay.answerRows()) {
      const [a, note] = choose(ch.map(([c, x, y]) => [c, fill(ink, x, y)]));
      sh.answers.push(a);
      if (note) sh.cellNotes.set(q, note);
    }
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

  SS.omr = { readPage, layoutFromPayload, GridLayout, codeOk, ppmOfImage, grey, choose, findMarks, findGridMarks,
    straighten, rotate180, crop, PX, HAND, DPI: 200, EG };
})(globalThis.SS = globalThis.SS || {});
