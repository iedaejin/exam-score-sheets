/* Page logic: pick the Excel, import a key, save, make the sheets, read the scans. All local. */
(function () {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const XLSX_TYPES = [{ description: "Excel workbook", accept: { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] } }];
  const canPickFiles = "showOpenFilePicker" in window;
  const canPickDir = "showDirectoryPicker" in window;

  const state = { name: "", bytes: null, handle: null, st: null, dirty: false };

  // ---------- helpers ----------
  function esc(s) {
    return String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  }
  function log(el, cls, text) {
    el.hidden = false;
    const d = document.createElement("div");
    d.className = cls; d.textContent = text;
    el.appendChild(d);
  }
  function clear(el) { el.innerHTML = ""; el.hidden = true; }
  function stem(name) { return name.replace(/\.xlsx$/i, ""); }
  function download(name, data, type) {
    const url = URL.createObjectURL(new Blob([data], { type }));
    const a = document.createElement("a");
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }
  const tick = () => new Promise((r) => setTimeout(r, 0));
  const isAbort = (e) => e && e.name === "AbortError";

  // ---------- step 1: Excel ----------
  async function loadExcel(file, handle) {
    const summary = $("summary");
    clear(summary);
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const wb = await SS.xlsx.Workbook.open(bytes);
      const st = await SS.setup.readSetup(wb);
      Object.assign(state, { name: file.name, bytes, handle: handle || null, st, dirty: false });
      showSummary();
      $("step-key").hidden = false;
      $("step-make").hidden = false;
      $("step-scan").hidden = false;
      clear($("key-log")); clear($("make-log"));
      resetScans();
      $("save-row").hidden = true;
      $("make-hint").textContent = canPickDir
        ? `You choose a folder; the files go in a "${stem(file.name)}" subfolder.`
        : "The files are downloaded as one ZIP.";
    } catch (e) {
      summary.hidden = false;
      summary.innerHTML = `<div class="err">${esc(file.name)}: ${esc(e.message || e)}</div>`;
      $("step-key").hidden = true; $("step-make").hidden = true; $("step-scan").hidden = true;
    }
  }

  function showSummary() {
    const st = state.st, F = SS.setup.fmt;
    const vers = st.versionList();
    const vtxt = st.keyVersions.length
      ? `${vers.length} versions from the Key tab (${vers.slice(0, 4).map((v) => v[0]).join(", ")}${vers.length > 4 ? ", …" : ""})`
      : `${vers.length} version${vers.length > 1 ? "s" : ""} (${vers.map((v) => v[0]).join(", ")})`;
    const rows = st.active.map((s) => `<tr><td>${esc(s.name)}</td><td>${esc(st.qrange(s))}</td>
      <td class="n">${s.n}</td><td class="n">${esc(s.pointsEach)}</td><td class="n">${F(s.maxPoints)}</td></tr>`).join("");
    const el = $("summary");
    el.hidden = false;
    el.innerHTML = `
      <h3>${esc(st.course || "(no course name)")} — ${esc(st.exam)}</h3>
      <div class="meta">${esc(state.name)}${state.dirty ? " · <b>not saved yet</b>" : ""} ·
        ${esc(st.infoBits(true).join(" · "))} · ${esc(vtxt)} · ${st.options} options per MCQ</div>
      <table>
        <tr><th>Section</th><th>Questions</th><th class="n">n</th><th class="n">Points each</th><th class="n">Max</th></tr>
        ${rows}
        <tr><th>Total</th><th></th><th class="n">${st.totalQ}</th><th></th><th class="n">${F(st.totalPoints)}</th></tr>
      </table>`;
  }

  async function pickExcel() {
    if (canPickFiles) {
      try {
        const [h] = await window.showOpenFilePicker({ types: XLSX_TYPES });
        await loadExcel(await h.getFile(), h);
      } catch (e) { if (!isAbort(e)) alert(e.message || e); }
    } else $("file-excel").click();
  }

  // ---------- step 2: key ----------
  async function importCsv(file) {
    const out = $("key-log");
    clear(out);
    try {
      const wb = await SS.xlsx.Workbook.open(state.bytes);
      const r = await SS.setup.importKey(wb, await file.text(), { labels: $("use-labels").checked });
      const bytes = await wb.save();
      const st = await SS.setup.readSetup(await SS.xlsx.Workbook.open(bytes));
      Object.assign(state, { bytes, st, dirty: true });
      r.messages.forEach((m) => log(out, "ok", `✓ ${m} (from ${file.name})`));
      r.warnings.forEach((m) => log(out, "warn", `⚠ ${m}`));
      showSummary();
      $("save-row").hidden = false;
      $("save-hint").textContent = state.handle
        ? `Writes the key into ${state.name}.`
        : `Downloads ${state.name} with the key; replace your copy with it.`;
    } catch (e) {
      log(out, "err", `✗ ${e.message || e}`);
    }
  }

  /** Write state.bytes back to the chosen file (or download it). Returns a message. */
  async function writeExcel() {
    if (state.handle) {
      if ((await state.handle.queryPermission({ mode: "readwrite" })) !== "granted" &&
          (await state.handle.requestPermission({ mode: "readwrite" })) !== "granted") throw new Error("No permission to write the file.");
      const w = await state.handle.createWritable();
      await w.write(state.bytes); await w.close();
      state.dirty = false;
      return `Saved ${state.name}.`;
    }
    download(state.name, state.bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    state.dirty = false;
    return `Downloaded ${state.name}; replace your copy with it.`;
  }
  const saveError = (e) => `✗ Could not save: ${e.message || e}. Is the file open in Excel? Close it and try again.`;

  async function saveExcel() {
    const out = $("key-log");
    try {
      log(out, "ok", `✓ ${await writeExcel()}`);
      showSummary();
    } catch (e) {
      if (!isAbort(e)) log(out, "err", saveError(e));
    }
  }

  // ---------- step 3: make ----------
  async function makeSheets() {
    const out = $("make-log"), bar = $("progress"), btn = $("make");
    clear(out);
    const st = state.st;
    const want = { docx: $("out-docx").checked, pdf: $("out-pdf").checked, scan: $("out-scan").checked };
    const digits = Math.max(1, Math.min(12, parseInt($("id-digits").value, 10) || 8));
    if (!want.docx && !want.pdf && !want.scan) { log(out, "warn", "Tick at least one output."); return; }

    let dir = null;
    if (canPickDir) {
      try {
        const parent = await window.showDirectoryPicker({ id: "score-sheets", mode: "readwrite" });
        dir = await parent.getDirectoryHandle(stem(state.name), { create: true });
      } catch (e) { if (!isAbort(e)) log(out, "err", `✗ ${e.message || e}`); return; }
    }

    const versions = st.versionList();
    const steps = (want.docx ? versions.length : 0) + (want.pdf ? 1 : 0) + (want.scan ? 1 : 0);
    let done = 0;
    bar.hidden = false; bar.max = steps; bar.value = 0; btn.disabled = true;
    const files = [];
    const put = async (f) => {
      if (dir) {
        const w = await (await dir.getFileHandle(f.name, { create: true })).createWritable();
        await w.write(f.data); await w.close();
      } else files.push(f);
      bar.value = ++done;
      await tick();
    };
    try {
      if (want.docx) for (const [v, c] of versions) await put(await SS.docx.buildDocx(st, v, c, digits));
      if (want.pdf) await put(SS.pdf.scoreSheetsPdf(st, digits));
      if (want.scan) {
        const f = SS.pdf.scanSheetsPdf(st, digits);
        if (f) await put(f); else log(out, "warn", "No scan sheets: the exam has no multiple-choice or true/false questions.");
      }
      if (!dir) {
        const zip = new (SS.JSZip())();
        const folder = zip.folder(stem(state.name));
        for (const f of files) folder.file(f.name, f.data);
        download(`${stem(state.name)}-sheets.zip`, await zip.generateAsync({ type: "uint8array" }), "application/zip");
      }
      const n = done;
      log(out, "ok", `✓ ${n} file${n > 1 ? "s" : ""} ${dir ? `written to the "${dir.name}" folder` : "downloaded as a ZIP"}.`);
      if (want.docx) log(out, "", `Word: ${versions.length} files, score-sheet-${st.safeExam}-<version>.docx`);
      if (state.dirty) log(out, "warn", "⚠ The imported key is not saved in the Excel yet (step 2).");
    } catch (e) {
      log(out, "err", `✗ ${e.message || e}`);
    } finally {
      btn.disabled = false;
    }
  }

  // ---------- step 4: read the scans ----------
  const scan = { sheets: [], skipped: [], placed: new Map(), checks: [], busy: false };
  const DUP = "same student ID as ";

  function resetScans() {
    scan.checks.forEach((c) => URL.revokeObjectURL(c.url));
    Object.assign(scan, { sheets: [], skipped: [], placed: new Map(), checks: [] });
    clear($("scan-log"));
    $("scan-results").hidden = true;
    $("checks").innerHTML = "";
  }

  const notesOf = (sh) => (sh.lay ? sh.issues.concat([...sh.cellNotes].map(([q, n]) => `${sh.lay.label(q)}: ${n}`)) : sh.issues);
  const fileLabel = (label) => label.replace(/[ /]/g, "-") + ".jpg";

  async function readScans(files) {
    if (scan.busy || !files.length) return;
    resetScans();
    scan.busy = true;
    const out = $("scan-log"), bar = $("scan-progress"), pick = $("pick-scan");
    pick.disabled = true;
    bar.hidden = false; bar.value = 0; bar.max = 1;
    try {
      const wb = await SS.xlsx.Workbook.open(state.bytes);
      const { key, labels } = await SS.grading.readKeyMap(wb);
      let n = 0;
      for await (const p of SS.scanio.pages(files, (total) => { bar.max = total; })) {
        const sh = SS.omr.readPage(p.label, p.im, p.ppm, key, labels);
        if (sh.skipped) scan.skipped.push(sh);
        else {
          scan.sheets.push(sh);
          if ((sh.issues.length || sh.cellNotes.size) && sh.image) {
            const blob = await SS.scanio.checkImage(sh);
            scan.checks.push({ sh, name: fileLabel(sh.source), blob, url: URL.createObjectURL(blob) });
          }
        }
        sh.image = null; // free the page picture; only the check JPEG is kept
        bar.value = ++n;
        await tick();
      }
      SS.grading.markDuplicates(scan.sheets, true);
      showScans();
      const ok = scan.sheets.filter((s) => s.lay && !SS.grading.needsCheck(s)).length;
      const chk = scan.sheets.filter(SS.grading.needsCheck).length;
      log(out, chk ? "warn" : "ok", `${chk ? "⚠" : "✓"} Read ${scan.sheets.length} answer page${scan.sheets.length === 1 ? "" : "s"}: ${ok} clean, ${chk} to check.` +
        (scan.skipped.length ? ` Skipped ${scan.skipped.length} page${scan.skipped.length === 1 ? "" : "s"} with nothing to read.` : ""));
      const grids = scan.sheets.filter((s) => s.nameCrop).length;
      if (grids) log(out, "", `${grids} exam grid${grids === 1 ? "" : "s"}: type the student IDs from names.pdf after you write to the Excel.`);
      const scores = scan.sheets.filter((s) => s.lay instanceof SS.omr.ScoreLayout).length;
      if (scores) log(out, "", `${scores} score sheet${scores === 1 ? "" : "s"}: student ID and version read; type the points on the Grading tab.`);
    } catch (e) {
      log(out, "err", `✗ ${e.message || e}`);
    } finally {
      scan.busy = false; pick.disabled = false; bar.hidden = true;
    }
  }

  function showScans() {
    const t = $("scan-table");
    const head = `<tr><th>Page</th><th class="n">Row</th><th>Student ID</th><th>Version</th><th>Answers</th><th>To check</th></tr>`;
    const body = scan.sheets.map((sh) => {
      const cls = !sh.lay || SS.grading.needsCheck(sh) ? "st-check" : "st-clean";
      return `<tr class="${cls}"><td>${esc(sh.source)}</td><td class="n">${scan.placed.get(sh) || ""}</td>
        <td>${esc(sh.studentId)}</td><td>${esc(sh.lay ? sh.lay.version || sh.lay.code : "")}</td>
        <td class="ans">${esc(sh.answers.map((a) => a || "-").join(" "))}</td><td>${esc(notesOf(sh).join(" · "))}</td></tr>`;
    }).join("");
    const skip = scan.skipped.map((sh) => `<tr class="st-skip"><td>${esc(sh.source)}</td><td></td><td></td><td></td><td></td>
      <td>skipped: ${esc(sh.issues.join(" · "))}</td></tr>`).join("");
    t.innerHTML = head + body + skip;
    $("scan-results").hidden = false;
    $("write-grading").disabled = !scan.sheets.some((s) => s.lay);
    $("dl-checks").disabled = !scan.checks.length;
    $("dl-names").disabled = !scan.sheets.some((s) => s.nameCrop);
    $("write-hint").textContent = state.handle
      ? `Writes the answers into ${state.name} (close it in Excel first). Green = read cleanly, orange = check the picture below.`
      : `Downloads ${state.name} with the answers; replace your copy with it. Green = read cleanly, orange = check the picture below.`;
    $("checks").innerHTML = scan.checks.map((c) => `<figure><a href="${c.url}" target="_blank" rel="noopener">
      <img src="${c.url}" alt="${esc(c.sh.source)}"></a><figcaption>${esc(c.sh.source)}</figcaption></figure>`).join("");
  }

  async function writeScans() {
    const out = $("scan-log"), btn = $("write-grading");
    btn.disabled = true;
    try {
      // Same order as read_scans.py: write first, then mark repeated student IDs (not in the cell notes).
      scan.sheets.forEach((sh) => { sh.issues = sh.issues.filter((i) => !i.startsWith(DUP)); });
      const wb = await SS.xlsx.Workbook.open(state.bytes);
      scan.placed = await SS.grading.writeGrading(wb, scan.sheets);
      SS.grading.markDuplicates(scan.sheets, false);
      state.bytes = await wb.save();
      state.dirty = true;
      showScans();
      showSummary();
      const rows = new Set(scan.placed.values()).size;
      log(out, "ok", `✓ ${scan.placed.size} page${scan.placed.size === 1 ? "" : "s"} into ${rows} row${rows === 1 ? "" : "s"} of the Grading tab.`);
      log(out, "ok", `✓ ${await writeExcel()}`);
      showSummary();
    } catch (e) {
      if (!isAbort(e)) log(out, "err", state.dirty ? saveError(e) : `✗ ${e.message || e}`);
    } finally {
      btn.disabled = false;
    }
  }

  function downloadReport() {
    download("scan-report.csv", SS.grading.reportCsv(scan.sheets, scan.skipped, scan.placed), "text/csv");
  }
  async function downloadChecks() {
    const zip = new (SS.JSZip())();
    const folder = zip.folder("scan-check");
    for (const c of scan.checks) folder.file(c.name, c.blob);
    download("scan-check.zip", await zip.generateAsync({ type: "uint8array" }), "application/zip");
  }
  function downloadNames() {
    const names = scan.sheets.filter((s) => s.nameCrop);
    download("names.pdf", SS.scanio.namesPdf(names, scan.placed), "application/pdf");
    if (!scan.placed.size) log($("scan-log"), "warn", "⚠ names.pdf has no Grading rows yet: write to the Excel first, then download it again.");
  }

  // ---------- wiring ----------
  $("pick-excel").addEventListener("click", pickExcel);
  $("file-excel").addEventListener("change", (e) => { const f = e.target.files[0]; if (f) loadExcel(f); e.target.value = ""; });
  const drop = $("drop-excel");
  drop.addEventListener("dragover", (e) => { e.preventDefault(); drop.classList.add("over"); });
  drop.addEventListener("dragleave", () => drop.classList.remove("over"));
  drop.addEventListener("drop", async (e) => {
    e.preventDefault(); drop.classList.remove("over");
    const item = [...e.dataTransfer.items].find((i) => i.kind === "file");
    if (!item) return;
    let handle = null;
    if (item.getAsFileSystemHandle) { try { handle = await item.getAsFileSystemHandle(); } catch (_) { /* no handle */ } }
    const file = handle && handle.kind === "file" ? await handle.getFile() : item.getAsFile();
    if (file) loadExcel(file, handle && handle.kind === "file" ? handle : null);
  });
  $("pick-csv").addEventListener("click", () => $("file-csv").click());
  $("file-csv").addEventListener("change", (e) => { const f = e.target.files[0]; if (f) importCsv(f); e.target.value = ""; });
  $("save-excel").addEventListener("click", saveExcel);
  $("make").addEventListener("click", makeSheets);
  $("pick-scan").addEventListener("click", () => $("file-scan").click());
  $("file-scan").addEventListener("change", (e) => { const f = [...e.target.files]; e.target.value = ""; readScans(f); });
  const dropScan = $("drop-scan");
  dropScan.addEventListener("dragover", (e) => { e.preventDefault(); dropScan.classList.add("over"); });
  dropScan.addEventListener("dragleave", () => dropScan.classList.remove("over"));
  dropScan.addEventListener("drop", (e) => {
    e.preventDefault(); dropScan.classList.remove("over");
    readScans([...e.dataTransfer.files].filter((f) => /\.(pdf|jpe?g|png)$/i.test(f.name)));
  });
  $("write-grading").addEventListener("click", writeScans);
  $("dl-report").addEventListener("click", downloadReport);
  $("dl-checks").addEventListener("click", downloadChecks);
  $("dl-names").addEventListener("click", downloadNames);
  window.addEventListener("beforeunload", (e) => { if (state.dirty) { e.preventDefault(); e.returnValue = ""; } });
})();
