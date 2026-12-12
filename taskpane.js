/* Extracteur PDF pour Excel
 * Tout le traitement se fait dans le volet : les documents ne quittent pas l'ordinateur.
 * - PDF natif : on lit le texte du PDF (pdf.js)
 * - PDF scanné / image : OCR local (tesseract.js, modèles inclus dans le dossier vendor/)
 */
(function () {
  "use strict";

  // ---------------------------------------------------------------- utilitaires
  const $ = (id) => document.getElementById(id);
  const BASE = new URL(".", location.href).href;
  const LOG_SHEET = "Sources_PDF";
  const HIGHLIGHT = "#E2F0D9";

  // Bibliothèques servies par jsDelivr ; le worker passe par un blob pour rester « même origine »
  const PDFJS_WORKER = "https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js";
  pdfjsLib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(
    new Blob(['importScripts("' + PDFJS_WORKER + '");'], { type: "text/javascript" }));

  const state = {
    docs: new Map(),      // nom -> { kind: 'pdf'|'image', pdf?, img?, pageCount }
    current: null,        // nom du document affiché
    page: 1,
    zoom: 1,              // facteur appliqué à la largeur "ajustée"
    fitScale: 1,          // échelle (unités page -> px écran) quand zoom = 1
    scale: 1,             // échelle effective
    mode: "valeur",
    sel: null,            // {x, y, w, h} en unités page (pt pour un PDF, px pour une image)
    renderTask: null,
    textCache: new Map(), // "nom|page" -> mots du calque texte
    ocrWorkers: new Map(),// langue -> Promise<worker>
    busy: false,
    inExcel: false,
  };

  function setStatus(msg, kind) {
    const el = $("status");
    el.textContent = msg;
    el.className = "status" + (kind ? " " + kind : "");
  }

  const opt = {
    get engine() { return $("engine").value; },
    get lang() { return $("ocrLang").value; },
    get auto() { return $("optAuto").checked; },
    get numbers() { return $("optNumbers").checked; },
    get highlight() { return $("optHighlight").checked; },
    get moveDown() { return $("optMoveDown").checked; },
    get log() { return $("optLog").checked; },
  };

  // Mémorise les options entre deux ouvertures du volet (si le stockage est disponible)
  const OPT_IDS = ["engine", "ocrLang", "optAuto", "optNumbers", "optHighlight", "optMoveDown", "optLog"];
  function loadOptions() {
    try {
      const saved = JSON.parse(localStorage.getItem("extracteurPdf.options") || "{}");
      OPT_IDS.forEach((id) => {
        if (!(id in saved)) return;
        const el = $(id);
        if (el.type === "checkbox") el.checked = !!saved[id]; else el.value = saved[id];
      });
      if (saved.mode) setMode(saved.mode);
    } catch (e) { /* stockage indisponible : on garde les valeurs par défaut */ }
  }
  function saveOptions() {
    try {
      const o = { mode: state.mode };
      OPT_IDS.forEach((id) => { const el = $(id); o[id] = el.type === "checkbox" ? el.checked : el.value; });
      localStorage.setItem("extracteurPdf.options", JSON.stringify(o));
    } catch (e) { /* rien */ }
  }

  // ---------------------------------------------------------------- nombres
  /** Convertit un texte « à la française » en nombre. Renvoie {value, percent} ou null. */
  function parseNumber(raw) {
    if (raw == null) return null;
    let s = String(raw).trim();
    if (!s) return null;
    let neg = false, percent = false;
    s = s.replace(/[€$£]|EUR|USD|GBP|CHF/gi, "").trim();
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1).trim(); }
    if (/^[-−–]/.test(s)) { neg = !neg; s = s.slice(1).trim(); }
    else if (/^\+/.test(s)) { s = s.slice(1).trim(); }
    if (/[-−–]$/.test(s)) { neg = !neg; s = s.slice(0, -1).trim(); }
    if (/%$/.test(s)) { percent = true; s = s.slice(0, -1).trim(); }
    s = s.replace(/[\s   ']/g, "");
    if (!/^(\d[\d.,]*|[.,]\d+)$/.test(s)) return null;

    const lastDot = s.lastIndexOf("."), lastComma = s.lastIndexOf(",");
    let normalized;
    if (lastDot >= 0 && lastComma >= 0) {
      // les deux séparateurs : le dernier est le séparateur décimal
      const dec = lastDot > lastComma ? "." : ",";
      const thou = dec === "." ? "," : ".";
      normalized = s.split(thou).join("").replace(dec, ".");
    } else if (lastComma >= 0) {
      const parts = s.split(",");
      normalized = parts.length > 2 ? parts.join("") : s.replace(",", ".");
    } else if (lastDot >= 0) {
      const parts = s.split(".");
      if (parts.length > 2) normalized = parts.join("");
      else if (parts[1].length === 3 && parts[0] !== "0" && parts[0] !== "") normalized = parts.join(""); // 1.234 = mille deux cent…
      else normalized = s;
    } else normalized = s;

    let v = Number(normalized);
    if (!isFinite(v)) return null;
    if (neg) v = -v;
    if (percent) v = v / 100;
    return { value: Math.round(v * 1e10) / 1e10, percent };
  }

  // ---------------------------------------------------------------- mise en tableau
  function median(arr) {
    if (!arr.length) return 0;
    const a = [...arr].sort((x, y) => x - y);
    return a[Math.floor(a.length / 2)];
  }

  /** Regroupe des mots positionnés {text,x0,y0,x1,y1} en lignes. */
  function groupLines(words) {
    const ws = words.filter((w) => w.text && w.text.trim())
      .map((w) => ({ ...w, yc: (w.y0 + w.y1) / 2, h: Math.max(1e-6, w.y1 - w.y0) }))
      .sort((a, b) => a.yc - b.yc || a.x0 - b.x0);
    const lines = [];
    for (const w of ws) {
      let best = null, bestD = Infinity;
      for (const l of lines.slice(-4)) {
        const d = Math.abs(l.yc - w.yc);
        if (d < 0.55 * Math.min(l.h, w.h) && d < bestD) { best = l; bestD = d; }
      }
      if (best) {
        best.words.push(w);
        best.yc = best.words.reduce((s, x) => s + x.yc, 0) / best.words.length;
        best.h = median(best.words.map((x) => x.h));
      } else lines.push({ words: [w], yc: w.yc, h: w.h });
    }
    lines.sort((a, b) => a.yc - b.yc);
    lines.forEach((l) => l.words.sort((a, b) => a.x0 - b.x0));
    return lines;
  }

  /** Dans une ligne, fusionne les mots proches en « segments » (= contenu d'une cellule). */
  function lineSegments(line, gapFactor) {
    const segs = [];
    for (const w of line.words) {
      const prev = segs[segs.length - 1];
      const gapMax = gapFactor * Math.max(line.h, w.h);
      if (prev && w.x0 - prev.x1 < gapMax) {
        prev.text += " " + w.text.trim();
        prev.x1 = Math.max(prev.x1, w.x1);
      } else segs.push({ text: w.text.trim(), x0: w.x0, x1: w.x1 });
    }
    return segs;
  }

  /** Construit un tableau 2D de chaînes à partir de mots positionnés. */
  function buildTable(words) {
    const lines = groupLines(words);
    if (!lines.length) return [];
    const rows = lines.map((l) => lineSegments(l, 0.75));
    // Colonnes : on part des lignes « typiques » (nombre de segments le plus fréquent, > 1)
    const counts = new Map();
    rows.forEach((r) => counts.set(r.length, (counts.get(r.length) || 0) + 1));
    let modeCount = 1, modeFreq = 0;
    for (const [c, f] of counts) if (c > 1 && (f > modeFreq || (f === modeFreq && c > modeCount))) { modeCount = c; modeFreq = f; }
    if (modeCount === 1) return rows.map((r) => [r.map((s) => s.text).join(" ")]);

    const ref = rows.filter((r) => r.length === modeCount).flat()
      .map((s) => [s.x0, s.x1]).sort((a, b) => a[0] - b[0]);
    const cols = [];
    for (const [a, b] of ref) {
      const last = cols[cols.length - 1];
      if (last && a <= last[1]) last[1] = Math.max(last[1], b);
      else cols.push([a, b]);
    }
    const table = rows.map(() => cols.map(() => ""));
    rows.forEach((r, i) => {
      for (const s of r) {
        let best = 0, bestScore = -Infinity;
        cols.forEach(([a, b], j) => {
          const overlap = Math.min(b, s.x1) - Math.max(a, s.x0);
          const score = overlap > 0 ? overlap : -Math.abs((a + b) / 2 - (s.x0 + s.x1) / 2);
          if (score > bestScore) { bestScore = score; best = j; }
        });
        table[i][best] = table[i][best] ? table[i][best] + " " + s.text : s.text;
      }
    });
    return table;
  }

  /** Texte d'une zone en une seule chaîne (mode Valeur). */
  function wordsToText(words) {
    return groupLines(words).map((l) => lineSegments(l, 0.75).map((s) => s.text).join("  ")).join(" ").replace(/\s+/g, " ").trim();
  }

  // ---------------------------------------------------------------- documents
  async function openFiles(files) {
    for (const file of files) {
      try {
        setStatus(`Ouverture de « ${file.name} »…`);
        const buf = await file.arrayBuffer();
        let entry;
        if (/\.pdf$/i.test(file.name) || file.type === "application/pdf") {
          const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise;
          entry = { kind: "pdf", pdf, pageCount: pdf.numPages };
        } else if (file.type.startsWith("image/") || /\.(png|jpe?g|bmp|gif|webp|tiff?)$/i.test(file.name)) {
          const img = await loadImage(new Blob([buf], { type: file.type || "image/png" }));
          entry = { kind: "image", img, pageCount: 1 };
        } else {
          setStatus(`Format non pris en charge : ${file.name}`, "err");
          continue;
        }
        state.docs.set(file.name, entry);
        refreshDocSelect();
        await showDoc(file.name, 1);
        setStatus(`« ${file.name} » ouvert (${entry.pageCount} page${entry.pageCount > 1 ? "s" : ""}). Encadrez une zone.`, "ok");
      } catch (e) {
        console.error(e);
        setStatus(`Impossible d'ouvrir « ${file.name} » : ${e.message || e}`, "err");
      }
    }
  }

  function loadImage(blob) {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => reject(new Error("image illisible"));
      img.src = URL.createObjectURL(blob);
    });
  }

  function refreshDocSelect() {
    const sel = $("docSelect");
    sel.innerHTML = "";
    if (!state.docs.size) { sel.innerHTML = '<option value="">Aucun document</option>'; return; }
    for (const name of state.docs.keys()) {
      const o = document.createElement("option");
      o.value = name; o.textContent = name;
      sel.appendChild(o);
    }
    if (state.current) sel.value = state.current;
  }

  async function showDoc(name, page, keepZoom) {
    state.current = name;
    state.sel = null;
    $("docSelect").value = name;
    $("empty").hidden = true;
    $("pageWrap").hidden = false;
    if (!keepZoom) state.zoom = 1;
    await goToPage(page || 1);
  }

  function pageSize(doc, pdfPage) {
    if (doc.kind === "image") return { w: doc.img.naturalWidth, h: doc.img.naturalHeight };
    const vp = pdfPage.getViewport({ scale: 1 });
    return { w: vp.width, h: vp.height };
  }

  async function goToPage(n) {
    const doc = state.docs.get(state.current);
    if (!doc) return;
    state.page = Math.min(Math.max(1, n | 0), doc.pageCount);
    $("pageInput").value = state.page;
    $("pageCount").textContent = doc.pageCount;
    hideBox("selBox"); hideBox("srcBox");
    state.sel = null;
    updateButtons();
    await render();
  }

  async function render() {
    const doc = state.docs.get(state.current);
    if (!doc) return;
    const canvas = $("pageCanvas");
    const ctx = canvas.getContext("2d");
    const pdfPage = doc.kind === "pdf" ? await doc.pdf.getPage(state.page) : null;
    const size = pageSize(doc, pdfPage);
    const avail = Math.max(100, $("viewer").clientWidth - 18);
    state.fitScale = avail / size.w;
    state.scale = state.fitScale * state.zoom;
    $("zoomLabel").textContent = Math.round(state.zoom * 100) + " %";

    const dpr = window.devicePixelRatio || 1;
    const cssW = Math.floor(size.w * state.scale), cssH = Math.floor(size.h * state.scale);
    canvas.width = Math.floor(cssW * dpr); canvas.height = Math.floor(cssH * dpr);
    canvas.style.width = cssW + "px"; canvas.style.height = cssH + "px";

    if (state.renderTask) { try { state.renderTask.cancel(); } catch (e) { /* rien */ } }
    if (doc.kind === "pdf") {
      const vp = pdfPage.getViewport({ scale: state.scale * dpr });
      state.renderTask = pdfPage.render({ canvasContext: ctx, viewport: vp });
      try { await state.renderTask.promise; } catch (e) { if (e && e.name === "RenderingCancelledException") return; throw e; }
      state.renderTask = null;
    } else {
      ctx.setTransform(1, 0, 0, 1, 0, 0);
      ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(doc.img, 0, 0, canvas.width, canvas.height);
    }
    if (state.sel) drawBox("selBox", state.sel);
  }

  // ---------------------------------------------------------------- sélection à la souris
  function drawBox(id, r) {
    const el = $(id);
    el.hidden = false;
    el.style.left = r.x * state.scale + "px";
    el.style.top = r.y * state.scale + "px";
    el.style.width = r.w * state.scale + "px";
    el.style.height = r.h * state.scale + "px";
  }
  function hideBox(id) { $(id).hidden = true; }

  function setupSelection() {
    const ov = $("overlay");
    let start = null;
    const pos = (e) => {
      const b = ov.getBoundingClientRect();
      return { x: (e.clientX - b.left) / state.scale, y: (e.clientY - b.top) / state.scale };
    };
    ov.addEventListener("pointerdown", (e) => {
      if (e.button !== 0 || !state.current) return;
      ov.setPointerCapture(e.pointerId);
      start = pos(e);
      hideBox("srcBox");
      state.sel = { x: start.x, y: start.y, w: 0, h: 0 };
      drawBox("selBox", state.sel);
    });
    ov.addEventListener("pointermove", (e) => {
      if (!start) return;
      const p = pos(e);
      state.sel = { x: Math.min(start.x, p.x), y: Math.min(start.y, p.y), w: Math.abs(p.x - start.x), h: Math.abs(p.y - start.y) };
      drawBox("selBox", state.sel);
    });
    const end = () => {
      if (!start) return;
      start = null;
      if (!state.sel || state.sel.w * state.scale < 4 || state.sel.h * state.scale < 4) {
        state.sel = null; hideBox("selBox"); updateButtons(); return;
      }
      updateButtons();
      if (opt.auto) extractAndWrite();
    };
    ov.addEventListener("pointerup", end);
    ov.addEventListener("pointercancel", end);
  }

  function updateButtons() {
    $("extractBtn").disabled = !state.sel || state.busy;
  }

  // ---------------------------------------------------------------- extraction : calque texte du PDF
  async function getTextWords(doc, pageNum) {
    const key = state.current + "|" + pageNum;
    if (state.textCache.has(key)) return state.textCache.get(key);
    const page = await doc.pdf.getPage(pageNum);
    const vp = page.getViewport({ scale: 1 });
    const tc = await page.getTextContent();
    const words = [];
    for (const it of tc.items) {
      if (!it.str || !it.str.trim()) continue;
      const tx = pdfjsLib.Util.transform(vp.transform, it.transform);
      const fh = Math.hypot(tx[2], tx[3]) || Math.abs(it.height) || 1;
      const x = tx[4], yBase = tx[5];
      const width = it.width * vp.scale || fh * 0.5 * it.str.length;
      // On découpe aux grands espaces (souvent des séparations de colonnes), au prorata des caractères
      const str = it.str;
      const re = /\S+(?: \S+)*/g;
      let m;
      while ((m = re.exec(str))) {
        const a = m.index / str.length, b = (m.index + m[0].length) / str.length;
        words.push({ text: m[0], x0: x + a * width, x1: x + b * width, y0: yBase - fh * 0.8, y1: yBase + fh * 0.2 });
      }
    }
    state.textCache.set(key, words);
    return words;
  }

  function wordsInRect(words, r) {
    return words.filter((w) => {
      const cx = (w.x0 + w.x1) / 2, cy = (w.y0 + w.y1) / 2;
      if (cy < r.y || cy > r.y + r.h) return false;
      // on garde un mot dont le centre est dans la zone, ou qui est couvert aux 2/3
      if (cx >= r.x && cx <= r.x + r.w) return true;
      const ov = Math.min(w.x1, r.x + r.w) - Math.max(w.x0, r.x);
      return ov > 0.66 * (w.x1 - w.x0);
    });
  }

  // ---------------------------------------------------------------- extraction : OCR local
  function getOcrWorker(lang) {
    if (!state.ocrWorkers.has(lang)) {
      // Moteur et modèles téléchargés une fois depuis jsDelivr, puis gardés en cache ;
      // la reconnaissance elle-même tourne dans le volet.
      const p = Tesseract.createWorker(lang, 1, {
        workerPath: "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/worker.min.js",
        corePath: "https://cdn.jsdelivr.net/npm/tesseract.js-core@5.1.1",
      }).then(async (w) => {
        await w.setParameters({ preserve_interword_spaces: "1", user_defined_dpi: "300" });
        return w;
      });
      p.catch(() => state.ocrWorkers.delete(lang));
      state.ocrWorkers.set(lang, p);
    }
    return state.ocrWorkers.get(lang);
  }

  /** Rend la zone en haute résolution sur un canvas (≈300 dpi pour un PDF). */
  async function renderRegion(doc, r) {
    const c = document.createElement("canvas");
    let s;
    if (doc.kind === "pdf") {
      s = 300 / 72;
      const maxPx = 12e6;
      if (r.w * r.h * s * s > maxPx) s = Math.sqrt(maxPx / (r.w * r.h));
      const page = await doc.pdf.getPage(state.page);
      const vp = page.getViewport({ scale: s, offsetX: -r.x * s, offsetY: -r.y * s });
      c.width = Math.ceil(r.w * s); c.height = Math.ceil(r.h * s);
      const ctx = c.getContext("2d");
      ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, c.width, c.height);
      await page.render({ canvasContext: ctx, viewport: vp }).promise;
    } else {
      // image : on agrandit les petites zones pour aider l'OCR
      s = Math.min(4, Math.max(1, 1200 / Math.max(r.w, 1)));
      c.width = Math.ceil(r.w * s); c.height = Math.ceil(r.h * s);
      const ctx = c.getContext("2d");
      ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, c.width, c.height);
      ctx.imageSmoothingQuality = "high";
      ctx.drawImage(doc.img, r.x, r.y, r.w, r.h, 0, 0, c.width, c.height);
    }
    // niveaux de gris
    const ctx = c.getContext("2d");
    const im = ctx.getImageData(0, 0, c.width, c.height), d = im.data;
    for (let i = 0; i < d.length; i += 4) {
      const g = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
      d[i] = d[i + 1] = d[i + 2] = g;
    }
    ctx.putImageData(im, 0, 0);
    return c;
  }

  async function ocrWords(doc, r) {
    setStatus("OCR en cours… (la première fois, chargement du moteur : quelques secondes)");
    const canvas = await renderRegion(doc, r);
    const worker = await getOcrWorker(opt.lang);
    await worker.setParameters({ tessedit_pageseg_mode: "6" });
    const { data } = await worker.recognize(canvas);
    const sx = r.w / canvas.width, sy = r.h / canvas.height;
    return (data.words || [])
      .filter((w) => w.text && w.text.trim() && w.confidence > 20)
      .map((w) => ({
        text: w.text,
        x0: r.x + w.bbox.x0 * sx, x1: r.x + w.bbox.x1 * sx,
        y0: r.y + w.bbox.y0 * sy, y1: r.y + w.bbox.y1 * sy,
        conf: w.confidence,
      }));
  }

  /** Extrait la zone sélectionnée. Renvoie { data: 2D, method, lowConf }. */
  async function extractSelection() {
    const doc = state.docs.get(state.current);
    const r = state.sel;
    let words = [], method = "";
    if (doc.kind === "pdf" && opt.engine !== "ocr") {
      words = wordsInRect(await getTextWords(doc, state.page), r);
      method = "Texte du PDF";
    }
    if (!words.length) {
      if (opt.engine === "texte") throw new Error("Aucun texte dans cette zone (PDF scanné ?). Passez le moteur sur « Auto » ou « OCR ».");
      words = await ocrWords(doc, r);
      method = "OCR (" + opt.lang + ")";
    }
    if (!words.length) throw new Error("Rien n'a été reconnu dans cette zone.");
    const lowConf = words.filter((w) => w.conf != null && w.conf < 70).length;
    const data = state.mode === "tableau" ? buildTable(words) : [[wordsToText(words)]];
    return { data, method, lowConf };
  }

  /** Chaînes -> valeurs Excel. textMode : tout en texte ; pct : cellules à formater en %. */
  function toExcelValues(data) {
    const values = [], pct = [];
    let nums = 0, sum = 0;
    const width = Math.max(1, ...data.map((r) => r.length));
    data.forEach((row, i) => {
      const vr = [];
      for (let j = 0; j < width; j++) {
        const t = row[j] == null ? "" : String(row[j]);
        const n = opt.numbers ? parseNumber(t) : null;
        if (n) {
          vr.push(n.value); nums++; sum += n.value;
          if (n.percent) pct.push([i, j]);
        } else vr.push(t);
      }
      values.push(vr);
    });
    return { values, pct, textMode: !opt.numbers, nums, sum };
  }

  // ---------------------------------------------------------------- écriture dans Excel
  async function writeToExcel(conv, meta) {
    const rows = conv.values.length, cols = conv.values[0].length;
    return Excel.run(async (ctx) => {
      const sel = ctx.workbook.getSelectedRange();
      const start = sel.getCell(0, 0);
      const target = start.getResizedRange(rows - 1, cols - 1);
      const ws = start.worksheet;
      ws.load("name");
      if (conv.textMode) target.numberFormat = conv.values.map((r) => r.map(() => "@"));
      target.values = conv.values;
      conv.pct.forEach(([i, j]) => { target.getCell(i, j).numberFormat = [["0.00%"]]; });
      if (opt.highlight) target.format.fill.color = HIGHLIGHT;
      target.load("address");
      await ctx.sync();

      if (opt.log) {
        let log = ctx.workbook.worksheets.getItemOrNullObject(LOG_SHEET);
        await ctx.sync();
        if (log.isNullObject) {
          log = ctx.workbook.worksheets.add(LOG_SHEET);
          const h = log.getRange("A1:H1");
          h.values = [["Horodatage", "Feuille", "Plage", "Fichier", "Page", "Zone (x;y;l;h)", "Méthode", "Aperçu"]];
          h.format.font.bold = true;
        }
        const used = log.getUsedRange();
        used.load("rowCount");
        await ctx.sync();
        const r = meta.rect;
        const zone = [r.x, r.y, r.w, r.h].map((v) => v.toFixed(1)).join(";");
        const apercu = conv.values.flat().filter((v) => v !== "").slice(0, 6).join(" | ").slice(0, 200);
        const now = new Date();
        const excelDate = (now.getTime() - now.getTimezoneOffset() * 60000) / 86400000 + 25569;
        // Adresse et zone gardées en texte (pas de conversion automatique), date lisible
        log.getRangeByIndexes(used.rowCount, 2, 1, 1).numberFormat = [["@"]];
        log.getRangeByIndexes(used.rowCount, 5, 1, 1).numberFormat = [["@"]];
        log.getRangeByIndexes(used.rowCount, 0, 1, 1).numberFormat = [["dd/mm/yyyy hh:mm:ss"]];
        log.getRangeByIndexes(used.rowCount, 0, 1, 8).values =
          [[excelDate, ws.name, target.address.split("!").pop(), meta.file, meta.page, zone, meta.method, apercu]];
        await ctx.sync();
      }

      if (opt.moveDown && state.mode === "valeur") start.getOffsetRange(1, 0).select();
      await ctx.sync();
      return target.address;
    });
  }

  // ---------------------------------------------------------------- action principale
  async function extractAndWrite() {
    if (!state.sel || state.busy) return;
    state.busy = true; updateButtons();
    const meta = { file: state.current, page: state.page, rect: { ...state.sel } };
    try {
      const res = await extractSelection();
      meta.method = res.method;
      const conv = toExcelValues(res.data);
      showPreview(conv);
      if (state.inExcel) {
        const addr = await writeToExcel(conv, meta);
        let msg = `${res.method} → ${addr.split("!").pop()} (${conv.values.length}×${conv.values[0].length})`;
        if (res.lowConf) msg += ` · ${res.lowConf} mot(s) peu sûr(s), à vérifier`;
        setStatus(msg, "ok");
      } else {
        setStatus(`${res.method} · aperçu seulement (le volet n'est pas ouvert dans Excel)`, "ok");
      }
    } catch (e) {
      console.error(e);
      setStatus(e.message || String(e), "err");
    } finally {
      state.busy = false; updateButtons();
    }
  }

  function showPreview(conv) {
    const p = $("preview");
    const esc = (s) => String(s).replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));
    const fmt = (v) => typeof v === "number" ? v.toLocaleString("fr-FR", { maximumFractionDigits: 10 }) : esc(v);
    let html = "<table>";
    conv.values.slice(0, 50).forEach((r) => {
      html += "<tr>" + r.map((v) => `<td class="${typeof v === "number" ? "num" : ""}">${fmt(v)}</td>`).join("") + "</tr>";
    });
    html += "</table>";
    if (conv.nums > 1) html += `<div class="sum">${conv.nums} nombres · somme = ${fmt(Math.round(conv.sum * 100) / 100)}</div>`;
    p.innerHTML = html;
    p.hidden = false;
  }

  // ---------------------------------------------------------------- « Voir la source »
  function colToIndex(col) { let n = 0; for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }
  function parseAddress(a) {
    const m = String(a).replace(/\$/g, "").match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
    if (!m) return null;
    const c0 = colToIndex(m[1]), r0 = +m[2] - 1;
    const c1 = m[3] ? colToIndex(m[3]) : c0, r1 = m[4] ? +m[4] - 1 : r0;
    return { r0: Math.min(r0, r1), r1: Math.max(r0, r1), c0: Math.min(c0, c1), c1: Math.max(c0, c1) };
  }

  async function showSource() {
    if (!state.inExcel) { setStatus("Disponible uniquement dans Excel.", "err"); return; }
    try {
      const found = await Excel.run(async (ctx) => {
        const cell = ctx.workbook.getSelectedRange().getCell(0, 0);
        cell.load("address,rowIndex,columnIndex");
        const ws = cell.worksheet; ws.load("name");
        const log = ctx.workbook.worksheets.getItemOrNullObject(LOG_SHEET);
        await ctx.sync();
        if (log.isNullObject) return null;
        const used = log.getUsedRange(); used.load("values");
        await ctx.sync();
        const rows = used.values;
        for (let i = rows.length - 1; i >= 1; i--) {
          const [, sheet, addr, file, page, zone] = rows[i];
          if (sheet !== ws.name) continue;
          const a = parseAddress(addr);
          if (a && cell.rowIndex >= a.r0 && cell.rowIndex <= a.r1 && cell.columnIndex >= a.c0 && cell.columnIndex <= a.c1) {
            const [x, y, w, h] = String(zone).split(";").map(Number);
            return { file, page: +page, rect: { x, y, w, h } };
          }
        }
        return null;
      });
      if (!found) { setStatus("Aucune source enregistrée pour cette cellule.", "err"); return; }
      if (!state.docs.has(found.file)) {
        setStatus(`Source : « ${found.file} », page ${found.page}. Ouvrez ce fichier puis recliquez sur « Voir la source ».`, "err");
        return;
      }
      if (state.current !== found.file) await showDoc(found.file, found.page, true);
      else if (state.page !== found.page) await goToPage(found.page);
      hideBox("selBox"); state.sel = null; updateButtons();
      drawBox("srcBox", found.rect);
      $("srcBox").scrollIntoView({ block: "center", inline: "center", behavior: "smooth" });
      setStatus(`Source : « ${found.file} », page ${found.page}.`, "ok");
    } catch (e) {
      console.error(e);
      setStatus(e.message || String(e), "err");
    }
  }

  // ---------------------------------------------------------------- interface
  function setMode(m) {
    state.mode = m === "tableau" ? "tableau" : "valeur";
    document.querySelectorAll(".seg-btn").forEach((b) => b.classList.toggle("active", b.dataset.mode === state.mode));
  }

  function setupUi() {
    $("fileInput").addEventListener("change", (e) => { openFiles([...e.target.files]); e.target.value = ""; });
    $("docSelect").addEventListener("change", (e) => { if (e.target.value) showDoc(e.target.value, 1); });
    $("prevPage").addEventListener("click", () => goToPage(state.page - 1));
    $("nextPage").addEventListener("click", () => goToPage(state.page + 1));
    $("pageInput").addEventListener("change", (e) => goToPage(+e.target.value));
    const zoomTo = (z) => { state.zoom = Math.min(6, Math.max(0.25, z)); render(); };
    $("zoomIn").addEventListener("click", () => zoomTo(state.zoom * 1.25));
    $("zoomOut").addEventListener("click", () => zoomTo(state.zoom / 1.25));
    $("zoomFit").addEventListener("click", () => zoomTo(1));
    document.querySelectorAll(".seg-btn").forEach((b) => b.addEventListener("click", () => { setMode(b.dataset.mode); saveOptions(); }));
    $("toggleOptions").addEventListener("click", () => {
      const o = $("options"); o.hidden = !o.hidden;
      $("toggleOptions").setAttribute("aria-expanded", String(!o.hidden));
      $("toggleOptions").textContent = o.hidden ? "Options ▾" : "Options ▴";
    });
    OPT_IDS.forEach((id) => $(id).addEventListener("change", saveOptions));
    $("extractBtn").addEventListener("click", extractAndWrite);
    $("sourceBtn").addEventListener("click", showSource);

    // glisser-déposer
    const v = $("viewer");
    v.addEventListener("dragover", (e) => { e.preventDefault(); v.classList.add("dragover"); });
    v.addEventListener("dragleave", () => v.classList.remove("dragover"));
    v.addEventListener("drop", (e) => { e.preventDefault(); v.classList.remove("dragover"); openFiles([...e.dataTransfer.files]); });

    // Ctrl + molette = zoom ; Entrée = extraire
    v.addEventListener("wheel", (e) => { if (e.ctrlKey && state.current) { e.preventDefault(); zoomTo(state.zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1)); } }, { passive: false });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Enter" && state.sel && document.activeElement.tagName !== "INPUT" && document.activeElement.tagName !== "SELECT") extractAndWrite();
      if (e.key === "PageDown") goToPage(state.page + 1);
      if (e.key === "PageUp") goToPage(state.page - 1);
    });
    let t;
    window.addEventListener("resize", () => { clearTimeout(t); t = setTimeout(() => state.current && render(), 150); });

    setupSelection();
    loadOptions();
  }

  // Exposé pour les tests
  window.ExtracteurPdf = { parseNumber, buildTable, wordsToText, state, openFiles, extractSelection, extractAndWrite, toExcelValues };

  setupUi();
  if (window.Office && Office.onReady) {
    Office.onReady((info) => {
      state.inExcel = !!(info && info.host === Office.HostType.Excel);
      if (!state.inExcel) setStatus("Aperçu hors Excel : l'extraction fonctionne, mais rien n'est écrit dans un classeur.");
    });
  } else {
    setStatus("Aperçu hors Excel : l'extraction fonctionne, mais rien n'est écrit dans un classeur.");
  }
})();
