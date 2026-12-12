/* Extracteur PDF pour Excel — v1.1
 * Tout le traitement se fait dans le volet : les documents ne sont envoyés nulle part.
 * - PDF natif : on lit le texte du PDF (pdf.js)
 * - PDF scanné / image : OCR local (tesseract.js)
 * - Traçabilité : chaque document utilisé est copié DANS le classeur (partie XML cachée),
 *   et cliquer sur une cellule extraite rouvre le document à la bonne zone.
 * - Sécurité : chaque fichier externe (jsDelivr) est vérifié par son empreinte SHA avant usage.
 */
(function () {
  "use strict";

  // ---------------------------------------------------------------- constantes
  const $ = (id) => document.getElementById(id);
  const LOG_SHEET = "Sources_PDF";
  const LOG_HEADERS = ["Horodatage", "Feuille", "Plage", "Fichier", "Page", "Zone (x;y;l;h)", "Méthode", "Aperçu", "ID document", "Lien"];
  const HIGHLIGHT = "#E2F0D9";
  const XML_NS = "urn:extracteur-pdf:document";
  const INDEX_KEY = "extracteurPdf.documents";
  const MAX_EMBED = 30 * 1024 * 1024; // au-delà, on ne copie pas le document dans le classeur

  // Fichiers externes, épinglés par version ET par empreinte SHA-256 : un fichier modifié est refusé.
  const CDN = "https://cdn.jsdelivr.net/npm/";
  const EXT = {
    pdfWorker: { url: CDN + "pdfjs-dist@3.11.174/build/pdf.worker.min.js", sha: "feabdf309770ed24bba31a5467836cdc8cf639c705af27d52b585b041bb8527b" },
    tessWorker: { url: CDN + "tesseract.js@5.1.1/dist/worker.min.js", sha: "aca1229639fc9907d86f96e825955a2b7c5716d17f3bc3acd71f9c7ab66181fc" },
    coreSimd: { url: CDN + "tesseract.js-core@5.1.1/tesseract-core-simd-lstm.wasm.js", sha: "ce20eda9533cbed1e6c2b4276fbae1e0adc61b6754b5513084be601787b457cf" },
    core: { url: CDN + "tesseract.js-core@5.1.1/tesseract-core-lstm.wasm.js", sha: "8f04aa0cc81e7bde33f80e92fa01a7a665f0b4884d098acf5de9c7104a11dfaa" },
    fra: { url: CDN + "@tesseract.js-data/fra@1.0.0/4.0.0_best_int/fra.traineddata.gz", sha: "d611139672b3752c7097e671e4a1d9209dfd37f2aeb081ef6487fba3351e9255" },
    eng: { url: CDN + "@tesseract.js-data/eng@1.0.0/4.0.0_best_int/eng.traineddata.gz", sha: "45b4cb346724ac1774f1c36f42f182b887bcdb28ebe63e6fff90ac41f3fcff91" },
  };

  const state = {
    docs: new Map(),      // id (SHA-256 du fichier) -> { name, kind, mime, bytes, pdf?, img?, pageCount }
    embedded: new Map(),  // id -> { name, partId, size } : documents copiés dans le classeur
    current: null,        // id du document affiché
    page: 1,
    zoom: 1,
    fitScale: 1,
    scale: 1,
    mode: "valeur",
    sel: null,            // {x, y, w, h} en unités page (pt pour un PDF, px pour une image)
    renderTask: null,
    textCache: new Map(),
    ocrWorkers: new Map(),
    busy: false,
    inExcel: false,
    drawing: false,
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
    get embed() { return $("optEmbed").checked; },
    get followSource() { return $("optFollow").checked; },
  };

  const OPT_IDS = ["engine", "ocrLang", "optAuto", "optNumbers", "optHighlight", "optMoveDown", "optLog", "optEmbed", "optFollow"];
  function loadOptions() {
    try {
      const saved = JSON.parse(localStorage.getItem("extracteurPdf.options") || "{}");
      OPT_IDS.forEach((id) => {
        if (!(id in saved)) return;
        const el = $(id);
        if (el.type === "checkbox") el.checked = !!saved[id]; else el.value = saved[id];
      });
      if (saved.mode) setMode(saved.mode);
    } catch (e) { /* stockage indisponible */ }
  }
  function saveOptions() {
    try {
      const o = { mode: state.mode };
      OPT_IDS.forEach((id) => { const el = $(id); o[id] = el.type === "checkbox" ? el.checked : el.value; });
      localStorage.setItem("extracteurPdf.options", JSON.stringify(o));
    } catch (e) { /* rien */ }
  }

  // ---------------------------------------------------------------- empreintes & chargement vérifié
  async function sha256Hex(buf) {
    const d = await crypto.subtle.digest("SHA-256", buf);
    return [...new Uint8Array(d)].map((b) => b.toString(16).padStart(2, "0")).join("");
  }
  const verifiedCache = new Map();
  function fetchVerified(key) {
    if (!verifiedCache.has(key)) {
      const p = (async () => {
        const { url, sha } = EXT[key];
        const r = await fetch(url);
        if (!r.ok) throw new Error(`Téléchargement impossible (${r.status}) : ${url}`);
        const buf = await r.arrayBuffer();
        if ((await sha256Hex(buf)) !== sha) throw new Error("Sécurité : un fichier externe a été modifié, il a été bloqué (" + url.split("/").pop() + ").");
        return buf;
      })();
      p.catch(() => verifiedCache.delete(key));
      verifiedCache.set(key, p);
    }
    return verifiedCache.get(key);
  }
  async function verifiedBlobUrl(key) {
    const buf = await fetchVerified(key);
    return URL.createObjectURL(new Blob([buf], { type: "text/javascript" }));
  }

  // pdf.js : le worker n'est lancé qu'après vérification de son empreinte
  const pdfReady = verifiedBlobUrl("pdfWorker").then((u) => { pdfjsLib.GlobalWorkerOptions.workerSrc = u; });

  function hasSimd() {
    try {
      return WebAssembly.validate(new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0, 1, 5, 1, 96, 0, 1, 123, 3, 2, 1, 0, 10, 10, 1, 8, 0, 65, 0, 253, 15, 253, 98, 11]));
    } catch (e) { return false; }
  }

  // Les modèles de langue vérifiés sont déposés dans le cache que tesseract lit (IndexedDB « keyval-store »)
  function idbSet(key, value) {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open("keyval-store");
      req.onupgradeneeded = () => req.result.createObjectStore("keyval");
      req.onerror = () => reject(req.error);
      req.onsuccess = () => {
        const db = req.result;
        const tx = db.transaction("keyval", "readwrite");
        tx.objectStore("keyval").put(value, key);
        tx.oncomplete = () => { db.close(); resolve(); };
        tx.onerror = () => { db.close(); reject(tx.error); };
      };
    });
  }

  // ---------------------------------------------------------------- nombres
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
      const dec = lastDot > lastComma ? "." : ",";
      const thou = dec === "." ? "," : ".";
      normalized = s.split(thou).join("").replace(dec, ".");
    } else if (lastComma >= 0) {
      const parts = s.split(",");
      normalized = parts.length > 2 ? parts.join("") : s.replace(",", ".");
    } else if (lastDot >= 0) {
      const parts = s.split(".");
      if (parts.length > 2) normalized = parts.join("");
      else if (parts[1].length === 3 && parts[0] !== "0" && parts[0] !== "") normalized = parts.join("");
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
  function buildTable(words) {
    const lines = groupLines(words);
    if (!lines.length) return [];
    const rows = lines.map((l) => lineSegments(l, 0.75));
    const counts = new Map();
    rows.forEach((r) => counts.set(r.length, (counts.get(r.length) || 0) + 1));
    let modeCount = 1, modeFreq = 0;
    for (const [c, f] of counts) if (c > 1 && (f > modeFreq || (f === modeFreq && c > modeCount))) { modeCount = c; modeFreq = f; }
    if (modeCount === 1) return rows.map((r) => [r.map((s) => s.text).join(" ")]);
    const ref = rows.filter((r) => r.length === modeCount).flat().map((s) => [s.x0, s.x1]).sort((a, b) => a[0] - b[0]);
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
  function wordsToText(words) {
    return groupLines(words).map((l) => lineSegments(l, 0.75).map((s) => s.text).join("  ")).join(" ").replace(/\s+/g, " ").trim();
  }

  // ---------------------------------------------------------------- documents
  function isPdf(name, mime) { return /\.pdf$/i.test(name) || mime === "application/pdf"; }
  function isImage(name, mime) { return (mime || "").startsWith("image/") || /\.(png|jpe?g|bmp|gif|webp|tiff?)$/i.test(name); }

  /** Charge un document en mémoire à partir de ses octets ; renvoie son id. */
  async function loadDocBytes(name, mime, bytes, knownId) {
    const id = knownId || await sha256Hex(bytes);
    if (state.docs.has(id)) return id;
    let entry;
    if (isPdf(name, mime)) {
      await pdfReady;
      const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(bytes.slice(0)) }).promise;
      entry = { kind: "pdf", pdf, pageCount: pdf.numPages };
    } else if (isImage(name, mime)) {
      const img = await loadImage(new Blob([bytes], { type: mime || "image/png" }));
      entry = { kind: "image", img, pageCount: 1 };
    } else throw new Error("format non pris en charge");
    Object.assign(entry, { name, mime: mime || (isPdf(name, mime) ? "application/pdf" : "image/png"), bytes });
    state.docs.set(id, entry);
    return id;
  }

  async function openFiles(files) {
    for (const file of files) {
      try {
        setStatus(`Ouverture de « ${file.name} »…`);
        const bytes = await file.arrayBuffer();
        const id = await loadDocBytes(file.name, file.type, bytes);
        refreshDocSelect();
        await showDoc(id, 1);
        const d = state.docs.get(id);
        setStatus(`« ${file.name} » ouvert (${d.pageCount} page${d.pageCount > 1 ? "s" : ""}). Encadrez une zone.`, "ok");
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
    const ids = new Set([...state.docs.keys(), ...state.embedded.keys()]);
    if (!ids.size) { sel.innerHTML = '<option value="">Aucun document</option>'; return; }
    if (!state.current) {
      const o = document.createElement("option");
      o.value = ""; o.textContent = "Choisir un document…";
      sel.appendChild(o);
    }
    for (const id of ids) {
      const name = (state.docs.get(id) || state.embedded.get(id)).name;
      const o = document.createElement("option");
      o.value = id;
      o.textContent = name + (state.embedded.has(id) ? "  📎" : "");
      o.title = state.embedded.has(id) ? "Copié dans ce classeur" : "Pas encore copié dans le classeur";
      sel.appendChild(o);
    }
    if (state.current) sel.value = state.current;
    updateEmbedInfo();
  }

  async function ensureDocLoaded(id) {
    if (state.docs.has(id)) return true;
    const e = state.embedded.get(id);
    if (!e) return false;
    setStatus(`Chargement de « ${e.name} » depuis le classeur…`);
    const bytes = await readEmbedded(e.partId);
    await loadDocBytes(e.name, e.mime, bytes, id);
    return true;
  }

  async function showDoc(id, page, keepZoom) {
    if (!(await ensureDocLoaded(id))) return false;
    state.current = id;
    state.sel = null;
    refreshDocSelect();
    $("empty").hidden = true;
    $("pageWrap").hidden = false;
    if (!keepZoom) state.zoom = 1;
    await goToPage(page || 1);
    return true;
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
    const a = state.activeSnip;
    if (a && a.id === state.current && a.page === state.page) drawBox("srcBox", a.rect);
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
      if (e.button !== 0 || !state.current || state.busy) return;
      ov.setPointerCapture(e.pointerId);
      start = pos(e);
      state.drawing = true;
      setActiveSnip(null);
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
      state.drawing = false;
      if (!state.sel || state.sel.w * state.scale < 4 || state.sel.h * state.scale < 4) {
        state.sel = null; hideBox("selBox"); updateButtons(); return;
      }
      updateButtons();
      if (opt.auto) extractAndWrite();
    };
    ov.addEventListener("pointerup", end);
    ov.addEventListener("pointercancel", end);

    // Poignées du cadre orange : ajuster la zone d'un snip existant
    let drag = null;
    document.querySelectorAll("#srcBox .h").forEach((h) => {
      h.addEventListener("pointerdown", (e) => {
        if (e.button !== 0 || !state.activeSnip || state.busy) return;
        e.stopPropagation(); e.preventDefault();
        h.setPointerCapture(e.pointerId);
        drag = { dir: h.dataset.h, p0: pos(e), r0: { ...state.activeSnip.rect }, r: { ...state.activeSnip.rect } };
        state.resizing = true;
      });
      h.addEventListener("pointermove", (e) => {
        if (!drag) return;
        const p = pos(e), dx = p.x - drag.p0.x, dy = p.y - drag.p0.y, r0 = drag.r0;
        let x0 = r0.x, y0 = r0.y, x1 = r0.x + r0.w, y1 = r0.y + r0.h;
        if (drag.dir.includes("w")) x0 += dx;
        if (drag.dir.includes("e")) x1 += dx;
        if (drag.dir.includes("n")) y0 += dy;
        if (drag.dir.includes("s")) y1 += dy;
        if (drag.dir === "m") { x0 += dx; x1 += dx; y0 += dy; y1 += dy; }
        const min = 3 / state.scale;
        drag.r = { x: Math.min(x0, x1), y: Math.min(y0, y1), w: Math.max(min, Math.abs(x1 - x0)), h: Math.max(min, Math.abs(y1 - y0)) };
        drawBox("srcBox", drag.r);
      });
      const stop = () => {
        if (!drag) return;
        const d = drag; drag = null; state.resizing = false;
        const moved = Math.abs(d.r.x - d.r0.x) + Math.abs(d.r.y - d.r0.y) + Math.abs(d.r.w - d.r0.w) + Math.abs(d.r.h - d.r0.h);
        if (moved * state.scale < 2) { drawBox("srcBox", d.r0); return; }
        runSnip(d.r, state.activeSnip);
      };
      h.addEventListener("pointerup", stop);
      h.addEventListener("pointercancel", stop);
    });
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
      const str = it.str;
      const re = /\S+/g; // mot par mot : les mots proches sont regroupés ensuite (lineSegments)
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
      if (cx >= r.x && cx <= r.x + r.w) return true;
      const ov = Math.min(w.x1, r.x + r.w) - Math.max(w.x0, r.x);
      return ov > 0.66 * (w.x1 - w.x0);
    });
  }

  // ---------------------------------------------------------------- extraction : OCR local (fichiers vérifiés)
  function getOcrWorker(lang) {
    if (!state.ocrWorkers.has(lang)) {
      const p = (async () => {
        const langs = lang.split("+");
        const [workerUrl, coreUrl] = await Promise.all([
          verifiedBlobUrl("tessWorker"),
          verifiedBlobUrl(hasSimd() ? "coreSimd" : "core"),
        ]);
        for (const l of langs) await idbSet("extracteur-verifie/" + l + ".traineddata", new Uint8Array(await fetchVerified(l)));
        const w = await Tesseract.createWorker(lang, 1, {
          workerPath: workerUrl,
          workerBlobURL: false,
          corePath: coreUrl + "#.js",           // « .js » final : le moteur charge ce fichier précis
          cachePath: "extracteur-verifie",
          cacheMethod: "readOnly",              // uniquement les modèles vérifiés déposés ci-dessus
          langPath: "https://modele-non-verifie.invalid",
        });
        await w.setParameters({ preserve_interword_spaces: "1", user_defined_dpi: "300" });
        return w;
      })();
      p.catch(() => state.ocrWorkers.delete(lang));
      state.ocrWorkers.set(lang, p);
    }
    return state.ocrWorkers.get(lang);
  }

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
      s = Math.min(4, Math.max(1, 1200 / Math.max(r.w, 1)));
      c.width = Math.ceil(r.w * s); c.height = Math.ceil(r.h * s);
      const ctx = c.getContext("2d");
      ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, c.width, c.height);
      ctx.imageSmoothingQuality = "high";
      ctx.drawImage(doc.img, r.x, r.y, r.w, r.h, 0, 0, c.width, c.height);
    }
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
    setStatus("OCR en cours… (la première fois, chargement et vérification du moteur : quelques secondes)");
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

  // ---------------------------------------------------------------- documents copiés dans le classeur
  function b64FromBytes(bytes) {
    const u8 = new Uint8Array(bytes);
    let s = "";
    for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000));
    return btoa(s);
  }
  function bytesFromB64(b64) {
    const s = atob(b64);
    const u8 = new Uint8Array(s.length);
    for (let i = 0; i < s.length; i++) u8[i] = s.charCodeAt(i);
    return u8.buffer;
  }
  const xmlAttr = (s) => String(s).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

  /** Lit l'index des documents copiés dans le classeur, et le reconstruit depuis les parties XML si besoin. */
  async function loadEmbeddedIndex() {
    if (!state.inExcel) return;
    try {
      await Excel.run(async (ctx) => {
        const s = ctx.workbook.settings.getItemOrNullObject(INDEX_KEY);
        s.load("value");
        const parts = ctx.workbook.customXmlParts.getByNamespace(XML_NS);
        parts.load("items/id");
        await ctx.sync();
        state.embedded = new Map();
        if (!s.isNullObject && s.value) {
          const idx = typeof s.value === "string" ? JSON.parse(s.value) : s.value;
          for (const [id, e] of Object.entries(idx)) state.embedded.set(id, e);
        }
        // Parties présentes dans le classeur mais absentes de l'index : on relit leur en-tête
        const known = new Set([...state.embedded.values()].map((e) => e.partId));
        const missing = parts.items.filter((p) => !known.has(p.id));
        if (missing.length) {
          const xmls = missing.map((p) => p.getXml());
          await ctx.sync();
          missing.forEach((p, i) => {
            const head = xmls[i].value.slice(0, 1000);
            const attr = (n) => { const m = head.match(new RegExp(n + '="([^"]*)"')); return m ? m[1].replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&") : ""; };
            const id = attr("id");
            if (id) state.embedded.set(id, { name: attr("name") || "document", mime: attr("mime"), partId: p.id, size: Math.round(xmls[i].value.length * 0.74) });
          });
          await saveEmbeddedIndex(ctx);
          await ctx.sync();
        }
      });
    } catch (e) { console.error(e); }
    refreshDocSelect();
  }

  async function saveEmbeddedIndex(ctx) {
    const obj = Object.fromEntries(state.embedded);
    ctx.workbook.settings.add(INDEX_KEY, JSON.stringify(obj));
  }

  /** Copie le document dans le classeur s'il n'y est pas déjà. */
  async function embedDocIfNeeded(id) {
    if (!state.inExcel || !opt.embed || state.embedded.has(id)) return "";
    const d = state.docs.get(id);
    if (!d || !d.bytes) return "";
    if (d.bytes.byteLength > MAX_EMBED) return ` · document trop lourd (${Math.round(d.bytes.byteLength / 1048576)} Mo) pour être copié dans le classeur`;
    const xml = `<doc xmlns="${XML_NS}" id="${id}" name="${xmlAttr(d.name)}" mime="${xmlAttr(d.mime)}">${b64FromBytes(d.bytes)}</doc>`;
    await Excel.run(async (ctx) => {
      const part = ctx.workbook.customXmlParts.add(xml);
      part.load("id");
      await ctx.sync();
      state.embedded.set(id, { name: d.name, mime: d.mime, partId: part.id, size: d.bytes.byteLength });
      await saveEmbeddedIndex(ctx);
      await ctx.sync();
    });
    refreshDocSelect();
    return " · document copié dans le classeur 📎";
  }

  async function readEmbedded(partId) {
    return Excel.run(async (ctx) => {
      const part = ctx.workbook.customXmlParts.getItem(partId);
      const xml = part.getXml();
      await ctx.sync();
      const s = xml.value;
      const a = s.indexOf(">", s.indexOf("<doc")) + 1, b = s.lastIndexOf("</doc>");
      return bytesFromB64(s.slice(a, b).replace(/\s+/g, ""));
    });
  }

  async function removeEmbeddedDocs() {
    if (!state.inExcel) return;
    const n = state.embedded.size;
    await Excel.run(async (ctx) => {
      const parts = ctx.workbook.customXmlParts.getByNamespace(XML_NS);
      parts.load("items/id");
      await ctx.sync();
      parts.items.forEach((p) => p.delete());
      const s = ctx.workbook.settings.getItemOrNullObject(INDEX_KEY);
      await ctx.sync();
      if (!s.isNullObject) s.delete();
      await ctx.sync();
    });
    state.embedded = new Map();
    refreshDocSelect();
    setStatus(`${n} document(s) retiré(s) du classeur. Le journal « Sources_PDF » est conservé. Pensez à enregistrer.`, "ok");
  }

  function updateEmbedInfo() {
    const el = $("embedInfo");
    if (!el) return;
    const n = state.embedded.size;
    const size = [...state.embedded.values()].reduce((s, e) => s + (e.size || 0), 0);
    el.textContent = n ? `${n} document(s) dans ce classeur (${(size * 1.37 / 1048576).toFixed(1).replace(".", ",")} Mo environ)` : "Aucun document copié dans ce classeur.";
    $("removeDocs").disabled = !n;
  }

  /** Demande à Excel de rouvrir le volet avec ce classeur.
   *  Même magasin de réglages que l'index : on passe par la même API pour ne rien écraser. */
  async function enableAutoOpen(ctx) {
    const k = "Office.AutoShowTaskpaneWithDocument";
    const s = ctx.workbook.settings.getItemOrNullObject(k);
    s.load("value");
    await ctx.sync();
    if (s.isNullObject || s.value !== true) ctx.workbook.settings.add(k, true);
  }

  // ---------------------------------------------------------------- liens snip ↔ cellule (noms Excel)
  // Chaque snip est un nom Excel caché « EPDF_… » qui pointe vers les cellules remplies.
  // Excel met à jour ce nom quand on déplace (couper/coller, glisser) ou insère des lignes/colonnes.
  const LINK_PREFIX = "EPDF_";
  function newLinkName() {
    return LINK_PREFIX + Date.now().toString(36).toUpperCase() + Math.floor(Math.random() * 46656).toString(36).toUpperCase();
  }
  function parseSheetAddress(addr) {
    const i = addr.lastIndexOf("!");
    let sheet = addr.slice(0, i);
    if (sheet.startsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
    return { sheet, local: addr.slice(i + 1) };
  }
  function quoteSheet(name) { return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : "'" + name.replace(/'/g, "''") + "'"; }
  function zoneToStr(r) { return [r.x, r.y, r.w, r.h].map((v) => v.toFixed(1)).join(";"); }
  function strToZone(s) { const [x, y, w, h] = String(s).split(";").map(Number); return { x, y, w, h }; }

  /** Charge tous les liens du classeur avec la position actuelle de leurs cellules. */
  async function loadLinks(ctx) {
    const names = ctx.workbook.names;
    names.load("items/name,items/comment");
    await ctx.sync();
    const items = names.items.filter((n) => n.name.startsWith(LINK_PREFIX));
    const ranges = items.map((n) => { const r = n.getRangeOrNullObject(); r.load("address,rowIndex,columnIndex,rowCount,columnCount"); return r; });
    if (items.length) await ctx.sync();
    const out = [];
    items.forEach((n, i) => {
      const r = ranges[i];
      let meta = null;
      try { meta = JSON.parse(n.comment); } catch (e) { /* commentaire illisible */ }
      if (r.isNullObject || !meta) { out.push({ item: n, name: n.name, broken: true }); return; }
      const { sheet } = parseSheetAddress(r.address);
      out.push({ item: n, name: n.name, meta, sheet, address: r.address,
        r0: r.rowIndex, c0: r.columnIndex, r1: r.rowIndex + r.rowCount - 1, c1: r.columnIndex + r.columnCount - 1 });
    });
    return out;
  }

  /** Cherche le snip de la cellule active : d'abord les liens, sinon (anciens snips) le journal. */
  async function findSnipOfActiveCell() {
    return Excel.run(async (ctx) => {
      const cell = ctx.workbook.getSelectedRange().getCell(0, 0);
      cell.load("rowIndex,columnIndex,values");
      const ws = cell.worksheet; ws.load("name");
      await ctx.sync();
      if (ws.name === LOG_SHEET) return null;
      const v = cell.values[0][0];
      if (v === "" || v === null) return null; // cellule vidée : plus de snip
      const links = await loadLinks(ctx);
      const hit = links.filter((l) => !l.broken && l.sheet === ws.name && cell.rowIndex >= l.r0 && cell.rowIndex <= l.r1 && cell.columnIndex >= l.c0 && cell.columnIndex <= l.c1).pop();
      if (hit) {
        const m = hit.meta;
        return { link: hit.name, id: m.d || "", name: m.f || "", page: +m.p || 1, rect: strToZone(m.z), address: hit.address };
      }
      // Anciens snips (avant les liens) : journal, lignes sans lien uniquement
      const log = ctx.workbook.worksheets.getItemOrNullObject(LOG_SHEET);
      await ctx.sync();
      if (log.isNullObject) return null;
      const used = log.getUsedRange(); used.load("values");
      await ctx.sync();
      const rows = used.values;
      for (let i = rows.length - 1; i >= 1; i--) {
        const [, sheet, addr, file, page, zone, , , docId, link] = rows[i];
        if (link || sheet !== ws.name) continue;
        const a = parseAddress(addr);
        if (a && cell.rowIndex >= a.r0 && cell.rowIndex <= a.r1 && cell.columnIndex >= a.c0 && cell.columnIndex <= a.c1) {
          return { link: "", legacyRow: i, id: docId ? String(docId) : "", name: String(file), page: +page, rect: strToZone(zone), address: quoteSheet(sheet) + "!" + addr };
        }
      }
      return null;
    });
  }

  // ---------------------------------------------------------------- écriture dans Excel
  /** Écrit un snip. anchor : adresse « Feuille!A1 » où écrire (ajustement) ; sinon la cellule active.
   *  replace : nom du lien à remplacer (ajustement d'un snip existant). */
  async function writeToExcel(conv, meta, anchor, replace) {
    const rows = conv.values.length, cols = conv.values[0].length;
    return Excel.run(async (ctx) => {
      let start;
      if (anchor) {
        const { sheet, local } = parseSheetAddress(anchor);
        start = ctx.workbook.worksheets.getItem(sheet).getRange(local).getCell(0, 0);
      } else start = ctx.workbook.getSelectedRange().getCell(0, 0);
      const ws = start.worksheet;
      ws.load("name");
      const target = start.getResizedRange(rows - 1, cols - 1);
      target.load("address,rowIndex,columnIndex,rowCount,columnCount");
      const links = await loadLinks(ctx);
      await ctx.sync();
      const t = { r0: target.rowIndex, c0: target.columnIndex, r1: target.rowIndex + target.rowCount - 1, c1: target.columnIndex + target.columnCount - 1 };
      // Ancien contenu du snip ajusté effacé ; liens qui chevauchent la nouvelle zone retirés
      for (const l of links) {
        if (l.name === replace && !l.broken) {
          const old = l.item.getRange();
          old.clear("Contents"); old.format.fill.clear();
          l.item.delete();
        } else if (!l.broken && l.sheet === ws.name && !(l.r1 < t.r0 || l.r0 > t.r1 || l.c1 < t.c0 || l.c0 > t.c1)) {
          l.item.delete();
        }
      }
      if (conv.textMode) target.numberFormat = conv.values.map((r) => r.map(() => "@"));
      target.values = conv.values;
      conv.pct.forEach(([i, j]) => { target.getCell(i, j).numberFormat = [["0.00%"]]; });
      if (opt.highlight) target.format.fill.color = HIGHLIGHT;
      const linkName = replace || newLinkName();
      const comment = JSON.stringify({ d: meta.id, p: meta.page, z: zoneToStr(meta.rect), f: meta.name.slice(0, 80) });
      const nm = ctx.workbook.names.add(linkName, target, comment);
      try { nm.visible = false; } catch (e) { /* propriété non modifiable sur cette version */ }
      await ctx.sync();

      if (opt.log) {
        let log = ctx.workbook.worksheets.getItemOrNullObject(LOG_SHEET);
        await ctx.sync();
        if (log.isNullObject) {
          log = ctx.workbook.worksheets.add(LOG_SHEET);
          const h = log.getRange("A1:J1");
          h.values = [LOG_HEADERS];
          h.format.font.bold = true;
        } else {
          const hdr = log.getRange("I1:J1"); hdr.load("values"); await ctx.sync();
          if (hdr.values[0][0] !== LOG_HEADERS[8] || hdr.values[0][1] !== LOG_HEADERS[9]) { hdr.values = [[LOG_HEADERS[8], LOG_HEADERS[9]]]; hdr.format.font.bold = true; }
        }
        const used = log.getUsedRange();
        used.load("rowCount");
        await ctx.sync();
        const apercu = conv.values.flat().filter((v) => v !== "").slice(0, 6).join(" | ").slice(0, 200);
        const now = new Date();
        const excelDate = (now.getTime() - now.getTimezoneOffset() * 60000) / 86400000 + 25569;
        const row = used.rowCount;
        [2, 5, 8, 9].forEach((c) => { log.getRangeByIndexes(row, c, 1, 1).numberFormat = [["@"]]; });
        log.getRangeByIndexes(row, 0, 1, 1).numberFormat = [["dd/mm/yyyy hh:mm:ss"]];
        log.getRangeByIndexes(row, 0, 1, 10).values =
          [[excelDate, ws.name, target.address.split("!").pop(), meta.name, meta.page, zoneToStr(meta.rect), meta.method + (replace ? " (ajusté)" : ""), apercu, meta.id, linkName]];
        await enableAutoOpen(ctx);
        await ctx.sync();
      }
      if (!anchor && opt.moveDown && state.mode === "valeur") start.getOffsetRange(1, 0).select();
      await ctx.sync();
      return { address: target.address, link: linkName };
    });
  }

  /** Extrait la zone r du document affiché et l'écrit (nouveau snip, ou ajustement si snip fourni). */
  async function runSnip(r, snip) {
    if (state.busy) return;
    state.busy = true; updateButtons();
    const id = state.current;
    const meta = { id, name: state.docs.get(id).name, page: state.page, rect: { ...r } };
    const prevSel = state.sel;
    try {
      state.sel = r;
      const res = await extractSelection();
      meta.method = res.method;
      const conv = toExcelValues(res.data);
      showPreview(conv);
      if (state.inExcel) {
        if (!snip && opt.moveDown && state.mode === "valeur") state.ignoreSelectionUntil = Date.now() + 1200;
        const out = await writeToExcel(conv, meta, snip ? snip.address : null, snip ? snip.link : null);
        let msg = `${res.method} → ${out.address.split("!").pop()} (${conv.values.length}×${conv.values[0].length})` + (snip ? " · snip ajusté" : "");
        if (res.lowConf) msg += ` · ${res.lowConf} mot(s) peu sûr(s), à vérifier`;
        if (opt.log) {
          try { msg += await embedDocIfNeeded(id); }
          catch (e) { console.error(e); msg += " · copie du document dans le classeur impossible : " + (e.message || e); }
        }
        // Le snip devient « actif » : cadre orange ajustable avec les poignées
        setActiveSnip({ link: out.link, id, name: meta.name, page: meta.page, rect: meta.rect, address: out.address });
        state.sel = null; hideBox("selBox");
        setStatus(msg + (snip ? "" : " · ajustez le cadre avec les poignées si besoin"), "ok");
      } else {
        state.sel = prevSel;
        setStatus(`${res.method} · aperçu seulement (le volet n'est pas ouvert dans Excel)`, "ok");
      }
    } catch (e) {
      console.error(e);
      state.sel = snip ? null : prevSel;
      if (snip) drawBox("srcBox", snip.rect);
      setStatus(e.message || String(e), "err");
    } finally {
      state.busy = false; updateButtons();
    }
  }

  function extractAndWrite() { if (state.sel) return runSnip({ ...state.sel }, null); }

  function showPreview(conv) {
    const p = $("preview");
    const esc = (s) => String(s).replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));
    const fmt = (v) => typeof v === "number" ? v.toLocaleString("fr-FR", { maximumFractionDigits: 10 }) : esc(v);
    let html = "";
    if (conv.nums > 1) html += `<div class="sum">${conv.nums} nombres · somme = ${fmt(Math.round(conv.sum * 100) / 100)}</div>`;
    html += "<table>";
    conv.values.slice(0, 50).forEach((r) => {
      html += "<tr>" + r.map((v) => `<td class="${typeof v === "number" ? "num" : ""}">${fmt(v)}</td>`).join("") + "</tr>";
    });
    html += "</table>";
    p.innerHTML = html;
    p.hidden = false;
  }

  // ---------------------------------------------------------------- snip actif : affichage, suppression
  function colToIndex(col) { let n = 0; for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }
  function parseAddress(a) {
    const m = String(a).replace(/\$/g, "").match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
    if (!m) return null;
    const c0 = colToIndex(m[1]), r0 = +m[2] - 1;
    const c1 = m[3] ? colToIndex(m[3]) : c0, r1 = m[4] ? +m[4] - 1 : r0;
    return { r0: Math.min(r0, r1), r1: Math.max(r0, r1), c0: Math.min(c0, c1), c1: Math.max(c0, c1) };
  }

  function setActiveSnip(s) {
    state.activeSnip = s;
    if (s) { state.srcRect = { ...s.rect }; drawBox("srcBox", s.rect); }
    else hideBox("srcBox");
    $("deleteSnip").disabled = !s;
  }

  /** Affiche la source de la cellule active. quiet = déclenché par un simple clic. */
  async function showSource(quiet) {
    if (!state.inExcel) { if (!quiet) setStatus("Disponible uniquement dans Excel.", "err"); return false; }
    try {
      const found = await findSnipOfActiveCell();
      if (!found) {
        if (state.activeSnip) setActiveSnip(null);
        if (!quiet) setStatus("Aucun snip pour cette cellule.", "err");
        return false;
      }
      let id = found.id;
      if (!id || (!state.docs.has(id) && !state.embedded.has(id))) {
        const byName = [...state.docs.entries(), ...state.embedded.entries()].find(([, d]) => d.name === found.name);
        id = byName ? byName[0] : "";
      }
      if (!id) {
        setActiveSnip(null);
        setStatus(`Source : « ${found.name} », page ${found.page}. Ce document n'est pas dans le classeur : ouvrez-le pour voir la zone.`, quiet ? "" : "err");
        return false;
      }
      if (state.current !== id) await showDoc(id, found.page, true);
      else if (state.page !== found.page) await goToPage(found.page);
      hideBox("selBox"); state.sel = null; updateButtons();
      setActiveSnip({ ...found, id });
      $("srcBox").scrollIntoView({ block: "center", inline: "center", behavior: "smooth" });
      setStatus(`Source : « ${found.name} », page ${found.page}. Poignées orange = ajuster le cadre.`, "ok");
      return true;
    } catch (e) {
      console.error(e);
      if (!quiet) setStatus(e.message || String(e), "err");
      return false;
    }
  }

  /** Supprime le snip actif : contenu et couleur des cellules, lien, et trace dans le journal. */
  async function deleteActiveSnip() {
    const s = state.activeSnip;
    if (!s || !state.inExcel) return;
    await Excel.run(async (ctx) => {
      if (s.link) {
        const nm = ctx.workbook.names.getItemOrNullObject(s.link);
        await ctx.sync();
        if (!nm.isNullObject) {
          const r = nm.getRangeOrNullObject();
          await ctx.sync();
          if (!r.isNullObject) { r.clear("Contents"); r.format.fill.clear(); }
          nm.delete();
        }
      } else {
        const { sheet, local } = parseSheetAddress(s.address);
        const r = ctx.workbook.worksheets.getItem(sheet).getRange(local);
        r.clear("Contents"); r.format.fill.clear();
      }
      const log = ctx.workbook.worksheets.getItemOrNullObject(LOG_SHEET);
      await ctx.sync();
      if (!log.isNullObject) {
        const used = log.getUsedRange(); used.load("values,rowCount");
        await ctx.sync();
        used.values.forEach((row, i) => {
          if (i === 0) return;
          const hitLink = s.link && row[9] === s.link;
          const hitLegacy = !s.link && i === s.legacyRow;
          if (hitLink || hitLegacy) log.getRangeByIndexes(i, 6, 1, 1).values = [[String(row[6]).replace(/ \(supprimé\)$/, "") + " (supprimé)"]];
          if (hitLink) log.getRangeByIndexes(i, 9, 1, 1).values = [[s.link + " (supprimé)"]];
          if (hitLegacy) log.getRangeByIndexes(i, 9, 1, 1).values = [["(supprimé)"]];
        });
      }
      await ctx.sync();
    });
    setActiveSnip(null);
    setStatus("Snip supprimé (cellules vidées, lien retiré, journal annoté).", "ok");
  }

  let selTimer = null;
  function onExcelSelectionChanged() {
    if (!opt.followSource || state.busy || state.drawing || state.resizing) return;
    if (state.ignoreSelectionUntil && Date.now() < state.ignoreSelectionUntil) return;
    clearTimeout(selTimer);
    selTimer = setTimeout(() => showSource(true), 250);
  }

  // ---------------------------------------------------------------- interface
  function setMode(m) {
    state.mode = m === "tableau" ? "tableau" : "valeur";
    document.querySelectorAll(".seg-btn").forEach((b) => b.classList.toggle("active", b.dataset.mode === state.mode));
  }

  function setupUi() {
    $("fileInput").addEventListener("change", (e) => { openFiles([...e.target.files]); e.target.value = ""; });
    $("docSelect").addEventListener("change", async (e) => {
      if (!e.target.value) return;
      try { await showDoc(e.target.value, 1); setStatus("Document affiché.", "ok"); }
      catch (err) { setStatus(err.message || String(err), "err"); }
    });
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
    $("sourceBtn").addEventListener("click", () => showSource(false));
    $("deleteSnip").addEventListener("click", async () => {
      try { await deleteActiveSnip(); } catch (e) { console.error(e); setStatus(e.message || String(e), "err"); }
    });

    // retrait des documents : deux clics pour confirmer (les boîtes de dialogue ne marchent pas dans Excel)
    let confirmTimer = null;
    $("removeDocs").addEventListener("click", async () => {
      const b = $("removeDocs");
      if (!b.dataset.armed) {
        b.dataset.armed = "1"; b.textContent = "Cliquez encore pour confirmer";
        b.classList.add("danger");
        confirmTimer = setTimeout(() => { delete b.dataset.armed; b.textContent = "Retirer les documents du classeur"; b.classList.remove("danger"); }, 4000);
        return;
      }
      clearTimeout(confirmTimer);
      delete b.dataset.armed; b.textContent = "Retirer les documents du classeur"; b.classList.remove("danger");
      try { await removeEmbeddedDocs(); } catch (e) { setStatus(e.message || String(e), "err"); }
    });

    const v = $("viewer");
    v.addEventListener("dragover", (e) => { e.preventDefault(); v.classList.add("dragover"); });
    v.addEventListener("dragleave", () => v.classList.remove("dragover"));
    v.addEventListener("drop", (e) => { e.preventDefault(); v.classList.remove("dragover"); openFiles([...e.dataTransfer.files]); });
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
    updateEmbedInfo();
  }

  async function startInExcel() {
    state.inExcel = true;
    // Deux abonnements au changement de sélection (API Excel + API Office commune) : le plus fiable des deux gagne,
    // le délai anti-rebond évite le double déclenchement.
    try {
      await Excel.run(async (ctx) => {
        ctx.workbook.onSelectionChanged.add(onExcelSelectionChanged);
        await ctx.sync();
      });
    } catch (e) { console.error("Suivi de sélection (Excel) indisponible", e); }
    try {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, onExcelSelectionChanged);
    } catch (e) { console.error("Suivi de sélection (Office) indisponible", e); }
    await loadEmbeddedIndex();
    if (state.embedded.size) {
      // À l'ouverture : la source de la cellule active si elle en a une, sinon le dernier document du classeur
      const shown = opt.followSource ? await showSource(true) : false;
      if (!shown) {
        const lastId = [...state.embedded.keys()].pop();
        try { await showDoc(lastId, 1); } catch (e) { console.error(e); }
        setStatus(`${state.embedded.size} document(s) dans ce classeur (liste en haut). Cliquez sur une cellule extraite pour voir sa source.`, "ok");
      }
    }
  }

  // Exposé pour les tests
  window.ExtracteurPdf = { deleteActiveSnip, runSnip, findSnipOfActiveCell, parseNumber, buildTable, wordsToText, state, openFiles, extractSelection, extractAndWrite, toExcelValues, showSource, loadEmbeddedIndex, removeEmbeddedDocs, pdfReady, getOcrWorker };

  setupUi();
  pdfReady.catch((e) => setStatus(e.message || String(e), "err"));
  if (window.Office && Office.onReady) {
    Office.onReady((info) => {
      if (info && info.host === Office.HostType.Excel) startInExcel();
      else setStatus("Aperçu hors Excel : l'extraction fonctionne, mais rien n'est écrit dans un classeur.");
    });
  } else {
    setStatus("Aperçu hors Excel : l'extraction fonctionne, mais rien n'est écrit dans un classeur.");
  }
})();
