const state = {
  loaded: false,
  quotesLoaded: false,
  loadingDocx: false,
  loadingQuotes: false,
  quotes: [],
  paragraphs: [],
  selectedQuoteId: null,
  currentMatches: [],
  docxFile: null,
  quotesFile: null,
  docxName: "",
  quotesName: "",
  dirty: false,
  hoverTimer: null,
  locateRequestId: 0,
  statusMessage: "",
  replacing: false,
  docxFileHandle: null,
  scrollLocked: false,
  scrollAnimToken: 0,
  scrollUnlockTimer: null,
  hoverQuoteId: null,
  manualEditActive: false,
  editingParaIndex: null,
  editDebounceTimer: null,
  blockDomToServerSync: false,
  skipFlushEdits: false,
  docSelection: null,
  pendingSelection: null,
  syncEpoch: 0,
  lastReplacement: null,
  pdfUrl: null,
  pdfName: "",
  pdfFile: null,
  pdfjsLib: null,
  pdfDoc: null,
  pdfPageMetrics: [],
  pdfTotalHeight: 0,
  pdfRenderToken: 0,
  pdfSyncParaEl: null,
  pdfLastRatio: 0,
  pdfSyncOffsetRatio: 0,
  pdfDragging: false,
  pdfOffsetStorageKey: "",
  scrollSyncLock: false,
  panels: {
    doc: true,
    pdf: true,
    quotes: true,
  },
};

const SCROLL_DURATION_MS = 500;
const SCROLL_COOLDOWN_MS = 250;
const HOVER_DELAY_MS = 280;
const PDF_LINES_AROUND = 2;
const PDF_ASSUMED_LINES_PER_PAGE = 42;
const PDF_HIGHLIGHT_FRACTION =
  (PDF_LINES_AROUND * 2 + 1) / PDF_ASSUMED_LINES_PER_PAGE;

function setDirty(isDirty) {
  state.dirty = isDirty;
  saveBtn.disabled = !isDirty;
  saveBtnSticky.disabled = !isDirty;
  dirtyHint.classList.toggle("hidden", !isDirty);
  downloadBtn.disabled = !state.loaded;
}

const $ = (sel) => document.querySelector(sel);

const docxPickBtn = $("#docx-pick-btn");
const docxInput = $("#docx-input");
const quotesInput = $("#quotes-input");
const pdfInput = $("#pdf-input");
const pdfPages = $("#pdf-pages");
const pdfPlaceholder = $("#pdf-placeholder");
const pdfPanel = $("#pdf-panel");
const pdfClearBtn = $("#pdf-clear-btn");
const pdfResetAlignBtn = $("#pdf-reset-align-btn");
const pdfTitleName = $("#pdf-title-name");
const workspace = $("#workspace");
const workspaceEmpty = $("#workspace-empty");
const docPanel = $("#doc-panel");
const quotesPanel = $("#quotes-panel");
const pdfDivider = $("#pdf-divider");
const quotesDivider = $("#quotes-divider");
const undoBtn = $("#undo-btn");
const saveBtn = $("#save-btn");
const saveBtnSticky = $("#save-btn-sticky");
const dirtyHint = $("#dirty-hint");
const downloadBtn = $("#download-btn");
const statusBar = $("#status-bar");
const docContent = $("#doc-content");
const quotesList = $("#quotes-list");
const searchInput = $("#search-input");
const toast = $("#toast");
const proposalBanner = $("#proposal-banner");
const proposalText = $("#proposal-text");

function showToast(msg, duration = 3500) {
  toast.textContent = msg;
  toast.classList.remove("hidden");
  setTimeout(() => toast.classList.add("hidden"), duration);
}

async function api(path, options = {}) {
  const res = await fetch(`/api${path}`, options);
  let data;
  try {
    data = await res.json();
  } catch {
    throw new Error("שגיאת שרת — ודאי שהשרת פועל ב-http://127.0.0.1:8000");
  }
  if (!res.ok) {
    const detail = data.detail;
    const msg = Array.isArray(detail)
      ? detail.map((d) => d.msg).join(", ")
      : detail || "שגיאה";
    throw new Error(msg);
  }
  return data;
}

function updateStatusBar() {
  const parts = [];
  if (state.loaded && state.docxName) {
    parts.push(`${state.docxName} (${state.paragraphs.length} פסקאות)`);
  }
  if (state.quotesLoaded && state.quotesName) {
    parts.push(`${state.quotesName} (${state.quotes.length} ציטוטים)`);
  }
  if (state.pdfName) {
    parts.push(`PDF: ${state.pdfName}`);
  }
  if (!parts.length) {
    statusBar.textContent =
      "בחרי Word, Excel ו/או PDF — כל קובץ נטען בנפרד";
    state.statusMessage = statusBar.textContent;
    return;
  }
  statusBar.textContent = parts.join(" | ");
  state.statusMessage = statusBar.textContent;
}

async function loadDocxOnly() {
  if (!state.docxFile || state.loadingDocx) return;
  state.loadingDocx = true;
  const form = new FormData();
  form.append("docx", state.docxFile);
  try {
    statusBar.textContent = "טוען Word...";
    const result = await api("/load-docx", { method: "POST", body: form });
    state.loaded = true;
    state.docxName = result.docx_name || state.docxFile.name;
    state.paragraphs = result.paragraphs || [];
    state.selectedQuoteId = null;
    state.currentMatches = [];
    setPanelOpen("doc", true);
    await renderDocument();

    undoBtn.disabled = false;
    downloadBtn.disabled = false;
    setDirty(false);
    updateStatusBar();

    if (state.pdfFile) {
      uploadPdfToSession(state.pdfFile);
    }

    const paraCount = result.paragraph_count ?? state.paragraphs.length;
    if (paraCount === 0) {
      showToast("המסמך נטען אך לא נמצא טקסט");
    } else {
      const saveHint = state.docxFileHandle
        ? " — שמירה תעדכן את קובץ ה-Word המקורי"
        : "";
      showToast(`Word נטען${saveHint}`);
    }
  } catch (e) {
    statusBar.textContent = "שגיאה בטעינת Word";
    showToast(e.message);
  } finally {
    state.loadingDocx = false;
  }
}

async function loadQuotesOnly() {
  if (!state.quotesFile || state.loadingQuotes) return;
  state.loadingQuotes = true;
  const form = new FormData();
  form.append("quotes_file", state.quotesFile);
  try {
    statusBar.textContent = "טוען ציטוטים...";
    const result = await api("/load-quotes", { method: "POST", body: form });
    state.quotesLoaded = true;
    state.quotesName = result.quotes_name || state.quotesFile.name;
    state.quotes = result.quotes || [];
    state.selectedQuoteId = null;
    state.currentMatches = [];
    setPanelOpen("quotes", true);
    renderQuotes();

    searchInput.disabled = false;
    updateStatusBar();

    const quoteCount = result.quote_count ?? state.quotes.length;
    const readyCount =
      result.ready_count ?? state.quotes.filter((q) => !q.replace_error).length;
    const invalidCount = result.invalid_count ?? quoteCount - readyCount;

    if (quoteCount === 0) {
      showToast("לא נמצאו ציטוטים — בדקי את שמות העמודות בקובץ");
    } else if (invalidCount > 0) {
      showToast(
        `${readyCount} ציטוטים מוכנים להחלפה. ${invalidCount} שורות חסרות ניקוד בעמודת «טקסט_מנוקד» — מסומנות באדום.`,
        6000
      );
    } else {
      showToast(`נטענו ${quoteCount} ציטוטים`);
    }
  } catch (e) {
    statusBar.textContent = "שגיאה בטעינת ציטוטים";
    showToast(e.message);
  } finally {
    state.loadingQuotes = false;
  }
}

docxInput.addEventListener("change", () => {
  state.docxFile = docxInput.files[0] || null;
  if (state.docxFile) {
    state.docxFileHandle = null;
    loadDocxOnly();
  }
});

async function pickDocxFile() {
  if (window.showOpenFilePicker) {
    try {
      const [handle] = await window.showOpenFilePicker({
        types: [
          {
            description: "Word",
            accept: {
              "application/vnd.openxmlformats-officedocument.wordprocessingml.document":
                [".docx"],
            },
          },
        ],
      });
      state.docxFileHandle = handle;
      state.docxFile = await handle.getFile();
      loadDocxOnly();
      return;
    } catch (e) {
      if (e.name === "AbortError") return;
    }
  }
  docxInput.click();
}

docxPickBtn.addEventListener("click", pickDocxFile);

async function downloadDocxBlob(filename) {
  const res = await fetch("/api/download");
  if (!res.ok) throw new Error("שגיאה בהורדת הקובץ");
  const blob = await res.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename || "document.docx";
  a.click();
  URL.revokeObjectURL(url);
}

async function writeBlobToHandle(handle, blob) {
  const writable = await handle.createWritable();
  await writable.write(blob);
  await writable.close();
}

quotesInput.addEventListener("change", () => {
  state.quotesFile = quotesInput.files[0] || null;
  if (state.quotesFile) loadQuotesOnly();
});

function clearPdfViewer() {
  state.pdfRenderToken += 1;
  if (state.pdfUrl) {
    URL.revokeObjectURL(state.pdfUrl);
  }
  state.pdfUrl = null;
  state.pdfName = "";
  state.pdfDoc = null;
  state.pdfPageMetrics = [];
  state.pdfTotalHeight = 0;
  if (state.pdfSyncParaEl) {
    state.pdfSyncParaEl.classList.remove("pdf-sync-active");
    state.pdfSyncParaEl = null;
  }
  if (pdfPages) {
    pdfPages.innerHTML = "";
    pdfPages.classList.add("hidden");
  }
  hidePdfSyncMarker();
  if (pdfPlaceholder) pdfPlaceholder.classList.remove("hidden");
  if (pdfPanel) pdfPanel.classList.add("panel-pdf--empty");
  if (pdfClearBtn) pdfClearBtn.disabled = true;
  if (pdfResetAlignBtn) pdfResetAlignBtn.disabled = true;
  if (pdfTitleName) pdfTitleName.textContent = "";
  state.pdfSyncOffsetRatio = 0;
  state.pdfOffsetStorageKey = "";
  state.pdfLastRatio = 0;
  if (typeof updateStatusBar === "function") updateStatusBar();
}

async function uploadPdfToSession(file) {
  if (!file) return;
  const form = new FormData();
  form.append("pdf", file);
  try {
    await api("/pdf", { method: "POST", body: form });
  } catch (e) {
    showToast(`PDF הוצג מקומית, אך לא נשמר לסשן: ${e.message}`);
  }
}

async function clearPdfFromSession() {
  try {
    await api("/pdf", { method: "DELETE" });
  } catch {
    /* ignore — אולי לא היה PDF בסשן */
  }
}

async function ensurePdfJs() {
  if (state.pdfjsLib) return state.pdfjsLib;
  const pdfjsLib = await import(
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.4.168/pdf.min.mjs"
  );
  pdfjsLib.GlobalWorkerOptions.workerSrc =
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.4.168/pdf.worker.min.mjs";
  state.pdfjsLib = pdfjsLib;
  return pdfjsLib;
}

async function renderPdfPages(pdf) {
  if (!pdfPages) return;
  const token = ++state.pdfRenderToken;
  pdfPages.innerHTML = "";
  state.pdfPageMetrics = [];
  state.pdfTotalHeight = 0;

  const containerWidth = Math.max(280, pdfPages.clientWidth - 24);

  for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
    if (token !== state.pdfRenderToken) return;
    const page = await pdf.getPage(pageNum);
    const unscaled = page.getViewport({ scale: 1 });
    const scale = containerWidth / unscaled.width;
    const viewport = page.getViewport({ scale });

    const wrap = document.createElement("div");
    wrap.className = "pdf-page";
    wrap.dataset.page = String(pageNum);

    const canvas = document.createElement("canvas");
    canvas.width = viewport.width;
    canvas.height = viewport.height;
    const ctx = canvas.getContext("2d");

    wrap.appendChild(canvas);
    pdfPages.appendChild(wrap);

    await page.render({ canvasContext: ctx, viewport }).promise;
    if (token !== state.pdfRenderToken) return;

    state.pdfPageMetrics.push({
      pageNum,
      height: viewport.height,
      wrap,
    });
    state.pdfTotalHeight += viewport.height;
  }

  ensurePdfSyncMarker();
  bindPdfSyncMarkerDrag();
  requestAnimationFrame(() => {
    syncPanelsToRatio(getScrollProgress(docContent), {
      driver: "word",
      force: true,
    });
  });
}

async function loadPdfFromBlob(blob, name) {
  const pdfjsLib = await ensurePdfJs();
  const data = new Uint8Array(await blob.arrayBuffer());
  const pdf = await pdfjsLib.getDocument({ data }).promise;
  state.pdfDoc = pdf;
  state.pdfName = name || "סריקה.pdf";
  state.pdfOffsetStorageKey = `pdfSyncOffsetV3:${state.pdfName}:${data.byteLength}`;
  state.pdfSyncOffsetRatio = loadPdfSyncOffset(state.pdfOffsetStorageKey);
  if (pdfTitleName) pdfTitleName.textContent = `— ${state.pdfName}`;
  if (pdfPlaceholder) pdfPlaceholder.classList.add("hidden");
  if (pdfPages) pdfPages.classList.remove("hidden");
  if (pdfPanel) pdfPanel.classList.remove("panel-pdf--empty");
  if (pdfClearBtn) pdfClearBtn.disabled = false;
  if (pdfResetAlignBtn) pdfResetAlignBtn.disabled = false;
  await renderPdfPages(pdf);
}

async function loadPdfFile(file) {
  if (!file) return;
  clearPdfViewer();
  state.pdfUrl = URL.createObjectURL(file);
  state.pdfFile = file;
  try {
    await loadPdfFromBlob(file, file.name || "סריקה.pdf");
    setPanelOpen("pdf", true);
    updateStatusBar();
    showToast(`PDF נטען: ${state.pdfName}`);
    uploadPdfToSession(file);
  } catch (e) {
    clearPdfViewer();
    state.pdfFile = null;
    showToast(`שגיאה בטעינת PDF: ${e.message}`);
  }
}

function applyPanelVisibility() {
  const order = [
    { key: "doc", el: docPanel, divider: null },
    { key: "pdf", el: pdfPanel, divider: pdfDivider },
    { key: "quotes", el: quotesPanel, divider: quotesDivider },
  ];

  let seenOpen = false;
  let openCount = 0;
  for (const item of order) {
    const open = !!state.panels[item.key];
    if (item.el) item.el.classList.toggle("panel-hidden", !open);
    if (item.divider) {
      item.divider.classList.toggle("panel-hidden", !(open && seenOpen));
    }
    if (open) {
      seenOpen = true;
      openCount += 1;
    }
  }

  if (workspace) {
    workspace.classList.toggle("workspace--all-closed", openCount === 0);
  }
  if (workspaceEmpty) {
    workspaceEmpty.classList.toggle("hidden", openCount > 0);
  }

  if (state.pdfDoc && state.panels.pdf) {
    clearTimeout(window.__pdfResizeTimer);
    window.__pdfResizeTimer = setTimeout(() => {
      renderPdfPages(state.pdfDoc);
    }, 180);
  }
}

function setPanelOpen(panelKey, open) {
  if (!(panelKey in state.panels)) return;
  state.panels[panelKey] = !!open;
  applyPanelVisibility();
}

function closePanel(panelKey) {
  setPanelOpen(panelKey, false);
}

function totalDocCharCount() {
  return state.paragraphs.reduce(
    (sum, p) => sum + ((p.text || "").length + 1),
    0
  );
}

function progressFromParagraph(paraIndex, charOffset = 0) {
  const total = totalDocCharCount();
  if (!total) return 0;
  let before = 0;
  for (const p of state.paragraphs) {
    const len = (p.text || "").length + 1;
    if (Number(p.index) < Number(paraIndex)) {
      before += len;
    } else if (Number(p.index) === Number(paraIndex)) {
      before += Math.max(0, Math.min(charOffset, len));
      break;
    }
  }
  return Math.max(0, Math.min(1, before / total));
}

function setPdfSyncParagraph(paraEl) {
  if (state.pdfSyncParaEl === paraEl) return;
  if (state.pdfSyncParaEl) {
    state.pdfSyncParaEl.classList.remove("pdf-sync-active");
  }
  state.pdfSyncParaEl = paraEl || null;
  if (paraEl) paraEl.classList.add("pdf-sync-active");
}

function clamp01(n) {
  return Math.max(0, Math.min(1, n));
}

function loadPdfSyncOffset(key) {
  if (!key) return 0;
  try {
    const raw = localStorage.getItem(key);
    const n = Number(raw);
    if (!Number.isFinite(n)) return 0;
    if (Math.abs(n) > 1.5) return 0;
    return n;
  } catch {
    return 0;
  }
}

function savePdfSyncOffset() {
  if (!state.pdfOffsetStorageKey) return;
  try {
    localStorage.setItem(
      state.pdfOffsetStorageKey,
      String(state.pdfSyncOffsetRatio || 0)
    );
  } catch {
    /* ignore */
  }
}

function resetPdfSyncOffset() {
  state.pdfSyncOffsetRatio = 0;
  savePdfSyncOffset();
  syncPanelsToRatio(getScrollProgress(docContent), {
    driver: "word",
    force: true,
  });
  showToast("יישור PDF אופס");
}

function getScrollProgress(container) {
  if (!container) return 0;
  const maxScroll = container.scrollHeight - container.clientHeight;
  if (maxScroll <= 1) return 0;
  const center = container.scrollTop + container.clientHeight / 2;
  return clamp01(center / Math.max(1, container.scrollHeight));
}

function setScrollProgress(container, ratio) {
  if (!container) return;
  const maxScroll = Math.max(0, container.scrollHeight - container.clientHeight);
  const center = clamp01(ratio) * Math.max(1, container.scrollHeight);
  container.scrollTop = Math.max(
    0,
    Math.min(maxScroll, center - container.clientHeight / 2)
  );
}

/** יחס 0–1 לפי מיקום העכבר בתוך אזור הגלילה (כולל scrollTop) */
function ratioFromClientY(container, clientY) {
  if (!container) return 0;
  const rect = container.getBoundingClientRect();
  const yInContent = container.scrollTop + (clientY - rect.top);
  return clamp01(yInContent / Math.max(1, container.scrollHeight));
}

function getPdfWrapper() {
  return pdfPages?.parentElement || null;
}

function ensurePdfSyncMarker() {
  const wrapper = getPdfWrapper();
  if (!wrapper) return null;
  let marker = wrapper.querySelector("#pdf-sync-marker");
  if (!marker) {
    marker = document.createElement("div");
    marker.id = "pdf-sync-marker";
    marker.className = "pdf-sync-marker hidden";
    marker.title =
      "גררי למעלה/למטה כדי לכוון את היישור מול ה-Word — ההיסט נשמר";
    marker.setAttribute("aria-hidden", "true");
    wrapper.appendChild(marker);
    marker.dataset.dragBound = "";
    bindPdfSyncMarkerDrag();
  }
  return marker;
}

function showPdfSyncMarker() {
  const marker = ensurePdfSyncMarker();
  if (marker) marker.classList.remove("hidden");
}

function hidePdfSyncMarker() {
  const wrapper = getPdfWrapper();
  const marker = wrapper?.querySelector("#pdf-sync-marker");
  if (marker) marker.classList.add("hidden");
}

/**
 * driver: "word" | "pdf" | "mouse"
 * wordRatio — מיקום במסמך המלא (0–1); PDF = wordRatio + offset
 * המלבן תמיד במרכז החלון; רק התוכן נגלל.
 */
function syncPanelsToRatio(wordRatio, options = {}) {
  if (!docContent || !pdfPages || !state.pdfDoc) return;
  if (state.scrollSyncLock && !options.force) return;
  if (state.pdfDragging && !options.force) return;

  const driver = options.driver || "word";
  state.scrollSyncLock = true;
  try {
    const wRatio = clamp01(wordRatio);
    state.pdfLastRatio = wRatio;
    const pdfRatio = clamp01(wRatio + (state.pdfSyncOffsetRatio || 0));

    if (driver === "word" || driver === "mouse") {
      if (driver === "word" && options.scrollWord) {
        setScrollProgress(docContent, wRatio);
      }
      setScrollProgress(pdfPages, pdfRatio);
    } else if (driver === "pdf") {
      setScrollProgress(docContent, wRatio);
    }

    showPdfSyncMarker();

    if (driver === "mouse") {
      /* פסקת הסימון כבר נקבעת מ־mousemove */
    } else {
      const midY =
        docContent.getBoundingClientRect().top + docContent.clientHeight / 2;
      const info = progressFromPointer(midY);
      if (info) setPdfSyncParagraph(info.paraEl);
    }
  } finally {
    requestAnimationFrame(() => {
      state.scrollSyncLock = false;
    });
  }
}

function syncFromWord(options = {}) {
  syncPanelsToRatio(getScrollProgress(docContent), {
    driver: "word",
    force: !!options.force,
  });
}

function syncFromPdf(options = {}) {
  if (!pdfPages) return;
  const pdfRatio = getScrollProgress(pdfPages);
  const wordRatio = clamp01(pdfRatio - (state.pdfSyncOffsetRatio || 0));
  syncPanelsToRatio(wordRatio, { driver: "pdf", force: !!options.force });
}

function bindPdfSyncMarkerDrag() {
  const marker = ensurePdfSyncMarker();
  if (!marker || marker.dataset.dragBound === "1") return;
  marker.dataset.dragBound = "1";

  marker.addEventListener("mousedown", (e) => {
    if (e.button !== 0 || !pdfPages) return;
    e.preventDefault();
    e.stopPropagation();

    state.pdfDragging = true;
    marker.classList.add("dragging");
    const startY = e.clientY;
    const startScrollTop = pdfPages.scrollTop;
    const startOffset = state.pdfSyncOffsetRatio || 0;
    const wordRatio = Number.isFinite(state.pdfLastRatio)
      ? state.pdfLastRatio
      : getScrollProgress(docContent);
    const maxScroll = Math.max(0, pdfPages.scrollHeight - pdfPages.clientHeight);

    const onMove = (ev) => {
      const dy = ev.clientY - startY;
      // גרירת המלבן מזיזה את התוכן מתחתיו (המלבן נשאר במרכז)
      state.scrollSyncLock = true;
      pdfPages.scrollTop = Math.max(
        0,
        Math.min(maxScroll, startScrollTop - dy)
      );
      const pdfRatio = getScrollProgress(pdfPages);
      state.pdfSyncOffsetRatio = Math.max(
        -0.95,
        Math.min(0.95, pdfRatio - wordRatio)
      );
      requestAnimationFrame(() => {
        state.scrollSyncLock = false;
      });
    };

    const onUp = () => {
      document.removeEventListener("mousemove", onMove);
      document.removeEventListener("mouseup", onUp);
      marker.classList.remove("dragging");
      state.pdfDragging = false;
      if (!Number.isFinite(state.pdfSyncOffsetRatio)) {
        state.pdfSyncOffsetRatio = startOffset;
      }
      savePdfSyncOffset();
      showToast("יישור PDF נשמר", 2200);
    };

    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
  });
}

function capturePdfSelectionProgress() {
  const sel = window.getSelection();
  if (!sel || sel.isCollapsed || !sel.rangeCount) return null;
  const range = sel.getRangeAt(0);
  const startEl =
    range.startContainer.nodeType === Node.ELEMENT_NODE
      ? range.startContainer
      : range.startContainer.parentElement;
  if (!startEl) return null;
  const paraEl = startEl.closest(".doc-paragraph[data-para]");
  if (!paraEl || !docContent.contains(paraEl)) return null;
  const paraIndex = parseInt(paraEl.dataset.para, 10);
  if (Number.isNaN(paraIndex)) return null;
  const start = getTextOffsetInNode(
    paraEl,
    range.startContainer,
    range.startOffset
  );
  return { paraIndex, charOffset: start, paraEl };
}

function progressFromPointer(clientY) {
  const paras = [...docContent.querySelectorAll(".doc-paragraph[data-para]")];
  if (!paras.length) return null;

  let best = paras[0];
  let bestDist = Infinity;
  for (const el of paras) {
    const rect = el.getBoundingClientRect();
    if (clientY >= rect.top && clientY <= rect.bottom) {
      best = el;
      bestDist = 0;
      break;
    }
    const dist =
      clientY < rect.top ? rect.top - clientY : clientY - rect.bottom;
    if (dist < bestDist) {
      bestDist = dist;
      best = el;
    }
  }

  const paraIndex = parseInt(best.dataset.para, 10);
  const rect = best.getBoundingClientRect();
  const localRatio =
    rect.height > 0
      ? Math.max(0, Math.min(1, (clientY - rect.top) / rect.height))
      : 0;
  const para = state.paragraphs.find((p) => Number(p.index) === paraIndex);
  const charOffset = Math.floor(
    localRatio * ((para?.text || "").length || 0)
  );
  return { paraIndex, charOffset, paraEl: best };
}

function bindPdfWordSync() {
  if (!docContent || docContent.dataset.pdfSyncBound) return;
  docContent.dataset.pdfSyncBound = "1";

  docContent.addEventListener(
    "scroll",
    () => {
      if (!state.pdfDoc || state.pdfDragging) return;
      syncFromWord();
    },
    { passive: true }
  );

  if (pdfPages) {
    pdfPages.addEventListener(
      "scroll",
      () => {
        if (!state.pdfDoc || state.pdfDragging) return;
        syncFromPdf();
      },
      { passive: true }
    );
  }

  let raf = 0;
  let lastY = 0;
  docContent.addEventListener("mousemove", (e) => {
    if (!state.pdfDoc || state.pdfDragging) return;
    lastY = e.clientY;
    if (raf) return;
    raf = requestAnimationFrame(() => {
      raf = 0;
      const info = progressFromPointer(lastY);
      if (info) setPdfSyncParagraph(info.paraEl);
      // מיקום העכבר ב-Word מזיז את ה-PDF ואת המלבן
      const wordRatio = ratioFromClientY(docContent, lastY);
      syncPanelsToRatio(wordRatio, { driver: "mouse", force: true });
    });
  });

  document.addEventListener("selectionchange", () => {
    if (state.pdfDragging || !state.pdfDoc) return;
    const selInfo = capturePdfSelectionProgress();
    if (!selInfo) return;
    setPdfSyncParagraph(selInfo.paraEl);
    const wordRatio = progressFromParagraph(
      selInfo.paraIndex,
      selInfo.charOffset
    );
    syncPanelsToRatio(wordRatio, {
      driver: "word",
      scrollWord: true,
      force: true,
    });
  });

  bindPdfSyncMarkerDrag();
}

if (pdfInput) {
  pdfInput.addEventListener("change", () => {
    const file = pdfInput.files[0];
    if (file) loadPdfFile(file);
  });
}

if (pdfClearBtn) {
  pdfClearBtn.addEventListener("click", () => {
    clearPdfViewer();
    state.pdfFile = null;
    if (pdfInput) pdfInput.value = "";
    clearPdfFromSession();
    showToast("PDF הוסר");
  });
}

if (pdfResetAlignBtn) {
  pdfResetAlignBtn.addEventListener("click", () => {
    resetPdfSyncOffset();
  });
}

document.querySelectorAll("[data-close-panel]").forEach((btn) => {
  btn.addEventListener("click", (e) => {
    e.preventDefault();
    e.stopPropagation();
    closePanel(btn.getAttribute("data-close-panel"));
  });
});

applyPanelVisibility();

bindPdfWordSync();

window.addEventListener("resize", () => {
  if (!state.pdfDoc) return;
  clearTimeout(window.__pdfResizeTimer);
  window.__pdfResizeTimer = setTimeout(() => {
    renderPdfPages(state.pdfDoc);
  }, 250);
});

async function refreshAll(options = {}) {
  const tasks = [];
  if (state.loaded) tasks.push(api("/document").then((d) => ({ type: "doc", d })));
  if (state.quotesLoaded) {
    tasks.push(api("/quotes").then((d) => ({ type: "quotes", d })));
  }
  const results = await Promise.all(tasks);
  for (const r of results) {
    if (r.type === "doc") state.paragraphs = r.d.paragraphs;
    if (r.type === "quotes") state.quotes = r.d.quotes;
  }
  if (options.skipFlushEdits) state.skipFlushEdits = true;
  await renderDocument(state.currentMatches);
  state.skipFlushEdits = false;
  if (state.quotesLoaded) {
    renderQuotes(searchInput.value);
    scrollToSelectedQuote();
  }
}

function resolveMatchOffsets(text, match) {
  if (!text || !match) return null;
  const start = Number(match.start);
  const end = Number(match.end);
  const matched = match.matched_text || "";

  if (
    Number.isFinite(start) &&
    Number.isFinite(end) &&
    end > start &&
    start >= 0 &&
    end <= text.length
  ) {
    const slice = text.slice(start, end);
    if (!matched || slice === matched) {
      return { start, end };
    }
  }

  if (matched) {
    const idx = text.indexOf(matched);
    if (idx >= 0) return { start: idx, end: idx + matched.length };
  }

  if (
    Number.isFinite(start) &&
    Number.isFinite(end) &&
    end > start &&
    start < text.length
  ) {
    return { start: Math.max(0, start), end: Math.min(end, text.length) };
  }
  return null;
}

function renderParagraphText(text, matches) {
  if (!matches.length) return escapeHtml(text);
  const resolved = matches
    .map((m) => resolveMatchOffsets(text, m))
    .filter(Boolean)
    .sort((a, b) => a.start - b.start);
  if (!resolved.length) return escapeHtml(text);

  let html = "";
  let pos = 0;
  for (const m of resolved) {
    if (m.start < pos) continue;
    html += escapeHtml(text.slice(pos, m.start));
    html += `<mark class="quote-match">${escapeHtml(
      text.slice(m.start, m.end)
    )}</mark>`;
    pos = m.end;
  }
  html += escapeHtml(text.slice(pos));
  return html;
}

function renderParagraphWithOptionalReplacement(text, paraIdx, matches) {
  // סימון ההחלפה האחרונה לא אמור לבטל סימון פסוק נוכחי
  if (matches && matches.length) {
    return renderParagraphText(text, matches);
  }
  const repl = state.lastReplacement;
  if (
    repl &&
    Number(repl.paragraph_index) === Number(paraIdx) &&
    repl.text &&
    text.includes(repl.text)
  ) {
    const start = text.indexOf(repl.text);
    const end = start + repl.text.length;
    return (
      escapeHtml(text.slice(0, start)) +
      `<span class="quote-replaced" contenteditable="false">${escapeHtml(
        text.slice(start, end)
      )}</span>` +
      escapeHtml(text.slice(end))
    );
  }
  return renderParagraphText(text, matches);
}

function afterLayout(fn) {
  requestAnimationFrame(() => {
    requestAnimationFrame(() => {
      setTimeout(fn, 30);
    });
  });
}

function easeInOutQuad(t) {
  return t < 0.5 ? 2 * t * t : 1 - Math.pow(-2 * t + 2, 2) / 2;
}

function getCenterScrollTop(container, element) {
  const cRect = container.getBoundingClientRect();
  const eRect = element.getBoundingClientRect();
  const delta =
    eRect.top + eRect.height / 2 - (cRect.top + cRect.height / 2);
  return Math.max(0, container.scrollTop + delta);
}

function animateScrollTop(container, targetTop, duration = SCROLL_DURATION_MS) {
  const start = container.scrollTop;
  const change = targetTop - start;
  if (Math.abs(change) < 3) {
    container.scrollTop = targetTop;
    return Promise.resolve();
  }
  const startTime = performance.now();
  return new Promise((resolve) => {
    function step(now) {
      const elapsed = now - startTime;
      const t = Math.min(elapsed / duration, 1);
      container.scrollTop = start + change * easeInOutQuad(t);
      if (t < 1) requestAnimationFrame(step);
      else resolve();
    }
    requestAnimationFrame(step);
  });
}

function lockScrollDuringAnimation() {
  const token = ++state.scrollAnimToken;
  state.scrollLocked = true;
  clearTimeout(state.scrollUnlockTimer);
  clearTimeout(state.hoverTimer);
  return token;
}

function unlockScrollAfterAnimation(token) {
  state.scrollUnlockTimer = setTimeout(() => {
    if (token === state.scrollAnimToken) state.scrollLocked = false;
  }, SCROLL_COOLDOWN_MS);
}

async function centerInContainer(container, element) {
  if (!container || !element) return;
  if (!container.contains(element)) return;
  const targetTop = getCenterScrollTop(container, element);
  await animateScrollTop(container, targetTop);
}

function scrollElementIntoView(element) {
  if (!element) return;
  try {
    element.scrollIntoView({ block: "center", inline: "nearest", behavior: "smooth" });
  } catch {
    element.scrollIntoView();
  }
}

async function scrollDocToQuote() {
  const target =
    docContent.querySelector(".quote-match") ||
    docContent.querySelector("mark.quote-match") ||
    docContent.querySelector(".doc-paragraph.highlighted") ||
    docContent.querySelector(".doc-paragraph.replaced-flash");
  if (!target) return;
  if (docContent.contains(target)) {
    await centerInContainer(docContent, target);
    // מעבר שני אחרי paint — מונע מצב שהפריים נשאר לא ממורכז
    await new Promise((resolve) => {
      requestAnimationFrame(() => requestAnimationFrame(resolve));
    });
    await centerInContainer(docContent, target);
  } else {
    scrollElementIntoView(target);
  }
}

async function scrollQuotesToRow(quoteId) {
  const row = quotesList.querySelector(`.quote-row[data-id="${quoteId}"]`);
  if (!row) return;
  if (quotesList.contains(row)) {
    await centerInContainer(quotesList, row);
  } else {
    scrollElementIntoView(row);
  }
}

async function scrollToParagraph(paraIndex) {
  const el = docContent.querySelector(`.doc-paragraph[data-para="${paraIndex}"]`);
  if (!el) return;
  el.classList.add("replaced-flash");
  if (docContent.contains(el)) {
    await centerInContainer(docContent, el);
  } else {
    scrollElementIntoView(el);
  }
  setTimeout(() => el.classList.remove("replaced-flash"), 2500);
}

function scrollBothPanelsToQuote(quoteId) {
  afterLayout(async () => {
    const token = lockScrollDuringAnimation();
    await Promise.all([scrollQuotesToRow(quoteId), scrollDocToQuote()]);
    if (token !== state.scrollAnimToken) return;
    unlockScrollAfterAnimation(token);
  });
}

function scrollPanelsToQuoteNow(quoteId) {
  return new Promise((resolve) => {
    afterLayout(async () => {
      const token = lockScrollDuringAnimation();
      await Promise.all([scrollQuotesToRow(quoteId), scrollDocToQuote()]);
      if (token === state.scrollAnimToken) unlockScrollAfterAnimation(token);
      resolve();
    });
  });
}

function scrollToSelectedQuote() {
  if (state.selectedQuoteId == null) return;
  afterLayout(() => scrollBothPanelsToQuote(state.selectedQuoteId));
}

function findNextPendingQuote(afterId) {
  const sorted = [...state.quotes].sort((a, b) => a.id - b.id);
  const idx = sorted.findIndex((q) => q.id === afterId);
  const nextAfter = sorted.slice(idx + 1).find((q) => q.status === "ממתין");
  if (nextAfter) return nextAfter;
  return sorted.find((q) => q.status === "ממתין") || null;
}

async function advanceToNextQuote(completedId) {
  const next = findNextPendingQuote(completedId);
  if (!next) return;
  // תמיד מאתר, מסמן במרכז הפריים, וממרכז גם את שורת הטבלה
  await selectQuote(next.id, false, true);
}

function getTextOffsetInNode(root, targetNode, targetOffset) {
  if (targetNode === root) {
    return Math.min(targetOffset, (root.textContent || "").length);
  }
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  let count = 0;
  let current;
  while ((current = walker.nextNode())) {
    if (current === targetNode) {
      return count + targetOffset;
    }
    count += current.textContent.length;
  }
  return count;
}

function resolveSelectionAgainstParagraph(sel) {
  if (!sel) return null;
  const para = state.paragraphs.find((p) => p.index === sel.paragraph_index);
  if (!para || !para.text) return null;
  const text = para.text;
  const selected = (sel.text || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  if (!selected.trim()) return null;

  if (
    sel.start >= 0 &&
    sel.end <= text.length &&
    text.slice(sel.start, sel.end) === selected
  ) {
    return {
      paragraph_index: sel.paragraph_index,
      start: sel.start,
      end: sel.end,
      text: selected,
    };
  }

  let idx = text.indexOf(selected);
  if (idx < 0) {
    const collapsed = selected.replace(/\s+/g, " ").trim();
    const collapsedPara = text.replace(/\s+/g, " ");
    const cIdx = collapsedPara.indexOf(collapsed);
    if (cIdx < 0) return null;
    // Approximate: locate first/last chars in original
    idx = text.indexOf(selected.trim());
    if (idx < 0) return null;
  }
  return {
    paragraph_index: sel.paragraph_index,
    start: idx,
    end: idx + selected.length,
    text: text.slice(idx, idx + selected.length),
  };
}

function captureDocumentSelection() {
  const sel = window.getSelection();
  if (!sel || sel.isCollapsed || !sel.rangeCount) return null;
  const range = sel.getRangeAt(0);
  const startEl =
    range.startContainer.nodeType === Node.ELEMENT_NODE
      ? range.startContainer
      : range.startContainer.parentElement;
  const endEl =
    range.endContainer.nodeType === Node.ELEMENT_NODE
      ? range.endContainer
      : range.endContainer.parentElement;
  if (!startEl || !endEl) return null;
  const startPara = startEl.closest(".doc-paragraph[data-para]");
  const endPara = endEl.closest(".doc-paragraph[data-para]");
  if (!startPara || !endPara || startPara !== endPara) return null;
  if (!docContent.contains(startPara)) return null;

  const start = getTextOffsetInNode(
    startPara,
    range.startContainer,
    range.startOffset
  );
  const end = getTextOffsetInNode(
    endPara,
    range.endContainer,
    range.endOffset
  );
  if (end <= start) return null;

  const paraIndex = parseInt(startPara.dataset.para, 10);
  if (Number.isNaN(paraIndex)) return null;
  const selectedText = (startPara.textContent || "").slice(start, end);
  if (!selectedText.trim()) return null;

  return resolveSelectionAgainstParagraph({
    paragraph_index: paraIndex,
    start,
    end,
    text: selectedText,
  });
}

function rememberDocumentSelection() {
  const captured = captureDocumentSelection();
  if (captured) {
    state.docSelection = captured;
    statusBar.textContent = `סומן במסמך (${captured.text.slice(0, 40)}${captured.text.length > 40 ? "…" : ""}) — לחצי «החלף» בשורה הרצויה`;
  }
}

function clearDocumentSelectionMemory() {
  state.docSelection = null;
  state.pendingSelection = null;
}

function activeManualSelection() {
  return state.pendingSelection || state.docSelection;
}

function selectionPayload(sel) {
  if (!sel) return {};
  return {
    paragraph_index: sel.paragraph_index,
    start: sel.start,
    end: sel.end,
  };
}

function getParagraphPlainText(el) {
  return el.innerText.replace(/\r\n/g, "\n").replace(/\r/g, "\n").replace(/\n$/, "");
}

function collectParagraphEditsFromDOM() {
  const edits = [];
  docContent.querySelectorAll(".doc-paragraph[data-para]").forEach((el) => {
    const idx = parseInt(el.dataset.para, 10);
    const text = getParagraphPlainText(el);
    const para = state.paragraphs.find((p) => p.index === idx);
    if (!para) return;
    const paraText = (para.text || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").replace(/\n$/, "");
    if (paraText !== text) edits.push({ idx, text });
  });
  return edits;
}

async function syncParagraphEdit(paraIndex, text, options = {}) {
  if (state.blockDomToServerSync || state.replacing) return;
  const para = state.paragraphs.find((p) => p.index === paraIndex);
  if (!para || para.text === text) return;
  const epoch = state.syncEpoch;

  try {
    if (state.blockDomToServerSync || state.replacing) return;
    const result = await api("/edit-paragraph", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ paragraph_index: paraIndex, text }),
    });
    // אם בינתיים התחילה החלפה — אל תדרסי את התוצאה בזיכרון המקומי
    if (
      epoch !== state.syncEpoch ||
      state.blockDomToServerSync ||
      state.replacing
    ) {
      return;
    }
    if (result.success && result.changed) {
      para.text = result.text ?? text;
      setDirty(true);
      // אל תמחקי סימון פסוק על שינוי "שקט"/נרמול — רק על עריכה ידנית ממש
      if (
        !options.silent &&
        state.selectedQuoteId != null &&
        state.currentMatches.some(
          (m) => Number(m.paragraph_index) === paraIndex
        )
      ) {
        state.currentMatches = [];
      }
      if (!options.silent) {
        showToast("המסמך עודכן — זכרי לשמור", 2000);
      }
    }
  } catch (e) {
    if (!options.silent && !state.replacing) showToast(e.message);
  }
}

async function syncParagraphFromElement(el, options = {}) {
  const paraIndex = parseInt(el.dataset.para, 10);
  if (Number.isNaN(paraIndex)) return;
  await syncParagraphEdit(paraIndex, getParagraphPlainText(el), options);
}

async function flushPendingEdits() {
  if (state.skipFlushEdits || state.blockDomToServerSync) return;
  clearTimeout(state.editDebounceTimer);
  const edits = collectParagraphEditsFromDOM();
  for (const { idx, text } of edits) {
    await syncParagraphEdit(idx, text, { silent: true });
  }
}

function getCaretPlainOffset(el) {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return null;
  const range = sel.getRangeAt(0);
  if (!el.contains(range.startContainer)) return null;
  return getTextOffsetInNode(el, range.startContainer, range.startOffset);
}

function nextEditableParagraph(el) {
  let n = el.nextElementSibling;
  while (n) {
    if (n.classList?.contains("doc-paragraph") && n.dataset.para != null) {
      return n;
    }
    n = n.nextElementSibling;
  }
  return null;
}

function prevEditableParagraph(el) {
  let n = el.previousElementSibling;
  while (n) {
    if (n.classList?.contains("doc-paragraph") && n.dataset.para != null) {
      return n;
    }
    n = n.previousElementSibling;
  }
  return null;
}

function placeCaretInParagraph(paraIndex, offset) {
  const el = docContent.querySelector(
    `.doc-paragraph[data-para="${paraIndex}"]`
  );
  if (!el) return;
  el.focus();
  const target = Math.max(0, offset | 0);
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  let count = 0;
  let node = walker.nextNode();
  while (node) {
    const len = node.textContent.length;
    if (count + len >= target) {
      const range = document.createRange();
      range.setStart(node, Math.min(target - count, len));
      range.collapse(true);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      return;
    }
    count += len;
    node = walker.nextNode();
  }
  const range = document.createRange();
  range.selectNodeContents(el);
  range.collapse(false);
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
}

async function applyParagraphStructureResult(result, caretParaIndex, caretOffset) {
  if (!result?.success) return;
  state.paragraphs = result.paragraphs || state.paragraphs;
  state.currentMatches = [];
  state.selectedQuoteId = null;
  state.skipFlushEdits = true;
  await renderDocument();
  state.skipFlushEdits = false;
  setDirty(true);
  afterLayout(() => placeCaretInParagraph(caretParaIndex, caretOffset));
  showToast("המסמך עודכן — זכרי לשמור", 1800);
}

async function mergeParagraphElements(firstEl, secondEl) {
  if (state.blockDomToServerSync || state.replacing) return;
  const firstIdx = parseInt(firstEl.dataset.para, 10);
  const secondIdx = parseInt(secondEl.dataset.para, 10);
  if (Number.isNaN(firstIdx) || Number.isNaN(secondIdx)) return;
  if (secondIdx !== firstIdx + 1) {
    // אחרי רינדור האינדקסים רציפים; אם לא — רענון ואז ניסיון לפי DOM בלבד נכשל
    showToast("לא ניתן לאחד פסקאות אלה כרגע");
    return;
  }

  const firstSource = firstEl.dataset.source || "paragraph";
  const secondSource = secondEl.dataset.source || "paragraph";
  if (firstSource !== "paragraph" || secondSource !== "paragraph") {
    showToast("איחוד פסקאות אינו נתמך בשורות טבלה");
    return;
  }

  clearTimeout(state.editDebounceTimer);
  state.blockDomToServerSync = true;
  try {
    const result = await api("/merge-paragraph", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        paragraph_index: firstIdx,
        first_text: getParagraphPlainText(firstEl),
        second_text: getParagraphPlainText(secondEl),
      }),
    });
    const caret =
      result.caret_offset != null
        ? result.caret_offset
        : getParagraphPlainText(firstEl).length;
    await applyParagraphStructureResult(result, firstIdx, caret);
  } catch (e) {
    showToast(e.message);
  } finally {
    state.blockDomToServerSync = false;
  }
}

async function splitParagraphElement(el, offset) {
  if (state.blockDomToServerSync || state.replacing) return;
  const paraIdx = parseInt(el.dataset.para, 10);
  if (Number.isNaN(paraIdx)) return;
  if ((el.dataset.source || "paragraph") !== "paragraph") {
    showToast("פיצול פסקה אינו נתמך בשורות טבלה");
    return;
  }

  clearTimeout(state.editDebounceTimer);
  state.blockDomToServerSync = true;
  try {
    const result = await api("/split-paragraph", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        paragraph_index: paraIdx,
        offset,
        text: getParagraphPlainText(el),
      }),
    });
    const newIdx =
      result.new_paragraph_index != null
        ? result.new_paragraph_index
        : paraIdx + 1;
    await applyParagraphStructureResult(result, newIdx, 0);
  } catch (e) {
    showToast(e.message);
  } finally {
    state.blockDomToServerSync = false;
  }
}

function bindDocumentEditors() {
  if (docContent.dataset.editorsBound) return;
  docContent.dataset.editorsBound = "1";

  docContent.addEventListener("focusin", (e) => {
    const para = e.target.closest(".doc-paragraph[contenteditable]");
    if (!para) return;
    state.manualEditActive = true;
    state.editingParaIndex = parseInt(para.dataset.para, 10);
    clearTimeout(state.hoverTimer);
  });

  docContent.addEventListener("focusout", (e) => {
    const para = e.target.closest(".doc-paragraph[contenteditable]");
    if (!para) return;
    if (e.relatedTarget && para.contains(e.relatedTarget)) return;
    state.manualEditActive = false;
    state.editingParaIndex = null;
    // לא מסנכרנים ב-focusout — זה היה דורס החלפות
    // (מירוץ: focusout רץ לפני לחיצה על «החלף» ושולח טקסט ישן לשרת)
  });

  docContent.addEventListener("input", (e) => {
    const para = e.target.closest(".doc-paragraph[contenteditable]");
    if (!para) return;
    clearTimeout(state.editDebounceTimer);
    state.editDebounceTimer = setTimeout(() => {
      if (state.blockDomToServerSync || state.replacing) return;
      syncParagraphFromElement(para, { silent: true });
    }, 1200);
  });

  docContent.addEventListener("keydown", (e) => {
    const para = e.target.closest(".doc-paragraph[contenteditable=true]");
    if (!para || state.blockDomToServerSync || state.replacing) return;
    if (para.getAttribute("contenteditable") === "false") return;

    const sel = window.getSelection();
    if (!sel || !sel.isCollapsed || !sel.rangeCount) return;

    const offset = getCaretPlainOffset(para);
    if (offset == null) return;
    const textLen = getParagraphPlainText(para).length;

    if (e.key === "Delete" && offset >= textLen) {
      const next = nextEditableParagraph(para);
      if (!next) return;
      e.preventDefault();
      mergeParagraphElements(para, next, "forward");
      return;
    }

    if (e.key === "Backspace" && offset <= 0) {
      const prev = prevEditableParagraph(para);
      if (!prev) return;
      e.preventDefault();
      mergeParagraphElements(prev, para, "backward");
      return;
    }

    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      splitParagraphElement(para, offset);
    }
  });

  docContent.addEventListener("dblclick", (e) => {
    const para = e.target.closest(".doc-paragraph[data-para]");
    if (!para) return;
    // הפעלת עריכה ידנית — מסירים סימון זמנית בפסקה זו
    para.contentEditable = "true";
    para.focus();
  });

  docContent.addEventListener("mouseup", () => {
    rememberDocumentSelection();
  });

  docContent.addEventListener("keyup", (e) => {
    if (e.shiftKey || e.key === "Shift") {
      rememberDocumentSelection();
    }
  });

  document.addEventListener("selectionchange", () => {
    const anchor = window.getSelection()?.anchorNode;
    if (
      !docContent.contains(document.activeElement) &&
      !(anchor && docContent.contains(anchor))
    ) {
      return;
    }
    const captured = captureDocumentSelection();
    if (captured) state.docSelection = captured;
  });
}

bindDocumentEditors();

async function renderDocument(highlightMatches = []) {
  const matches = Array.isArray(highlightMatches) ? [...highlightMatches] : [];

  // בעת סימון ציטוט — לא עושים flush, כדי לא למחוק matches / לא לדרוס את הסימון
  if (!(state.skipFlushEdits || matches.length)) {
    if (state.manualEditActive && state.editingParaIndex != null) {
      await flushPendingEdits();
      applyQuoteHighlights(matches);
      return;
    }
    await flushPendingEdits();
  } else if (state.manualEditActive && state.editingParaIndex != null) {
    applyQuoteHighlights(matches);
    if (matches.length) afterLayout(() => scrollDocToQuote());
    return;
  }

  if (!state.paragraphs.length) {
    docContent.innerHTML = '<p class="placeholder">אין תוכן במסמך</p>';
    return;
  }

  const highlightParaIndices = new Set(
    matches.map((m) => Number(m.paragraph_index))
  );

  docContent.innerHTML = state.paragraphs
    .map((p) => {
      const paraIdx = Number(p.index);
      const isHighlighted = highlightParaIndices.has(paraIdx);
      const paraMatches = matches.filter(
        (m) => Number(m.paragraph_index) === paraIdx
      );
      const text = renderParagraphWithOptionalReplacement(
        p.text,
        paraIdx,
        paraMatches
      );
      const tableClass = p.source === "table" ? " doc-table-row" : "";
      const tableHint =
        p.source === "table"
          ? ' title="שורת טבלה — הפרידי בין תאים עם  |  אם צריך"'
          : "";
      // בזמן הצעת החלפה — contenteditable=false כדי שהסימון לא יימחק ע״י הדפדפן
      const editable = matches.length ? "false" : "true";
      return `<div class="doc-paragraph doc-editable${tableClass}${isHighlighted ? " highlighted" : ""}" data-para="${p.index}" data-source="${p.source || "paragraph"}" contenteditable="${editable}"${tableHint}>${text}</div>`;
    })
    .join("");

  if (matches.length) {
    const painted = docContent.querySelectorAll("mark.quote-match").length;
    if (!painted) {
      // נסיון חרום: צביעה מחדש לפי matched_text
      forcePaintMatches(matches);
    }
    afterLayout(() => scrollDocToQuote());
  }
}

function forcePaintMatches(matches) {
  for (const m of matches) {
    const el = docContent.querySelector(
      `.doc-paragraph[data-para="${m.paragraph_index}"]`
    );
    const para = state.paragraphs.find(
      (p) => Number(p.index) === Number(m.paragraph_index)
    );
    if (!el || !para) continue;
    el.innerHTML = renderParagraphText(para.text, [m]);
    el.classList.add("highlighted");
    el.contentEditable = "false";
  }
}

function applyQuoteHighlights(highlightMatches) {
  const matches = Array.isArray(highlightMatches) ? [...highlightMatches] : [];
  const highlightParaIndices = new Set(
    matches.map((m) => Number(m.paragraph_index))
  );

  docContent.querySelectorAll(".doc-paragraph[data-para]").forEach((el) => {
    const paraIdx = parseInt(el.dataset.para, 10);
    const para = state.paragraphs.find((p) => p.index === paraIdx);
    if (!para) return;

    // גם בזמן עריכה — מסמנים את הפסוק (contenteditable=false על ה-span שומר את הסימון)
    const paraMatches = matches.filter(
      (m) => Number(m.paragraph_index) === paraIdx
    );
    el.innerHTML = renderParagraphWithOptionalReplacement(
      para.text,
      paraIdx,
      paraMatches
    );
    el.classList.toggle("highlighted", highlightParaIndices.has(paraIdx));
  });
}

function updateSelectedRow(quoteId, extraClass = "") {
  quotesList.querySelectorAll(".quote-row").forEach((row) => {
    const id = parseInt(row.dataset.id, 10);
    const isSelected = id === quoteId;
    row.classList.toggle("selected", isSelected);
    row.classList.remove("locating", "not-found");
    if (isSelected && extraClass) row.classList.add(extraClass);
  });
}

function setProposalBanner(matchedText, found) {
  if (!proposalBanner || !proposalText) return;
  if (!found || !matchedText) {
    proposalBanner.classList.add("hidden");
    proposalText.textContent = "";
    return;
  }
  const preview =
    matchedText.length > 220 ? `${matchedText.slice(0, 220)}…` : matchedText;
  proposalText.textContent = preview;
  proposalBanner.classList.remove("hidden");
}

function restoreStatusBar() {
  statusBar.textContent = state.statusMessage || statusBar.textContent;
}

function statusClass(status) {
  if (status === "הוחלף") return "status-done";
  if (status === "דולג") return "status-skipped";
  return "";
}

function statusLabelClass(status) {
  if (status === "הוחלף") return "done";
  if (status === "דולג") return "skipped";
  return "pending";
}

function renderQuotes(filter = "") {
  const q = filter.trim().toLowerCase();
  const filtered = state.quotes.filter(
    (quote) =>
      !q ||
      (quote.plain_text || "").toLowerCase().includes(q) ||
      (quote.source || "").toLowerCase().includes(q) ||
      quote.status.includes(q)
  );

  if (!filtered.length) {
    const msg = state.quotes.length === 0
      ? "אין ציטוטים בקובץ"
      : "אין תוצאות לחיפוש";
    quotesList.innerHTML = `<p class="placeholder">${msg}</p>`;
    return;
  }

  quotesList.innerHTML = filtered
    .map((quote) => {
      const isSelected = quote.id === state.selectedQuoteId;
      const canAct = quote.status !== "הוחלף" && quote.status !== "דולג";
      const canReplace = canAct && !quote.replace_error && quote.can_replace !== false;
      const warning = quote.replace_error
        ? `<div class="quote-warning">${escapeHtml(quote.replace_error)}</div>`
        : "";
      const readyClass =
        canReplace && !quote.replace_error ? " quote-row--ready" : "";
      const vocalPreview =
        quote.vocalized_text && !quote.replace_error
          ? `<div class="quote-vocal" title="טקסט מנוקד שיוכנס בהחלפה">${escapeHtml(quote.vocalized_text)}</div>`
          : "";
      return `
    <div class="quote-row ${statusClass(quote.status)}${isSelected ? " selected" : ""}${quote.replace_error ? " quote-row--invalid" : ""}${readyClass}"
         data-id="${quote.id}">
      <div class="quote-row-body">
        <div class="quote-plain">${escapeHtml(quote.plain_text || "")}</div>
        ${vocalPreview}
        ${warning}
        <div class="quote-meta">
          <span>${escapeHtml(quote.source || "—")}</span>
          <span class="quote-status ${statusLabelClass(quote.status)}">${quote.status}</span>
        </div>
      </div>
      <div class="quote-row-actions">
        <button class="btn btn-gold btn-sm row-replace-btn" data-id="${quote.id}" ${!canReplace || state.replacing ? "disabled" : ""} title="${quote.replace_error ? escapeHtml(quote.replace_error) : ""}">החלף</button>
        <button class="btn btn-secondary btn-sm row-skip-btn" data-id="${quote.id}" ${!canAct || state.replacing ? "disabled" : ""}>דלג</button>
      </div>
    </div>`;
    })
    .join("");

  quotesList.querySelectorAll(".quote-row").forEach((row) => {
    const id = parseInt(row.dataset.id, 10);
    row.addEventListener("click", (e) => {
      if (e.target.closest(".row-replace-btn, .row-skip-btn")) return;
      selectQuote(id, true);
    });
  });

  quotesList.querySelectorAll(".row-replace-btn").forEach((btn) => {
    btn.addEventListener("click", (e) => {
      e.stopPropagation();
      doReplace(parseInt(btn.dataset.id, 10));
    });
  });

  quotesList.querySelectorAll(".row-skip-btn").forEach((btn) => {
    btn.addEventListener("click", (e) => {
      e.stopPropagation();
      doSkip(parseInt(btn.dataset.id, 10));
    });
  });
}

quotesList.addEventListener("mousedown", (e) => {
  if (!e.target.closest(".row-replace-btn, .row-skip-btn")) return;
  state.pendingSelection =
    resolveSelectionAgainstParagraph(captureDocumentSelection()) ||
    resolveSelectionAgainstParagraph(state.docSelection) ||
    state.docSelection;
  state.blockDomToServerSync = true;
  state.syncEpoch += 1;
  state.manualEditActive = false;
  state.editingParaIndex = null;
  clearTimeout(state.editDebounceTimer);
}, true);

searchInput.addEventListener("input", () => renderQuotes(searchInput.value));

quotesList.addEventListener("mouseenter", () => {
  // יציאה ממצב עריכה במסמך כדי לא לחסום ריחוף על הטבלה
  state.manualEditActive = false;
  state.editingParaIndex = null;
});

quotesList.addEventListener("mousemove", (e) => {
  if (state.replacing) return;
  const row = e.target.closest(".quote-row");
  if (!row) return;
  const id = parseInt(row.dataset.id, 10);
  if (id === state.hoverQuoteId) return;
  state.hoverQuoteId = id;
  scheduleSelectQuote(id);
});

quotesList.addEventListener("mouseleave", () => {
  state.hoverQuoteId = null;
  clearTimeout(state.hoverTimer);
});

function scheduleSelectQuote(quoteId) {
  clearTimeout(state.hoverTimer);
  state.hoverTimer = setTimeout(() => {
    selectQuote(quoteId, false);
  }, HOVER_DELAY_MS);
}

async function selectQuote(quoteId, isClick = false, force = false) {
  if (
    !isClick &&
    !force &&
    quoteId === state.selectedQuoteId &&
    state.currentMatches.length
  ) {
    await scrollPanelsToQuoteNow(quoteId);
    return;
  }

  const requestId = ++state.locateRequestId;
  state.selectedQuoteId = quoteId;
  state.lastReplacement = null;
  const quote = state.quotes.find((q) => q.id === quoteId);
  if (!quote) return;

  if (isClick || force) {
    renderQuotes(searchInput.value);
  }
  updateSelectedRow(quoteId, "locating");
  statusBar.textContent = "מחפש במסמך את הקטע להחלפה...";

  try {
    const loc = await api("/locate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ quote_id: quoteId }),
    });
    // מבטלים אם המשתמשת עברה לציטוט אחר, או אם יצאה בקשה חדשה יותר
    if (quoteId !== state.selectedQuoteId) return;
    if (requestId !== state.locateRequestId) return;

    // לא מרעננים את כל המסמך בכל ריחוף — זה מה שהאט מאוד
    // (רענון מלא רק אחרי החלפה/שמירה/טעינה)

    // אם הגיעו כמה מופעים — מסמנים את הראשון (זה שיוחלף), ושומרים את כולם
    const proposal = loc.proposal || (loc.matches && loc.matches[0]) || null;
    const matchesForPaint = proposal
      ? [proposal, ...(loc.matches || []).filter(
          (m) =>
            !(
              Number(m.paragraph_index) === Number(proposal.paragraph_index) &&
              Number(m.start) === Number(proposal.start) &&
              Number(m.end) === Number(proposal.end)
            )
        )]
      : loc.matches || [];

    state.currentMatches = matchesForPaint;
    updateSelectedRow(quoteId, loc.found ? "" : "not-found");
    restoreStatusBar();

    if (loc.found && proposal) {
      clearDocumentSelectionMemory();
      setProposalBanner(proposal.matched_text, true);
      statusBar.textContent = `מוצע להחלפה: ${proposal.matched_text.slice(0, 80)}${
        proposal.matched_text.length > 80 ? "…" : ""
      }`;
      state.skipFlushEdits = true;
      await renderDocument([proposal]);
      state.skipFlushEdits = false;
      await scrollPanelsToQuoteNow(quoteId);
      if (loc.total_matches > 1 && isClick) {
        showToast(`נמצאו ${loc.total_matches} מופעים — מציג את הראשון להחלפה`);
      }
    } else {
      state.currentMatches = [];
      setProposalBanner("", false);
      state.skipFlushEdits = true;
      await renderDocument();
      state.skipFlushEdits = false;
      afterLayout(() => scrollQuotesToRow(quoteId));
      if (isClick) {
        showToast(
          "לא נמצא קטע אוטומטי — סמני במסמך את מה להחליף ולחצי «החלף»",
          5000
        );
      }
      statusBar.textContent =
        "לא נמצא שידוך אוטומטי — סמני ידנית במסמך ואז «החלף»";
    }
  } catch (e) {
    if (quoteId === state.selectedQuoteId) {
      updateSelectedRow(quoteId, "not-found");
      setProposalBanner("", false);
      restoreStatusBar();
      showToast(e.message);
    }
  }
}

async function applyReplaceSuccess(quoteId, result) {
  if (result.paragraph_index != null && result.paragraph_text != null) {
    const para = state.paragraphs.find(
      (p) => p.index === result.paragraph_index
    );
    if (para) para.text = result.paragraph_text;
  }
  const quote = state.quotes.find((q) => q.id === quoteId);
  if (quote) quote.status = "הוחלף";

  const snippet = (result.replacement_text || "").slice(0, 72);
  const modeHint = result.is_manual ? " (לפי סימון)" : "";
  showToast(
    snippet
      ? `הוחלף${modeHint}: ${snippet}${result.replacement_text.length > 72 ? "…" : ""}`
      : `הוחלף${modeHint} — לחצי 'שמור מסמך'`
  );
  setDirty(true);
  state.currentMatches = [];
  clearDocumentSelectionMemory();
  if (result.replacement_text) {
    state.lastReplacement = {
      paragraph_index: result.paragraph_index,
      text: result.replacement_text,
    };
    setTimeout(() => {
      if (
        state.lastReplacement &&
        state.lastReplacement.text === result.replacement_text
      ) {
        state.lastReplacement = null;
        renderDocument(state.currentMatches);
      }
    }, 8000);
  }

  // עדכון מהשרת ואז מעבר לציטוט הבא — מסומן ובמרכז
  try {
    const [docData, quotesData] = await Promise.all([
      api("/document"),
      api("/quotes"),
    ]);
    state.paragraphs = docData.paragraphs;
    state.quotes = quotesData.quotes;
  } catch (_) {
    /* המסך כבר מעודכן מקומית */
  }

  state.skipFlushEdits = true;
  await renderDocument();
  state.skipFlushEdits = false;
  renderQuotes(searchInput.value);

  await advanceToNextQuote(quoteId);
}

async function doReplace(quoteId) {
  if (state.replacing) return;
  state.replacing = true;
  state.blockDomToServerSync = true;
  state.syncEpoch += 1;
  state.manualEditActive = false;
  state.editingParaIndex = null;
  clearTimeout(state.editDebounceTimer);

  // רק סימון מכוון לפני «החלף» (mousedown) או בחירה פעילה כרגע —
  // לא משתמשים ב-docSelection ישן כדי לא לדרוס איתור אוטומטי
  let manualSel = resolveSelectionAgainstParagraph(
    state.pendingSelection || captureDocumentSelection()
  );
  state.pendingSelection = null;

  renderQuotes(searchInput.value);

  try {
    if (
      !manualSel &&
      (state.selectedQuoteId !== quoteId || !state.currentMatches.length)
    ) {
      await selectQuote(quoteId, true);
    } else {
      state.selectedQuoteId = quoteId;
    }

    if (!manualSel && !state.currentMatches.length) {
      // נסיון אחרון: בחירה ישנה רק אם אין איתור אוטומטי
      manualSel = resolveSelectionAgainstParagraph(state.docSelection);
      if (!manualSel) {
        showToast(
          "סמני במסמך את הקטע להחלפה, ואז לחצי שוב על «החלף»",
          5000
        );
        return;
      }
    }

    const body = {
      quote_id: quoteId,
      match_index: 0,
      ...selectionPayload(manualSel),
    };

    const result = await api("/replace", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });

    if (result.success) {
      await applyReplaceSuccess(quoteId, result);
    } else {
      showToast(result.error || "שגיאה בהחלפה");
    }
  } catch (e) {
    showToast(e.message);
  } finally {
    state.blockDomToServerSync = false;
    state.replacing = false;
    renderQuotes(searchInput.value);
  }
}

async function doSkip(quoteId) {
  state.blockDomToServerSync = true;
  clearTimeout(state.editDebounceTimer);
  if (state.selectedQuoteId !== quoteId) {
    await selectQuote(quoteId, false);
  }
  try {
    await api("/skip", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ quote_id: quoteId }),
    });
    showToast("סומן כ'דולג'");
    state.currentMatches = [];
    await refreshAll({ skipFlushEdits: true });
    await advanceToNextQuote(quoteId);
  } catch (e) {
    showToast(e.message);
  } finally {
    state.blockDomToServerSync = false;
  }
}

async function doUndo() {
  state.blockDomToServerSync = true;
  clearTimeout(state.editDebounceTimer);
  try {
    const result = await api("/undo", { method: "POST" });
    if (result.success) {
      showToast("בוטל");
      setDirty(true);
      await refreshAll({ skipFlushEdits: true });
      renderQuotes(searchInput.value);
    } else {
      showToast(result.error || "אין מה לבטל");
    }
  } catch (e) {
    showToast(e.message);
  } finally {
    state.blockDomToServerSync = false;
  }
}

undoBtn.addEventListener("click", doUndo);

document.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z" && !e.shiftKey) {
    const tag = (e.target.tagName || "").toLowerCase();
    if (tag === "input" || tag === "textarea") return;
    if (e.target.closest?.(".doc-paragraph[contenteditable]")) return;
    e.preventDefault();
    if (!undoBtn.disabled) doUndo();
  }
});

saveBtn.addEventListener("click", doSave);
saveBtnSticky.addEventListener("click", doSave);

async function doSave() {
  try {
    const result = await api("/save", { method: "POST" });
    if (!result.success) return;

    if (!result.saved) {
      showToast(result.message || "אין שינויים");
      return;
    }

    const res = await fetch("/api/download");
    if (!res.ok) throw new Error("שגיאה בקבלת הקובץ לשמירה");
    const blob = await res.blob();
    const filename = state.docxFile?.name || result.docx_name || "document.docx";

    let savedOk = false;
    if (state.docxFileHandle) {
      try {
        await writeBlobToHandle(state.docxFileHandle, blob);
        showToast(`נשמר בקובץ המקורי: ${state.docxFileHandle.name}`);
        setDirty(false);
        savedOk = true;
      } catch {
        showToast("לא ניתן לכתוב לקובץ המקורי — מוריד עותק");
      }
    }

    if (!savedOk && window.showSaveFilePicker) {
      try {
        const handle = await window.showSaveFilePicker({
          suggestedName: filename,
          types: [
            {
              description: "Word",
              accept: {
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document":
                  [".docx"],
              },
            },
          ],
        });
        await writeBlobToHandle(handle, blob);
        state.docxFileHandle = handle;
        showToast("המסמך נשמר בהצלחה");
        setDirty(false);
        savedOk = true;
      } catch (e) {
        if (e.name === "AbortError") {
          showToast("השמירה בוטלה");
          return;
        }
      }
    }

    if (!savedOk) {
      await downloadDocxBlob(filename);
      showToast("הקובץ הורד — שמרי אותו במקום המסמך המקורי");
      setDirty(false);
      savedOk = true;
    }

    // אחרי שמירה — נקה בחירות ישנות ומאתר מחדש את הציטוט הנוכחי כדי להמשיך
    clearDocumentSelectionMemory();
    state.blockDomToServerSync = false;
    state.replacing = false;
    const resumeId =
      state.selectedQuoteId ??
      findNextPendingQuote(-1)?.id ??
      null;
    if (resumeId != null) {
      const q = state.quotes.find((x) => x.id === resumeId);
      if (q && q.status === "ממתין") {
        await selectQuote(resumeId, false, true);
      } else {
        const next = findNextPendingQuote(resumeId);
        if (next) await selectQuote(next.id, false, true);
      }
    }
  } catch (e) {
    showToast(e.message);
  }
}

downloadBtn.addEventListener("click", () => {
  window.location.href = "/api/download";
});

function escapeHtml(str) {
  const div = document.createElement("div");
  div.textContent = str;
  return div.innerHTML;
}
