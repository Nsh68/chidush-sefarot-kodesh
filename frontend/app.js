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
  lastChapterBase: "",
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
  /** עוגן ידני: אינדקס מילה ב-Word מול מיקום תוכן ב-PDF */
  pdfSyncAnchorWordIndex: 0,
  pdfSyncAnchorContentY: 0,
  pdfSyncLastWordIndex: null,
  pdfSyncTimer: null,
  /** אחרי יישור ידני — לא לזוז עד שהסמן בטקסט זז ממילת העוגן */
  pdfSyncFrozen: true,
  pdfSyncIgnoreUntil: 0,
  /** בזמן שמירה — לא לקפוץ עם Word/PDF/ציטוטים */
  freezeViewScroll: false,
  /** שמירה אוטומטית רציפה */
  autosaveTimer: null,
  autosaveInFlight: false,
  autosavePending: false,
  autosaveHintShown: false,
  lastAutosaveAt: 0,
  scrollSyncLock: false,
  panels: {
    doc: true,
    pdf: true,
    quotes: true,
  },
  activeScreen: "edit",
  ocrJobId: null,
  ocrPollTimer: null,
  ocrPdfPageCount: 0,
  project: null,
  /** הקראת Word דרך OpenAI TTS (שרת) */
  ttsStatus: "idle",
  ttsQueue: [],
  ttsQueueIndex: 0,
  ttsAudio: null,
  ttsObjectUrl: null,
  ttsTokens: [],
  ttsWordIndex: 0,
  ttsPaintedParaIndex: null,
  ttsPaintedFromOffset: 0,
  ttsConfigured: null,
  ttsLoading: false,
  ttsPrefetch: {},
  /** תוכנית הקראה אחרונה מהסמן/סימון — נשמרת כי לחיצה על הכפתור מורידה פוקוס */
  ttsReadPlan: null,
};

const SCROLL_DURATION_MS = 500;
const SCROLL_COOLDOWN_MS = 250;
const PDF_LINES_AROUND = 2;
const PDF_ASSUMED_LINES_PER_PAGE = 42;
const PDF_HIGHLIGHT_FRACTION =
  (PDF_LINES_AROUND * 2 + 1) / PDF_ASSUMED_LINES_PER_PAGE;
/** מיקום המלבן בחלון ה-PDF (0=למעלה) — גבוה, קרוב לראש. */
const PDF_MARKER_VIEW_RATIO = 0.06;

function setDirty(isDirty) {
  state.dirty = isDirty;
  saveBtn.disabled = !isDirty;
  saveBtnSticky.disabled = !isDirty;
  downloadBtn.disabled = !state.loaded;
  if (saveAsBtn) saveAsBtn.disabled = !state.loaded;
  if (isDirty) {
    dirtyHint.textContent = "יש שינויים שלא נשמרו";
    dirtyHint.dataset.tone = "";
    dirtyHint.classList.remove("hidden");
    scheduleAutosave();
  } else {
    dirtyHint.classList.add("hidden");
  }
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
const pdfAlignCaretBtn = $("#pdf-align-caret-btn");
const pdfTitleName = $("#pdf-title-name");
const workspace = $("#screen-edit");
const workspaceEmpty = $("#workspace-empty");
const screenPrep = $("#screen-prep");
const editFileControls = $("#edit-file-controls");
const saveBar = $("#save-bar");
const navPrepBtn = $("#nav-prep-btn");
const navEditBtn = $("#nav-edit-btn");
const prepPdfInput = $("#prep-pdf-input");
const prepPdfName = $("#prep-pdf-name");
const ocrPageStart = $("#ocr-page-start");
const ocrPageEnd = $("#ocr-page-end");
const ocrPageInfo = $("#ocr-page-info");
const ocrChapterTitle = $("#ocr-chapter-title");
const ocrStartBtn = $("#ocr-start-btn");
const ocrResumeBtn = $("#ocr-resume-btn");
const ocrDownloadBtn = $("#ocr-download-btn");
const ocrProgress = $("#ocr-progress");
const ocrProgressFill = $("#ocr-progress-fill");
const ocrProgressText = $("#ocr-progress-text");
const ocrResult = $("#ocr-result");
const ocrNotice = $("#ocr-notice");
const ocrDetails = $("#ocr-details");
const splitBookBtn = $("#split-book-btn");
const pickChapterPdfBtn = $("#pick-chapter-pdf-btn");
const sourcesExistingBtn = $("#sources-existing-btn");
const sourcesUploadWordBtn = $("#sources-upload-word-btn");
const sourcesResult = $("#sources-result");
const prepGoEditBtn = $("#prep-go-edit-btn");
const projectBookName = $("#project-book-name");
const projectCreateBtn = $("#project-create-btn");
const projectPathInput = $("#project-path-input");
const projectOpenPathBtn = $("#project-open-path-btn");
const projectExistingSelect = $("#project-existing-select");
const projectOpenExistingBtn = $("#project-open-existing-btn");
const projectBrowseBtn = $("#project-browse-btn");
const projectStatus = $("#project-status");
const chapterSelect = $("#chapter-select");
const loadChapterBtn = $("#load-chapter-btn");
const docPanel = $("#doc-panel");
const quotesPanel = $("#quotes-panel");
const pdfDivider = $("#pdf-divider");
const quotesDivider = $("#quotes-divider");
const undoBtn = $("#undo-btn");
const newWorkspaceBtn = $("#new-workspace-btn");
const ttsPlayBtn = $("#tts-play-btn");
const ttsStopBtn = $("#tts-stop-btn");
const saveBtn = $("#save-btn");
const saveBtnSticky = $("#save-btn-sticky");
const saveAsBtn = $("#save-as-btn");
const dirtyHint = $("#dirty-hint");
const downloadBtn = $("#download-btn");
const statusBar = $("#status-bar");
const docContent = $("#doc-content");
const quotesList = $("#quotes-list");
const searchInput = $("#search-input");
const niqqudToggle = $("#niqqud-toggle");
const toast = $("#toast");
const proposalBanner = $("#proposal-banner");
const proposalText = $("#proposal-text");

const SCREEN_STORAGE_KEY = "chidushLastScreen";
const PROJECT_PATH_STORAGE_KEY = "chidushLastProjectPath";

function setActiveScreen(screen, options = {}) {
  const next = screen === "prep" ? "prep" : "edit";
  state.activeScreen = next;
  if (screenPrep) screenPrep.classList.toggle("hidden", next !== "prep");
  if (workspace) workspace.classList.toggle("hidden", next !== "edit");
  if (editFileControls) editFileControls.classList.toggle("hidden", next !== "edit");
  if (saveBar) saveBar.classList.toggle("hidden-by-screen", next !== "edit");
  document.body.classList.toggle("prep-active", next === "prep");
  if (navPrepBtn) navPrepBtn.classList.toggle("active", next === "prep");
  if (navEditBtn) navEditBtn.classList.toggle("active", next === "edit");
  try {
    localStorage.setItem(SCREEN_STORAGE_KEY, next);
  } catch {
    /* ignore */
  }
  if (!options.silent) {
    statusBar.textContent =
      next === "prep"
        ? "מסך הכנת קבצים — PDF ל־Word ומקורות"
        : state.statusMessage || "מסך עריכה — Word / PDF / ציטוטים";
  }
  if (next === "prep" && options.refreshOcr !== false) {
    refreshProjectAndOcr();
  }
  // מעבר לעריכה: השלמת PDF/Word/Excel עם אותו שם־בסיס
  if (next === "edit" && options.loadRelated !== false) {
    ensureRelatedFilesForEdit({ silent: true }).catch(() => {});
  }
}

function initScreenFromStorage() {
  let saved = "edit";
  try {
    saved = localStorage.getItem(SCREEN_STORAGE_KEY) || "edit";
  } catch {
    saved = "edit";
  }
  setActiveScreen(saved, { silent: true });
}

let toastHideTimer = null;
function showToast(msg, duration = 3500, opts = {}) {
  const persistent = opts.persistent === true || duration === 0;
  const isError = opts.error === true;
  clearTimeout(toastHideTimer);

  toast.classList.toggle("toast-error", isError);
  toast.innerHTML = "";
  const msgSpan = document.createElement("span");
  msgSpan.className = "toast-msg";
  msgSpan.textContent = msg;
  toast.appendChild(msgSpan);

  if (persistent) {
    const closeBtn = document.createElement("button");
    closeBtn.className = "toast-close";
    closeBtn.type = "button";
    closeBtn.setAttribute("aria-label", "סגור הודעה");
    closeBtn.textContent = "×";
    closeBtn.addEventListener("click", () => toast.classList.add("hidden"));
    toast.appendChild(closeBtn);
  }

  toast.classList.remove("hidden");
  if (!persistent) {
    toastHideTimer = setTimeout(() => toast.classList.add("hidden"), duration);
  }
}

// הודעת שגיאה: ניגודיות גבוהה ונשארת עד שהמשתמש סוגר אותה ידנית
function showError(msg) {
  showToast(msg, 0, { error: true, persistent: true });
}

const SESSION_STORAGE_KEY = "chidush_session_id";

function createSessionId() {
  if (window.crypto && typeof window.crypto.randomUUID === "function") {
    return window.crypto.randomUUID();
  }
  return `s-${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

function forceNewSessionId() {
  const id = createSessionId();
  try {
    sessionStorage.setItem(SESSION_STORAGE_KEY, id);
  } catch {
    window.__chidushSessionId = id;
  }
  window.__chidushNewWorkspace = true;
  return id;
}

function getSessionId() {
  try {
    const params = new URLSearchParams(window.location.search);
    if (params.get("workspace") === "new") {
      const id = forceNewSessionId();
      params.delete("workspace");
      const qs = params.toString();
      const next = `${window.location.pathname}${qs ? `?${qs}` : ""}${window.location.hash || ""}`;
      window.history.replaceState({}, "", next);
      return id;
    }
    let id = sessionStorage.getItem(SESSION_STORAGE_KEY);
    if (!id) {
      id = createSessionId();
      sessionStorage.setItem(SESSION_STORAGE_KEY, id);
    }
    return id;
  } catch {
    if (!window.__chidushSessionId) {
      window.__chidushSessionId = createSessionId();
    }
    return window.__chidushSessionId;
  }
}

function rememberSessionFromResponse(res) {
  const id =
    res.headers.get("X-Session-Override") || res.headers.get("X-Session-Id");
  if (!id) return;
  try {
    sessionStorage.setItem(SESSION_STORAGE_KEY, id);
  } catch {
    window.__chidushSessionId = id;
  }
}

function openNewWorkspaceWindow() {
  const url = `${window.location.origin}${window.location.pathname}?workspace=new`;
  window.open(url, "_blank", "noopener,noreferrer");
}

function sessionHeaders(extra = {}) {
  return {
    ...extra,
    "X-Session-Id": getSessionId(),
  };
}

async function apiFetch(path, options = {}) {
  const headers = new Headers(options.headers || {});
  headers.set("X-Session-Id", getSessionId());
  const res = await fetch(`/api${path}`, { ...options, headers });
  rememberSessionFromResponse(res);
  return res;
}

async function api(path, options = {}) {
  const res = await apiFetch(path, options);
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

/** אם השרת איבד את הסשן (למשל אחרי reload) — מעלה מחדש את הקבצים הפתוחים במסך. */
async function ensureServerSession(options = {}) {
  const force = options.force === true;
  let st = null;
  try {
    st = await api("/status");
  } catch {
    st = null;
  }

  // השרת כבר מכיר את ה-Word (למשל אחרי שחזור מדיסק) — רק משלימים ציטוטים/PDF
  if (st?.has_docx && !force) {
    if (state.quotesLoaded && !st.has_quotes && state.quotesFile) {
      await loadQuotesOnly();
    }
    if (state.pdfFile && !st.has_pdf) {
      await uploadPdfToSession(state.pdfFile);
    }
    return st;
  }

  if (st?.has_docx && force && !state.docxFile) {
    return st;
  }

  if (state.docxFile) {
    const prevQuotes = state.quotesLoaded;
    const prevPdf = state.pdfFile;
    await loadDocxOnly();
    if (prevQuotes && state.quotesFile) await loadQuotesOnly();
    if (prevPdf) await uploadPdfToSession(prevPdf);
    showToast("הסשן שוחזר — אפשר להמשיך לעבוד", 2500);
    return api("/status");
  }

  if (st?.has_docx) return st;
  throw new Error("יש לטעון קובץ Word תחילה");
}

async function apiWithSessionRetry(path, options = {}) {
  try {
    return await api(path, options);
  } catch (e) {
    const msg = String(e.message || e);
    const needsWord = /יש לטעון קובץ Word/i.test(msg);
    const needsQuotes = /יש לטעון קובץ ציטוטים/i.test(msg);
    if (!needsWord && !needsQuotes) throw e;
    if (!state.docxFile && !state.loaded && !state.quotesFile) throw e;
    await ensureServerSession({ force: needsWord });
    if (needsQuotes && state.quotesFile) {
      await loadQuotesOnly();
    }
    return api(path, options);
  }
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
      "בחרי Word, Excel ו/או PDF — כל קובץ נטען בנפרד. אפשר לפתוח כמה טאבים במקביל (כל טאב = סשן נפרד)";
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
    // Word לבד — חלון מסמך ברוחב מלא; PDF/ציטוטים ייפתחו כשייטענו
    if (!state.pdfDoc) setPanelOpen("pdf", false);
    if (!state.quotesLoaded) setPanelOpen("quotes", false);
    await renderDocument();

    undoBtn.disabled = false;
    downloadBtn.disabled = false;
    setDirty(false);
    updateStatusBar();
    updateSourcesButtons();
    updateTtsButtons();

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
    tryLoadRelatedByBase(state.docxName);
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
    tryLoadRelatedByBase(state.quotesName);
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
    setDocxFileHandle(null);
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
      await setDocxFileHandle(handle);
      // מבקשים הרשאת כתיבה כבר בפתיחה — כדי ששמירות הבאות יהיו שקטות
      await ensureDocxWriteAccess(handle);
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
  const res = await apiFetch("/download");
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

const DOCX_HANDLE_DB = "chidushDocxHandles";
const DOCX_HANDLE_STORE = "handles";
const DOCX_HANDLE_KEY = "current";

function openDocxHandleDb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DOCX_HANDLE_DB, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(DOCX_HANDLE_STORE)) {
        db.createObjectStore(DOCX_HANDLE_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error("IndexedDB"));
  });
}

async function persistDocxFileHandle(handle) {
  if (!handle || !window.indexedDB) return;
  try {
    const db = await openDocxHandleDb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(DOCX_HANDLE_STORE, "readwrite");
      tx.objectStore(DOCX_HANDLE_STORE).put(handle, DOCX_HANDLE_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    /* דפדפן ללא תמיכה בהידית ב-IDB */
  }
}

async function loadPersistedDocxFileHandle() {
  if (!window.indexedDB) return null;
  try {
    const db = await openDocxHandleDb();
    const handle = await new Promise((resolve, reject) => {
      const tx = db.transaction(DOCX_HANDLE_STORE, "readonly");
      const req = tx.objectStore(DOCX_HANDLE_STORE).get(DOCX_HANDLE_KEY);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return handle || null;
  } catch {
    return null;
  }
}

async function clearPersistedDocxFileHandle() {
  if (!window.indexedDB) return;
  try {
    const db = await openDocxHandleDb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(DOCX_HANDLE_STORE, "readwrite");
      tx.objectStore(DOCX_HANDLE_STORE).delete(DOCX_HANDLE_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    /* ignore */
  }
}

async function ensureDocxWriteAccess(handle) {
  if (!handle) return false;
  const opts = { mode: "readwrite" };
  try {
    if (typeof handle.queryPermission === "function") {
      const q = await handle.queryPermission(opts);
      if (q === "granted") return true;
    }
    if (typeof handle.requestPermission === "function") {
      const r = await handle.requestPermission(opts);
      return r === "granted";
    }
    // דפדפנים ישנים — ננסה לכתוב ונלמד מהשגיאה
    return true;
  } catch {
    return false;
  }
}

async function setDocxFileHandle(handle) {
  state.docxFileHandle = handle || null;
  if (handle) {
    await persistDocxFileHandle(handle);
  } else {
    await clearPersistedDocxFileHandle();
  }
}

/** בודק שהידית מצביעה על אותו מסמך שפתוח עכשיו (מונע שמירה לקובץ שגוי). */
function handleMatchesCurrentDoc(handle) {
  if (!handle) return false;
  const current = (state.docxName || state.docxFile?.name || "").trim();
  if (!current) return true; // אין למה להשוות — לא חוסמים
  return (handle.name || "").trim() === current;
}

/**
 * שמירה לקובץ הידוע; מחזיר:
 *  "ok"        — נכתב ואומת
 *  "mismatch"  — הידית מצביעה על קובץ אחר (לא כתבנו)
 *  "denied"    — אין הרשאת כתיבה
 *  "failed"    — הכתיבה נכשלה/לא אומתה
 */
async function saveBlobToKnownDocx(blob) {
  const handle = state.docxFileHandle;
  if (!handle) return "failed";
  if (!handleMatchesCurrentDoc(handle)) return "mismatch";

  const allowed = await ensureDocxWriteAccess(handle);
  if (!allowed) return "denied";

  await writeBlobToHandle(handle, blob);

  // אימות: קוראים את הקובץ מהדיסק ומשווים גודל — כדי לא לשקר "נשמר"
  let written = null;
  try {
    written = await handle.getFile();
  } catch {
    written = null;
  }
  if (!written) return "failed";
  if (blob.size > 0 && Math.abs(written.size - blob.size) > 2) {
    return "failed";
  }

  state.docxFile = written;
  await persistDocxFileHandle(handle);
  return "ok";
}

/* ============ שמירה אוטומטית רציפה ============ */

const AUTOSAVE_DEBOUNCE_MS = 1200;
const AUTOSAVE_MIN_GAP_MS = 1500;

function setSaveHint(text, tone = "") {
  if (!dirtyHint) return;
  dirtyHint.textContent = text;
  dirtyHint.classList.remove("hidden");
  dirtyHint.dataset.tone = tone;
}

function hideSaveHint() {
  if (dirtyHint) dirtyHint.classList.add("hidden");
}

/** האם ניתן לכתוב אוטומטית לקובץ של המשתמשת (בלי לבקש הרשאה ברקע). */
async function autosaveTargetReady() {
  const handle = state.docxFileHandle;
  if (!handle) return false;
  if (!handleMatchesCurrentDoc(handle)) return false;
  try {
    if (typeof handle.queryPermission === "function") {
      return (await handle.queryPermission({ mode: "readwrite" })) === "granted";
    }
  } catch {
    return false;
  }
  return true;
}

function scheduleAutosave() {
  if (!state.loaded) return;
  if (state.autosaveInFlight) {
    state.autosavePending = true;
    return;
  }
  clearTimeout(state.autosaveTimer);
  const since = Date.now() - (state.lastAutosaveAt || 0);
  const wait = Math.max(AUTOSAVE_DEBOUNCE_MS, AUTOSAVE_MIN_GAP_MS - since);
  state.autosaveTimer = setTimeout(() => {
    runAutosave().catch(() => {});
  }, wait);
}

async function runAutosave() {
  if (!state.loaded || state.autosaveInFlight) return;
  if (state.replacing) {
    state.autosavePending = true;
    return;
  }

  const ready = await autosaveTargetReady();
  if (!ready) {
    // העבודה מוגנת בשרת גם ללא ידית לקובץ — מודיעים פעם אחת בלבד
    if (state.dirty && !state.autosaveHintShown) {
      state.autosaveHintShown = true;
      setSaveHint("שינויים נשמרים בשרת — לחצי «שמור מסמך» לעדכון קובץ ה-Word");
    }
    return;
  }

  state.autosaveInFlight = true;
  const handle = state.docxFileHandle;
  try {
    await flushPendingEdits();
    const res = await apiFetch("/download");
    if (!res.ok) throw new Error("download failed");
    const blob = await res.blob();
    await writeBlobToHandle(handle, blob);
    const written = await handle.getFile();
    if (blob.size > 0 && Math.abs(written.size - blob.size) > 2) {
      throw new Error("write not verified");
    }
    state.docxFile = written;
    state.lastAutosaveAt = Date.now();
    state.dirty = false;
    saveBtn.disabled = true;
    saveBtnSticky.disabled = true;
    const t = new Date().toLocaleTimeString("he-IL", {
      hour: "2-digit",
      minute: "2-digit",
    });
    setSaveHint(`נשמר אוטומטית ${t}`, "ok");
  } catch (e) {
    console.warn("autosave failed", e);
    setSaveHint("שמירה אוטומטית נכשלה — לחצי «שמור מסמך»", "error");
  } finally {
    state.autosaveInFlight = false;
    state.lastAutosaveAt = Date.now();
    if (state.autosavePending) {
      state.autosavePending = false;
      scheduleAutosave();
    }
  }
}

// גיבוי נוסף: שמירה תקופתית גם אם לא זוהה שינוי בממשק
setInterval(() => {
  if (state.loaded && state.dirty && !state.autosaveInFlight) {
    runAutosave().catch(() => {});
  }
}, 15000);

// יציאה מהדף בזמן שיש שינוי שלא נכתב לקובץ — אזהרה
window.addEventListener("beforeunload", (e) => {
  if (state.loaded && state.dirty) {
    e.preventDefault();
    e.returnValue = "";
  }
});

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
  if (pdfAlignCaretBtn) pdfAlignCaretBtn.disabled = true;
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

async function renderPdfPages(pdf, options = {}) {
  if (!pdfPages) return;
  const resetToTop = options.resetToTop === true;
  const savedScroll = resetToTop ? 0 : pdfPages.scrollTop;
  const savedAnchorY = state.pdfSyncAnchorContentY || 0;
  const savedAnchorWord = state.pdfSyncAnchorWordIndex || 0;
  const savedLastWord = state.pdfSyncLastWordIndex;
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
    if (resetToTop) {
      setPdfScrollToContentY(0);
      capturePdfSyncAnchorAtWord(0);
    } else {
      pdfPages.scrollTop = savedScroll;
      state.pdfSyncAnchorContentY = savedAnchorY;
      state.pdfSyncAnchorWordIndex = savedAnchorWord;
      state.pdfSyncLastWordIndex = savedLastWord;
    }
    showPdfSyncMarker();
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
  if (pdfAlignCaretBtn) pdfAlignCaretBtn.disabled = false;
  await renderPdfPages(pdf, { resetToTop: true });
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
    if (prepPdfName) prepPdfName.textContent = state.pdfName;
    if (state.activeScreen === "prep") {
      refreshPrepPdfInfo();
    } else if (ocrStartBtn) {
      ocrStartBtn.disabled = false;
    }
    tryLoadRelatedByBase(state.pdfName);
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

function unloadQuotesFromMemory() {
  /** משחרר מערך ציטוטים + DOM של הטבלה/חיפוש כשסוגרים את החלון. */
  state.quotes = [];
  state.quotesLoaded = false;
  state.quotesFile = null;
  state.quotesName = "";
  state.selectedQuoteId = null;
  state.currentMatches = [];
  state.hoverQuoteId = null;
  if (searchInput) {
    searchInput.value = "";
    searchInput.disabled = true;
  }
  if (quotesList) {
    quotesList.innerHTML =
      `<p class="placeholder">הציטוטים שוחררו מהזיכרון. בחרי שוב קובץ Excel בסרגל כדי לטעון מחדש.</p>`;
  }
  // מאפשר לבחור שוב את אותו קובץ (change לא נורה אם הערך זהה)
  if (quotesInput) quotesInput.value = "";
  updateStatusBar();
}

function setPanelOpen(panelKey, open) {
  if (!(panelKey in state.panels)) return;
  state.panels[panelKey] = !!open;
  if (panelKey === "quotes" && !open) {
    setProposalBanner("", false);
    // סגירת טבלת ציטוטים = עריכת Word חופשית + שחרור זיכרון (מערך/חיפוש/DOM)
    unloadQuotesFromMemory();
    if (state.loaded) {
      renderDocument().catch(() => {});
    }
  }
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

/**
 * ספירת מילים אמיתית (לא שורות/פסקאות):
 * מורידים ניקוד, מפצלים לפי רווחים וסימני פיסוק.
 */
function stripNiqqudForCount(text) {
  return String(text || "").replace(/[\u0591-\u05C7]/g, "");
}

function countDocWords(text) {
  const clean = stripNiqqudForCount(text)
    .replace(/[^\u0590-\u05FFa-zA-Z0-9\s]+/g, " ")
    .trim();
  if (!clean) return 0;
  return clean.split(/\s+/).filter(Boolean).length;
}

function wordsInPrefix(text, charOffset) {
  const off = Math.max(0, Math.min(Number(charOffset) || 0, (text || "").length));
  return countDocWords((text || "").slice(0, off));
}

/** אינדקס מילה מוחלט מתחילת המסמך עד הסמן. */
function getCaretWordIndex(paraIndex, charOffset = 0) {
  let index = 0;
  for (const p of state.paragraphs) {
    const text = p.text || "";
    if (Number(p.index) < Number(paraIndex)) {
      index += countDocWords(text);
    } else if (Number(p.index) === Number(paraIndex)) {
      index += wordsInPrefix(text, charOffset);
      break;
    }
  }
  return index;
}

function totalDocWords() {
  return state.paragraphs.reduce((sum, p) => sum + countDocWords(p.text || ""), 0);
}

function progressFromParagraph(paraIndex, charOffset = 0) {
  const total = totalDocWords();
  if (!total) return 0;
  return clamp01(getCaretWordIndex(paraIndex, charOffset) / total);
}

function progressFromCaretWords(paraIndex, charOffset = 0) {
  return progressFromParagraph(paraIndex, charOffset);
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

function getPdfContentYUnderMarker() {
  if (!pdfPages) return 0;
  return pdfPages.scrollTop + PDF_MARKER_VIEW_RATIO * pdfPages.clientHeight;
}

function setPdfScrollToContentY(contentY) {
  if (!pdfPages) return;
  const markerY = PDF_MARKER_VIEW_RATIO * pdfPages.clientHeight;
  const maxScroll = Math.max(0, pdfPages.scrollHeight - pdfPages.clientHeight);
  pdfPages.scrollTop = Math.max(0, Math.min(maxScroll, contentY - markerY));
}

function getPdfContentRatioUnderMarker() {
  if (!pdfPages) return 0;
  return clamp01(getPdfContentYUnderMarker() / Math.max(1, pdfPages.scrollHeight));
}

/**
 * עוגן = (מילת הסמן ב-Word, מיקום תחת המלבן ב-PDF).
 * נקבע רק בגרירת מלבן / איפוס / מעבר ציטוט — לא בלחיצת עכבר.
 */
function capturePdfSyncAnchorAtWord(wordIndex) {
  const idx = Math.max(0, Number(wordIndex) || 0);
  state.pdfSyncAnchorWordIndex = idx;
  state.pdfSyncAnchorContentY = getPdfContentYUnderMarker();
  state.pdfSyncLastWordIndex = idx;
  state.pdfSyncFrozen = false;
  state.pdfSyncIgnoreUntil = Date.now() + 300;
}

function resetPdfSyncOffset() {
  state.pdfSyncOffsetRatio = 0;
  savePdfSyncOffset();
  setPdfScrollToContentY(0);
  capturePdfSyncAnchorAtWord(0);
  showPdfSyncMarker();
  showToast("יישור PDF אופס לראש המסמך");
}

/**
 * מזיז PDF רק לפי הפרש מילים מעוגן הגרירה.
 * עכבר לא משנה עוגן ולא מזיז PDF.
 */
function syncPdfToWordCaret(options = {}) {
  if (!docContent || !pdfPages || !state.pdfDoc) return;
  if (state.freezeViewScroll && !options.ignoreFreeze) return;
  if (state.pdfDragging && !options.ignoreFreeze) return;
  if (state.scrollSyncLock && !options.force && !options.ignoreFreeze) return;

  // עכבר — לא נוגע ב-PDF בכלל
  if (options.fromMouse && !options.ignoreFreeze) return;

  let wordIndex = options.wordIndex;
  let paraEl = options.paraEl || null;

  if (wordIndex == null) {
    const selInfo = capturePdfSelectionProgress();
    if (!selInfo) return;
    wordIndex = getCaretWordIndex(selInfo.paraIndex, selInfo.charOffset);
    paraEl = selInfo.paraEl;
  }

  wordIndex = Math.max(0, Number(wordIndex) || 0);

  if (
    !options.force &&
    !options.ignoreFreeze &&
    state.pdfSyncLastWordIndex != null &&
    wordIndex === state.pdfSyncLastWordIndex
  ) {
    return;
  }

  const total = Math.max(1, totalDocWords());
  const pxPerWord = Math.max(1, pdfPages.scrollHeight) / total;
  const anchorWord = state.pdfSyncAnchorWordIndex || 0;
  const anchorY = state.pdfSyncAnchorContentY || 0;
  const deltaWords = wordIndex - anchorWord;
  const targetY = anchorY + deltaWords * pxPerWord;

  state.scrollSyncLock = true;
  try {
    state.pdfSyncLastWordIndex = wordIndex;
    state.pdfLastRatio = clamp01(wordIndex / total);
    setPdfScrollToContentY(targetY);
    showPdfSyncMarker();
    if (paraEl) setPdfSyncParagraph(paraEl);
  } finally {
    requestAnimationFrame(() => {
      state.scrollSyncLock = false;
    });
  }
}

function syncPanelsToRatio(wordRatio, options = {}) {
  const total = Math.max(1, totalDocWords());
  syncPdfToWordCaret({
    wordIndex: Math.round(clamp01(wordRatio) * total),
    force: !!options.force,
    ignoreFreeze: !!options.ignoreFreeze,
    paraEl: options.paraEl,
  });
}

function syncFromWord(options = {}) {
  syncPdfToWordCaret({
    force: !!options.force,
    ignoreFreeze: !!options.ignoreFreeze,
    fromKeyboard: true,
  });
}

function schedulePdfCaretSync() {
  if (!state.pdfDoc || state.pdfDragging || state.replacing) return;
  clearTimeout(state.pdfSyncTimer);
  state.pdfSyncTimer = setTimeout(() => {
    const selInfo = capturePdfSelectionProgress();
    if (!selInfo) return;
    syncPdfToWordCaret({
      wordIndex: getCaretWordIndex(selInfo.paraIndex, selInfo.charOffset),
      paraEl: selInfo.paraEl,
      fromKeyboard: true,
    });
  }, 30);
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
      "גררי למעלה/למטה ליישור ידני מול ה-Word";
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
    const maxScroll = Math.max(0, pdfPages.scrollHeight - pdfPages.clientHeight);

    // מילת העוגן = הסמן בטקסט עכשיו (הפסקה שאת עובדת עליה)
    const selAtStart = capturePdfSelectionProgress();
    const wordAtDragStart = selAtStart
      ? getCaretWordIndex(selAtStart.paraIndex, selAtStart.charOffset)
      : state.pdfSyncLastWordIndex != null
        ? state.pdfSyncLastWordIndex
        : state.pdfSyncAnchorWordIndex || 0;

    const onMove = (ev) => {
      const dy = ev.clientY - startY;
      state.scrollSyncLock = true;
      pdfPages.scrollTop = Math.max(
        0,
        Math.min(maxScroll, startScrollTop - dy)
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
      // העוגן: המילה שבה הסמן + המיקום שכוונת במלבן
      capturePdfSyncAnchorAtWord(wordAtDragStart);
      state.pdfSyncOffsetRatio =
        getPdfContentRatioUnderMarker() -
        clamp01(wordAtDragStart / Math.max(1, totalDocWords()));
      savePdfSyncOffset();
      showToast("יישור נשמר — גררי שוב או לחצי «יישר לסמן» כשצריך", 2800);
    };

    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
  });
}

function capturePdfSelectionProgress() {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return null;
  const node = sel.anchorNode;
  if (!node || !docContent.contains(node)) return null;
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

/** אופציה א: בלי מעקב אוטומטי — רק גרירת מלבן / כפתור יישור. */
function bindPdfWordSync() {
  if (!docContent || docContent.dataset.pdfSyncBound) return;
  docContent.dataset.pdfSyncBound = "1";
  bindPdfSyncMarkerDrag();
}

function alignPdfToCaretOnce() {
  if (!state.pdfDoc) {
    showToast("אין PDF טעון");
    return;
  }
  const selInfo = capturePdfSelectionProgress();
  if (!selInfo) {
    showToast("שימי סמן בטקסט ה-Word ואז לחצי «יישר לסמן»");
    return;
  }
  const wordIndex = getCaretWordIndex(selInfo.paraIndex, selInfo.charOffset);
  syncPdfToWordCaret({
    wordIndex,
    paraEl: selInfo.paraEl,
    ignoreFreeze: true,
    force: true,
  });
  capturePdfSyncAnchorAtWord(wordIndex);
  showToast("PDF יושר למיקום הסמן", 2200);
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

if (pdfAlignCaretBtn) {
  pdfAlignCaretBtn.addEventListener("click", () => {
    alignPdfToCaretOnce();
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

if (navPrepBtn) {
  navPrepBtn.addEventListener("click", () => setActiveScreen("prep"));
}
if (navEditBtn) {
  navEditBtn.addEventListener("click", () => setActiveScreen("edit"));
}
if (prepGoEditBtn) {
  prepGoEditBtn.addEventListener("click", async () => {
    const base = chapterSelect?.value || resolveEditChapterBase();
    if (base) {
      try {
        await ensureRelatedFilesForEdit({ base, silent: false, preferAll: true });
      } catch (e) {
        showToast(e.message);
      }
    }
    setActiveScreen("edit", { loadRelated: false });
  });
}

function chapterBaseFromName(filename) {
  if (!filename) return "";
  return String(filename).replace(/\.[^.]+$/, "").trim();
}

function normalizeBaseKey(name) {
  return chapterBaseFromName(name)
    .toLowerCase()
    .replace(/[\s_]+/g, "_");
}

function resolveEditChapterBase() {
  if (chapterSelect?.value) return String(chapterSelect.value).trim();
  if (state.lastChapterBase) return String(state.lastChapterBase).trim();
  for (const name of [state.docxName, state.quotesName, state.pdfName]) {
    const base = chapterBaseFromName(name);
    if (base) return base;
  }
  return "";
}

function chapterNeedsFullReplace(base) {
  const wanted = normalizeBaseKey(base);
  if (!wanted) return false;
  const loadedBases = [state.docxName, state.quotesName, state.pdfName]
    .map(chapterBaseFromName)
    .filter(Boolean)
    .map(normalizeBaseKey);
  if (!loadedBases.length) return false;
  return loadedBases.some((b) => b !== wanted);
}

function clearWordUi() {
  state.loaded = false;
  state.docxName = "";
  state.paragraphs = [];
  state.selectedQuoteId = null;
  state.currentMatches = [];
  setProposalBanner("", false);
  if (typeof renderDocument === "function") {
    renderDocument().catch(() => {});
  }
  if (undoBtn) undoBtn.disabled = true;
  if (downloadBtn) downloadBtn.disabled = true;
  setDirty(false);
  updateSourcesButtons();
  updateTtsButtons();
}

function clearQuotesUi() {
  state.quotesLoaded = false;
  state.quotesName = "";
  state.quotes = [];
  state.selectedQuoteId = null;
  state.currentMatches = [];
  if (typeof renderQuotes === "function") renderQuotes();
  if (searchInput) searchInput.disabled = true;
}

async function ensureRelatedFilesForEdit(options = {}) {
  const base = (options.base || resolveEditChapterBase() || "").trim();
  if (!base) return false;

  const result = await api("/project/load-chapter", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ base }),
  });
  const loaded = result.loaded || {};
  // פרק אחר ממה שפתוח עכשיו → החלפה מלאה (לא להשאיר Word/PDF ישנים)
  const preferAll =
    options.preferAll === true || chapterNeedsFullReplace(base);
  const patch = {
    loaded: {},
    word: result.word,
    quotes: result.quotes,
    clearMissing: preferAll,
  };
  let any = false;

  if (loaded.word && result.word && (preferAll || !state.loaded)) {
    patch.loaded.word = true;
    patch.loaded.docx_name = loaded.docx_name;
    any = true;
  }
  if (
    loaded.excel &&
    result.quotes &&
    (preferAll ||
      !state.quotesLoaded ||
      normalizeBaseKey(state.quotesName) !== normalizeBaseKey(loaded.quotes_name || ""))
  ) {
    patch.loaded.excel = true;
    patch.loaded.quotes_name = loaded.quotes_name;
    any = true;
  }
  if (loaded.pdf && (preferAll || !state.pdfDoc)) {
    patch.loaded.pdf = true;
    patch.loaded.pdf_name = loaded.pdf_name;
    any = true;
  }

  state.lastChapterBase = base;
  if (chapterSelect) {
    const opt = [...chapterSelect.options].find((o) => o.value === base);
    if (opt) chapterSelect.value = base;
  }

  // גם אם אין מה להוסיף — בניתוק פרק ננקה ישנים
  if (preferAll) {
    patch.loaded.base = loaded.base || base;
    if (!loaded.word) any = true;
    if (!loaded.excel) any = true;
    if (!loaded.pdf) any = true;
  }

  if (!any) return false;

  await applyLoadedChapter(patch);
  const parts = [];
  if (patch.loaded.pdf) parts.push("PDF");
  if (patch.loaded.word) parts.push("Word");
  if (patch.loaded.excel) parts.push("Excel");
  if (parts.length && !options.silent) {
    showToast(`נטענו קבצים לפרק «${base}»: ${parts.join(" + ")}`);
  } else if (preferAll && !options.silent) {
    showToast(`הוחלף לפרק «${base}»`);
  } else if (parts.length > 1 && options.silent) {
    showToast(`הושלמו גם: ${parts.join(" + ")}`);
  }
  return true;
}

function tryLoadRelatedByBase(filename) {
  const base = chapterBaseFromName(filename);
  if (!base) return;
  ensureRelatedFilesForEdit({
    base,
    silent: true,
    preferAll: chapterNeedsFullReplace(base),
  }).catch(() => {
    /* אין פרק תואם — לא לדווח */
  });
}

function stopOcrPolling() {
  if (state.ocrPollTimer) {
    clearInterval(state.ocrPollTimer);
    state.ocrPollTimer = null;
  }
}

function renderOcrJob(job) {
  if (!job) return;
  state.ocrJobId = job.job_id || state.ocrJobId;
  const done = job.done_paragraphs || 0;
  const total = job.total_paragraphs || 0;
  const pct = total > 0 ? Math.min(100, Math.round((done / total) * 100)) : 0;

  if (ocrProgress) ocrProgress.classList.remove("hidden");
  if (ocrProgressFill) ocrProgressFill.style.width = `${pct}%`;
  if (ocrProgressText) {
    ocrProgressText.textContent =
      job.message ||
      `${done}/${total} פסקאות` +
        (job.actual_cost_usd != null
          ? ` · עלות עד כה ~$${Number(job.actual_cost_usd).toFixed(2)}`
          : "");
  }

  const running = job.status === "running" || job.status === "queued";
  if (ocrStartBtn) ocrStartBtn.disabled = running || !state.pdfName;
  if (ocrResumeBtn) {
    ocrResumeBtn.disabled =
      running ||
      !job.job_id ||
      !["paused", "error"].includes(job.status);
  }
  if (ocrDownloadBtn) {
    ocrDownloadBtn.disabled = !job.has_output && job.status !== "completed";
  }

  if (job.status === "completed" && ocrResult) {
    ocrResult.classList.remove("hidden");
    const cost =
      job.actual_cost_usd != null
        ? `~$${Number(job.actual_cost_usd).toFixed(2)}`
        : job.estimated_cost_usd != null
          ? `~$${Number(job.estimated_cost_usd).toFixed(2)} (אומדן)`
          : "לא חושבה";
    ocrResult.innerHTML = `
      <strong>שימו לב לשמור את הקובץ.</strong><br/>
      הקובץ נשמר בתיקיית ברירת המחדל:<br/>
      <code>${escapeHtml(job.default_save_path || "")}</code><br/>
      עלות משוערת/בפועל: <strong>${escapeHtml(cost)}</strong><br/>
      אפשר גם להוריד עותק, ואחר כך להמשיך להוצאת מקורות (בקרוב) או לעבור לעריכה.
    `;
    showToast("Word נוצר מהסריקה — שימו לב לשמור את הקובץ");
  } else if (job.status === "error" && ocrResult) {
    ocrResult.classList.remove("hidden");
    ocrResult.textContent = job.error || job.message || "שגיאה בהמרה";
  }

  if (!running) stopOcrPolling();
}

function startOcrPolling(jobId) {
  stopOcrPolling();
  state.ocrJobId = jobId;
  state.ocrPollTimer = setInterval(async () => {
    try {
      const job = await api(`/ocr/status/${jobId}`);
      renderOcrJob(job);
    } catch (e) {
      stopOcrPolling();
      showToast(e.message);
    }
  }, 1500);
}

function showOcrNotice(job, saveDir) {
  if (!ocrNotice || !job) {
    if (ocrNotice) ocrNotice.classList.add("hidden");
    return;
  }
  const done = job.done_paragraphs || 0;
  const total = job.total_paragraphs || 0;
  let text = "";
  if (job.status === "completed") {
    text = `נמצא קובץ OCR שהושלם: ${job.output_filename || job.pdf_name || ""}. `;
    if (job.default_save_path) text += `נשמר ב־${job.default_save_path}. `;
    text += "אפשר להוריד או להמשיך להוצאת מקורות / לעריכה.";
  } else if (job.status === "paused" || job.status === "error") {
    text = `נמצאה המרה באמצע (${done}/${total || "?"}) עבור ${job.pdf_name || "PDF"}. אפשר להמשיך מהמקום שנעצר.`;
  } else if (job.status === "running" || job.status === "queued") {
    text = `המרה פעילה (${done}/${total || "?"}) — ${job.message || ""}`;
  } else {
    ocrNotice.classList.add("hidden");
    return;
  }
  if (saveDir) text += ` תיקיית ברירת מחדל: ${saveDir}`;
  ocrNotice.textContent = text;
  ocrNotice.classList.remove("hidden");
  state.ocrJobId = job.job_id;
  if (ocrResumeBtn) {
    ocrResumeBtn.disabled = !["paused", "error"].includes(job.status);
  }
  if (ocrDownloadBtn) {
    ocrDownloadBtn.disabled = !job.has_output && job.status !== "completed";
  }
  if (job.status === "running" || job.status === "queued") {
    startOcrPolling(job.job_id);
  }
}

function applyProjectUi(project, suggestedRoot, chapters, existingProjects) {
  state.project = project || null;
  if (projectStatus) {
    if (project) {
      projectStatus.textContent = `פרויקט פתוח: ${project.project_root}`;
      try {
        localStorage.setItem(PROJECT_PATH_STORAGE_KEY, project.project_root);
      } catch {
        /* ignore */
      }
      if (projectPathInput) projectPathInput.value = project.project_root;
      if (projectBookName && project.book_name) {
        projectBookName.value = project.book_name;
      }
    } else {
      const hint = suggestedRoot
        ? `אין פרויקט פתוח · מוצע: ${suggestedRoot}`
        : "אין פרויקט פתוח";
      projectStatus.textContent = hint;
      try {
        const last = localStorage.getItem(PROJECT_PATH_STORAGE_KEY);
        if (last && projectPathInput && !projectPathInput.value) {
          projectPathInput.value = last;
        }
      } catch {
        /* ignore */
      }
    }
  }
  if (existingProjects) fillExistingProjects(existingProjects);
  if (chapters) fillChapterSelect(chapters);
  else if (project) refreshChapterList();
}

function fillExistingProjects(projects) {
  if (!projectExistingSelect) return;
  const current = projectExistingSelect.value;
  projectExistingSelect.innerHTML =
    '<option value="">— בחרי פרויקט קיים —</option>' +
    (projects || [])
      .map((p) => {
        const mark = p.is_project ? "" : " (תיקייה)";
        return `<option value="${String(p.path)
          .replace(/&/g, "&amp;")
          .replace(/"/g, "&quot;")}">${escapeHtml(p.name)}${mark}</option>`;
      })
      .join("");
  if (current) projectExistingSelect.value = current;
}

async function refreshProjectAndOcr() {
  try {
    const status = await api("/project/status");
    applyProjectUi(
      status.project,
      status.suggested_root,
      status.chapters || [],
      status.existing_projects || []
    );
  } catch {
    /* ignore */
  }
  try {
    const cfg = await api("/ocr/config");
    if (ocrNotice) showOcrNotice(cfg.notice_job, cfg.default_save_dir);
    if (!cfg.has_api_key && ocrStartBtn) {
      ocrStartBtn.title = "חסר מפתח API בקובץ .env";
    }
    if (cfg.project) {
      applyProjectUi(cfg.project, cfg.suggested_root, null, null);
    }
    if (state.pdfName) await refreshPrepPdfInfo();
  } catch {
    /* ignore */
  }
}

function fillChapterSelect(chapters) {
  if (!chapterSelect) return;
  const current = chapterSelect.value;
  chapterSelect.innerHTML =
    '<option value="">— בחרי פרק מהפרויקט —</option>' +
    (chapters || [])
      .map(
        (c) =>
          `<option value="${escapeHtml(c.base)}">${escapeHtml(c.name)}</option>`
      )
      .join("");
  if (current) chapterSelect.value = current;
  if (loadChapterBtn) loadChapterBtn.disabled = !chapterSelect.value;
}

async function refreshChapterList() {
  try {
    const data = await api("/project/chapters");
    fillChapterSelect(data.chapters || []);
  } catch {
    fillChapterSelect([]);
  }
}

async function openProjectRequest(payload) {
  const result = await api("/project/open", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  applyProjectUi(
    result.project,
    null,
    result.chapters || [],
    result.existing_projects || null
  );
  showToast(`פרויקט נפתח: ${result.project.book_name}`);
  return result;
}

async function refreshPrepPdfInfo() {
  if (!prepPdfName) return;
  if (ocrDetails) ocrDetails.classList.remove("hidden");
  try {
    const info = await api("/ocr/pdf-info");
    state.ocrPdfPageCount = info.page_count || 0;
    prepPdfName.textContent = `${info.pdf_name} (${info.page_count} עמודים)`;
    if (ocrPageStart) ocrPageStart.value = String(info.default_page_start || 1);
    if (ocrPageEnd) ocrPageEnd.value = String(info.default_page_end || 12);
    if (ocrPageInfo) {
      ocrPageInfo.textContent = `מקסימום ${info.max_pages} עמודים לריצה`;
    }
    if (ocrStartBtn) ocrStartBtn.disabled = false;
  } catch (e) {
    prepPdfName.textContent = state.pdfName || "PDF נטען";
    if (ocrStartBtn) ocrStartBtn.disabled = !state.pdfName;
    if (ocrPageInfo) ocrPageInfo.textContent = e.message || "";
  }
}

async function loadPrepPdfFile(file) {
  if (!file) return;
  try {
    if (state.project) {
      const form = new FormData();
      form.append("pdf", file);
      const title = (ocrChapterTitle?.value || "").trim();
      if (title) form.append("chapter_title", title);
      const result = await api("/project/upload-chapter-pdf", {
        method: "POST",
        body: form,
      });
      state.pdfName = result.pdf_name;
      if (ocrChapterTitle && result.base && !ocrChapterTitle.value.trim()) {
        ocrChapterTitle.value = result.base;
      }
      fillChapterSelect(result.chapters || []);
      // טעינה לתצוגה מקומית
      await loadPdfFromBlob(file, result.pdf_name);
      setPanelOpen("pdf", true);
      await refreshPrepPdfInfo();
      showToast(`PDF נשמר בפרויקט: ${result.pdf_name}`);
    } else {
      await loadPdfFile(file);
      if (prepPdfName) prepPdfName.textContent = file.name;
      await refreshPrepPdfInfo();
      showToast(`PDF נטען (בלי פרויקט): ${file.name}`);
    }
  } catch (e) {
    showToast(e.message);
  }
}

async function applyLoadedChapter(result) {
  const loaded = result.loaded || {};
  const clearMissing = result.clearMissing === true;

  if (loaded.word && result.word) {
    state.loaded = true;
    state.docxName = loaded.docx_name || "";
    state.paragraphs = result.word.paragraphs || [];
    state.selectedQuoteId = null;
    state.currentMatches = [];
    setProposalBanner("", false);
    setPanelOpen("doc", true);
    await renderDocument();
    undoBtn.disabled = false;
    downloadBtn.disabled = false;
    setDirty(false);
    updateSourcesButtons();
    updateTtsButtons();
  } else if (clearMissing) {
    clearWordUi();
  }

  if (loaded.excel && result.quotes) {
    state.quotesLoaded = true;
    state.quotesName = loaded.quotes_name || "";
    state.quotes = result.quotes.quotes || [];
    setPanelOpen("quotes", true);
    renderQuotes();
    searchInput.disabled = false;
  } else if (clearMissing) {
    clearQuotesUi();
  }

  if (loaded.pdf) {
    state.pdfName = loaded.pdf_name || "";
    try {
      const res = await apiFetch("/pdf");
      if (res.ok) {
        const blob = await res.blob();
        await loadPdfFromBlob(blob, state.pdfName);
        setPanelOpen("pdf", true);
      }
    } catch {
      /* ignore */
    }
  } else if (clearMissing) {
    clearPdfViewer();
    clearPdfFromSession().catch(() => {});
  }

  if (loaded.base || result.loaded?.base) {
    state.lastChapterBase = loaded.base || result.loaded.base || state.lastChapterBase;
  }
  updateStatusBar();
}

if (prepPdfInput) {
  prepPdfInput.addEventListener("change", () => {
    const file = prepPdfInput.files[0];
    if (file) loadPrepPdfFile(file);
  });
}

if (pickChapterPdfBtn && prepPdfInput) {
  pickChapterPdfBtn.addEventListener("click", () => prepPdfInput.click());
}

if (splitBookBtn) {
  splitBookBtn.addEventListener("click", () => {
    showToast("שבירת ספר לפרקים — הכפתור מוכן; הלוגיקה תיובא מהמימוש שלך בהמשך");
  });
}

function updateSourcesButtons() {
  if (sourcesExistingBtn) sourcesExistingBtn.disabled = !state.loaded;
  if (sourcesUploadWordBtn) sourcesUploadWordBtn.disabled = false;
}

function applySourcesResult(data) {
  const where = data.saved_in_project
    ? "בתיקיית האקסל של הפרויקט"
    : "בתיקיית המסמכים";
  const cost =
    typeof data.cost_usd === "number" ? data.cost_usd.toFixed(4) : data.cost_usd;
  const pathLabel = data.excel_path || data.excel_name || "";

  if (!data.count) {
    if (sourcesResult) {
      sourcesResult.classList.remove("hidden");
      sourcesResult.innerHTML =
        "<strong>ההפקה הסתיימה</strong> — לא נמצאו מקורות בטקסט.";
    }
    showToast("לא נמצאו מקורות בטקסט", 0, { persistent: true });
    return;
  }

  state.quotesLoaded = true;
  state.quotesName = data.quotes_name || "";
  state.quotes = data.quotes || [];
  state.selectedQuoteId = null;
  state.lastChapterBase =
    chapterBaseFromName(data.quotes_name || data.excel_name || "") ||
    state.lastChapterBase ||
    chapterBaseFromName(state.docxName) ||
    chapterBaseFromName(state.pdfName);
  setPanelOpen("quotes", true);
  renderQuotes();
  if (searchInput) searchInput.disabled = false;
  updateStatusBar();
  refreshChapterList().catch(() => {});
  // אחרי הוצאת מקורות — טען גם Word/PDF עם אותו שם
  ensureRelatedFilesForEdit({
    base: state.lastChapterBase,
    silent: false,
  }).catch(() => {});

  if (sourcesResult) {
    const chunksNote =
      data.chunks && data.chunks > 1
        ? `<br/><em>הפרק פוצל אוטומטית ל־${escapeHtml(String(data.chunks))} חלקים ואוחד לקובץ אחד.</em>`
        : "";
    const truncNote = data.truncated
      ? "<br/><em>שים לב: חלק מהתשובה עדיין סומן כחתוך — נשמרו המקורות ששוחזרו. אם חסרים מקורות, נסי שוב.</em>"
      : "";
    sourcesResult.classList.remove("hidden");
    sourcesResult.innerHTML = `
      <strong>קובץ המקורות נוצר בהצלחה.</strong><br/>
      נמצאו <strong>${escapeHtml(String(data.count))}</strong> מקורות · עלות ~$${escapeHtml(String(cost))}<br/>
      נשמר ${escapeHtml(where)}:<br/>
      <code>${escapeHtml(pathLabel)}</code>
      ${chunksNote}${truncNote}
    `;
  }

  showToast(
    data.chunks && data.chunks > 1
      ? `קובץ מקורות: ${data.count} מקורות (מ־${data.chunks} חלקים שאוחדו)`
      : `קובץ המקורות נוצר: ${data.count} מקורות · ${data.excel_name || ""}`,
    0,
    { persistent: true }
  );
}

if (sourcesExistingBtn) {
  sourcesExistingBtn.addEventListener("click", async () => {
    if (!state.loaded) {
      showToast("טעני קובץ Word תחילה (במסך עריכה או דרך טעינת פרק)");
      return;
    }
    const ok = window.confirm(
      "הפקת מקורות מהקובץ הפתוח תשתמש במפתח ה־API ועשויה להימשך מספר שניות. להמשיך?"
    );
    if (!ok) return;
    const prev = sourcesExistingBtn.textContent;
    sourcesExistingBtn.disabled = true;
    sourcesExistingBtn.textContent = "מפיק…";
    if (sourcesResult) {
      sourcesResult.classList.remove("hidden");
      sourcesResult.textContent = "מפיק מקורות… אנא המתיני.";
    }
    try {
      const data = await api("/sources/from-session", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          chapter_title: (ocrChapterTitle?.value || "").trim() || null,
        }),
      });
      applySourcesResult(data);
    } catch (e) {
      if (sourcesResult) {
        sourcesResult.classList.remove("hidden");
        sourcesResult.textContent = `שגיאה: ${e.message}`;
      }
      showError(e.message);
    } finally {
      sourcesExistingBtn.textContent = prev;
      sourcesExistingBtn.disabled = !state.loaded;
    }
  });
}

if (sourcesUploadWordBtn) {
  const sourcesWordInput = document.createElement("input");
  sourcesWordInput.type = "file";
  sourcesWordInput.accept =
    ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  sourcesWordInput.hidden = true;
  document.body.appendChild(sourcesWordInput);

  sourcesUploadWordBtn.addEventListener("click", () => {
    const ok = window.confirm(
      "בחרי קובץ Word להפקת מקורות. הפעולה תשתמש במפתח ה־API. להמשיך?"
    );
    if (!ok) return;
    sourcesWordInput.click();
  });

  sourcesWordInput.addEventListener("change", async () => {
    const file = sourcesWordInput.files[0];
    if (!file) return;
    const prev = sourcesUploadWordBtn.textContent;
    sourcesUploadWordBtn.disabled = true;
    sourcesUploadWordBtn.textContent = "מפיק…";
    if (sourcesResult) {
      sourcesResult.classList.remove("hidden");
      sourcesResult.textContent = "מפיק מקורות… אנא המתיני.";
    }
    try {
      const form = new FormData();
      form.append("docx", file);
      const title = (ocrChapterTitle?.value || "").trim();
      if (title) form.append("chapter_title", title);
      const data = await api("/sources/from-word", {
        method: "POST",
        body: form,
      });
      applySourcesResult(data);
    } catch (e) {
      if (sourcesResult) {
        sourcesResult.classList.remove("hidden");
        sourcesResult.textContent = `שגיאה: ${e.message}`;
      }
      showError(e.message);
    } finally {
      sourcesUploadWordBtn.textContent = prev;
      sourcesUploadWordBtn.disabled = false;
      sourcesWordInput.value = "";
    }
  });
}

if (projectCreateBtn) {
  projectCreateBtn.addEventListener("click", async () => {
    const name = (projectBookName?.value || "").trim() || "ספר_חדש";
    try {
      await openProjectRequest({ book_name: name });
    } catch (e) {
      showToast(e.message);
    }
  });
}

if (projectExistingSelect) {
  projectExistingSelect.addEventListener("change", async () => {
    const path = (projectExistingSelect.value || "").trim();
    if (!path) return;
    try {
      await openProjectRequest({ path });
    } catch (e) {
      showToast(e.message);
    }
  });
}

if (projectBrowseBtn) {
  projectBrowseBtn.addEventListener("click", async () => {
    try {
      projectBrowseBtn.disabled = true;
      showToast("נפתח חלון בחירת תיקייה…", 2000);
      const result = await api("/project/browse", { method: "POST" });
      if (result.cancelled) {
        showToast("הבחירה בוטלה");
        return;
      }
      applyProjectUi(
        result.project,
        null,
        result.chapters || [],
        result.existing_projects || null
      );
      showToast(`פרויקט נפתח: ${result.project.book_name}`);
    } catch (e) {
      showToast(e.message);
    } finally {
      projectBrowseBtn.disabled = false;
    }
  });
}

if (chapterSelect) {
  chapterSelect.addEventListener("change", async () => {
    if (loadChapterBtn) loadChapterBtn.disabled = !chapterSelect.value;
    const base = chapterSelect.value;
    if (!base) return;
    // בחירת פרק אחר → טעינה מלאה (לא להשאיר את הפרק הקודם)
    try {
      await ensureRelatedFilesForEdit({
        base,
        silent: false,
        preferAll: true,
      });
    } catch (e) {
      showToast(e.message);
    }
  });
}

if (loadChapterBtn) {
  loadChapterBtn.addEventListener("click", async () => {
    const base = chapterSelect?.value;
    if (!base) return;
    try {
      await ensureRelatedFilesForEdit({
        base,
        silent: false,
        preferAll: true,
      });
    } catch (e) {
      showToast(e.message);
    }
  });
}

if (ocrStartBtn) {
  ocrStartBtn.addEventListener("click", async () => {
    if (!state.pdfName) {
      showToast("העלי PDF תחילה");
      return;
    }
    const start = parseInt(ocrPageStart?.value || "1", 10);
    const end = parseInt(ocrPageEnd?.value || "12", 10);
    if (!Number.isFinite(start) || !Number.isFinite(end) || end < start) {
      showToast("טווח עמודים לא תקין");
      return;
    }
    if (end - start + 1 > 12) {
      showToast("מקסימום 12 עמודים לריצה");
      return;
    }
    const ok = window.confirm(
      "הפעולה עשויה להימשך מספר דקות ותשתמש במפתח ה־API.\n" +
        `עמודים ${start}–${end}. להמשיך?`
    );
    if (!ok) return;
    try {
      if (ocrResult) ocrResult.classList.add("hidden");
      ocrStartBtn.disabled = true;
      const result = await api("/ocr/start", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          page_start: start,
          page_end: end,
          chapter_title: (ocrChapterTitle?.value || "").trim() || null,
        }),
      });
      renderOcrJob(result.job);
      startOcrPolling(result.job.job_id);
      showToast("ההמרה התחילה");
    } catch (e) {
      ocrStartBtn.disabled = false;
      showToast(e.message);
    }
  });
}

if (ocrResumeBtn) {
  ocrResumeBtn.addEventListener("click", async () => {
    if (!state.ocrJobId) {
      showToast("אין המרה קודמת להמשך");
      return;
    }
    try {
      const result = await api("/ocr/resume", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ job_id: state.ocrJobId }),
      });
      renderOcrJob(result.job);
      startOcrPolling(result.job.job_id);
      showToast("ממשיכים מהמקום שנעצר");
    } catch (e) {
      showToast(e.message);
    }
  });
}

if (ocrDownloadBtn) {
  ocrDownloadBtn.addEventListener("click", () => {
    if (!state.ocrJobId) return;
    window.location.href = `/api/ocr/download/${state.ocrJobId}`;
  });
}

// בפתיחה: אם יש נתיב אחרון ב־localStorage — מנסים לפתוח בשרת
(async () => {
  try {
    // שחזור מסמך/ציטוטים מהסשן בשרת אחרי רענון (אותו טאב)
    try {
      const st = await api("/status");
      if (st.has_docx) {
        const doc = await api("/document");
        state.loaded = true;
        state.docxName = st.docx_name || "";
        state.paragraphs = doc.paragraphs || [];
        undoBtn.disabled = false;
        downloadBtn.disabled = false;
        setDirty(!!st.dirty);
        setPanelOpen("doc", true);
        await renderDocument();
      }
      if (st.has_quotes) {
        const q = await api("/quotes");
        state.quotesLoaded = true;
        state.quotesName = st.quotes_name || "";
        state.quotes = q.quotes || [];
        if (searchInput) searchInput.disabled = false;
        setPanelOpen("quotes", true);
        renderQuotes();
      }
      if (st.has_pdf) {
        state.pdfName = st.pdf_name || "";
        try {
          const res = await apiFetch("/pdf");
          if (res.ok) {
            const blob = await res.blob();
            await loadPdfFromBlob(blob, state.pdfName);
            setPanelOpen("pdf", true);
          }
        } catch {
          /* PDF אופציונלי */
        }
      }
      if (st.has_docx || st.has_quotes || st.has_pdf) {
        updateStatusBar();
        updateSourcesButtons();
        updateTtsButtons();
      } else if (window.__chidushNewWorkspace) {
        window.__chidushNewWorkspace = false;
        showToast(
          "חלון עבודה חדש מוכן. טעני כאן קבצים אחרים — בלי לדרוס את הטאב הראשון.",
          5500
        );
      }
    } catch {
      /* ignore hydrate */
    }

    let last = "";
    try {
      last = localStorage.getItem(PROJECT_PATH_STORAGE_KEY) || "";
    } catch {
      last = "";
    }
    const status = await api("/project/status");
    if (status.has_project) {
      applyProjectUi(
        status.project,
        status.suggested_root,
        status.chapters || [],
        status.existing_projects || []
      );
    } else if (last) {
      try {
        await openProjectRequest({ path: last });
      } catch {
        applyProjectUi(null, status.suggested_root, [], status.existing_projects || []);
      }
    } else {
      applyProjectUi(null, status.suggested_root, [], status.existing_projects || []);
    }
  } catch {
    /* ignore */
  }
})();

if (newWorkspaceBtn) {
  newWorkspaceBtn.addEventListener("click", () => {
    openNewWorkspaceWindow();
  });
}

initScreenFromStorage();
refreshProjectAndOcr();
updateSourcesButtons();

// שחזור ידית Word לשמירה אוטומטית (אחרי שמירה/פתיחה קודמת)
(async () => {
  if (state.docxFileHandle) return;
  const handle = await loadPersistedDocxFileHandle();
  if (!handle) return;
  state.docxFileHandle = handle;
})();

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
    const targetTop = row.offsetTop - quotesList.offsetTop;
    await animateScrollTop(quotesList, Math.max(0, targetTop));
  } else {
    try {
      row.scrollIntoView({ block: "start", inline: "nearest", behavior: "smooth" });
    } catch {
      row.scrollIntoView();
    }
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
  try {
    const range = document.createRange();
    range.selectNodeContents(root);
    range.setEnd(targetNode, Math.max(0, targetOffset || 0));
    return range.toString().length;
  } catch {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    let count = 0;
    let current;
    while ((current = walker.nextNode())) {
      if (current === targetNode) {
        return count + (targetOffset || 0);
      }
      count += current.textContent.length;
    }
    return count;
  }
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
    const result = await apiWithSessionRetry("/edit-paragraph", {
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

  docContent.addEventListener("click", (e) => {
    const para = e.target.closest(".doc-paragraph[data-para]");
    if (!para) return;
    // גם אחרי סימון ציטוט — לחיצה מאפשרת עריכה חופשית בפסקה
    if (para.getAttribute("contenteditable") === "false") {
      para.contentEditable = "true";
      para.focus();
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

  // בנייה מחדש של ה-DOM שוברת את ההדגשה — עוצרים הקראה
  if (state.ttsStatus !== "idle") {
    stopTts({ silent: true });
  }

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
  // בזמן הצעת החלפה — contenteditable=false כדי שהסימון לא יימחק ע״י הדפדפן.
  // בלי הצעה פעילה (Word לבד / בלי ציטוט נבחר) — תמיד ניתן לעריכה.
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
  if (!state.quotesLoaded || !state.panels.quotes) {
    return;
  }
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
      const isDone = quote.status === "הוחלף";
      const isSkipped = quote.status === "דולג";
      // דולג — עדיין אפשר להתחרט ולהחליף מאוחר יותר
      const canReplace =
        !isDone && !quote.replace_error && quote.can_replace !== false;
      const canSkip = !isDone && !isSkipped;
      const warning = quote.replace_error
        ? `<div class="quote-warning">${escapeHtml(quote.replace_error)}</div>`
        : "";
      const readyClass =
        canReplace && !quote.replace_error ? " quote-row--ready" : "";
      const vocalPreview =
        quote.vocalized_text && !quote.replace_error
          ? `<div class="quote-vocal" title="טקסט מנוקד שיוכנס בהחלפה">${escapeHtml(quote.vocalized_text)}</div>`
          : "";
      const replaceTitle = quote.replace_error
        ? escapeHtml(quote.replace_error)
        : isSkipped
          ? "בוטל דילוג — מחליפים כרגיל"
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
        <button class="btn btn-gold btn-sm row-replace-btn" data-id="${quote.id}" ${!canReplace || state.replacing ? "disabled" : ""} title="${replaceTitle}">החלף</button>
        <button class="btn btn-secondary btn-sm row-skip-btn" data-id="${quote.id}" ${!canSkip || state.replacing ? "disabled" : ""} title="${isSkipped ? "כבר דולג — אפשר עדיין להחליף" : ""}">דלג</button>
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

const HOVER_DELAY_MS = 280;

function scheduleSelectQuote(quoteId) {
  clearTimeout(state.hoverTimer);
  state.hoverTimer = setTimeout(() => {
    selectQuote(quoteId, false).catch(() => {});
  }, HOVER_DELAY_MS);
}

quotesList.addEventListener("mousemove", (e) => {
  if (state.replacing) return;
  const row = e.target.closest(".quote-row");
  if (!row) return;
  const id = parseInt(row.dataset.id, 10);
  if (!Number.isFinite(id)) return;
  if (id === state.hoverQuoteId) return;
  state.hoverQuoteId = id;
  scheduleSelectQuote(id);
});

quotesList.addEventListener("mouseenter", () => {
  // יציאה ממצב עריכה במסמך כדי לא לחסום ריחוף על הטבלה
  state.manualEditActive = false;
  state.editingParaIndex = null;
});

quotesList.addEventListener("mouseleave", () => {
  state.hoverQuoteId = null;
  clearTimeout(state.hoverTimer);
});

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

  if (!state.loaded || !state.paragraphs.length) {
    state.selectedQuoteId = quoteId;
    if (isClick || force) renderQuotes(searchInput.value);
    updateSelectedRow(quoteId, "not-found");
    setProposalBanner("", false);
    if (isClick) {
      showToast("אין קובץ Word פתוח לפרק הזה — טעני Word או פרק עם Word", 5000);
    }
    statusBar.textContent = "אין Word פתוח — לא ניתן לסמן במסמך";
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
    const loc = await apiWithSessionRetry("/locate", {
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
      // בלי הזזת PDF אוטומטית — המשתמשת מיישרת ידנית / ב«יישר לסמן»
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

async function applyReplaceSuccess(quoteId, result, oldMatchedLen = 0) {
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

  // ספירת מילים יציבה — אין צורך בהיסט ידני אחרי התארכות ניקוד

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
      use_niqqud: niqqudToggle ? niqqudToggle.checked : true,
      ...selectionPayload(manualSel),
    };

    const oldMatchedLen = manualSel
      ? (manualSel.text || "").length
      : (state.currentMatches[0]?.matched_text || "").length ||
        (state.currentMatches[0]
          ? Math.max(
              0,
              Number(state.currentMatches[0].end) -
                Number(state.currentMatches[0].start)
            )
          : 0);

    const result = await apiWithSessionRetry("/replace", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });

    if (result.success) {
      await applyReplaceSuccess(quoteId, result, oldMatchedLen);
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
  if (state.replacing) return;
  // מסנכרנים תחילה עריכה ידנית שטרם נשלחה, כדי שהביטול יחזיר אותה צעד אחורה
  await flushPendingEdits();
  state.blockDomToServerSync = true;
  clearTimeout(state.editDebounceTimer);
  try {
    const result = await apiWithSessionRetry("/undo", { method: "POST" });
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

/* ─── הקראת Word (OpenAI TTS דרך השרת) ─── */

function revokeTtsObjectUrl() {
  if (state.ttsObjectUrl) {
    try {
      URL.revokeObjectURL(state.ttsObjectUrl);
    } catch {
      /* ignore */
    }
    state.ttsObjectUrl = null;
  }
}

function clearTtsAudioElement() {
  const audio = state.ttsAudio;
  if (audio) {
    try {
      audio.onended = null;
      audio.ontimeupdate = null;
      audio.onerror = null;
      audio.pause();
      audio.removeAttribute("src");
      audio.load();
    } catch {
      /* ignore */
    }
  }
  state.ttsAudio = null;
  revokeTtsObjectUrl();
}

function restoreTtsPaintedParagraph() {
  if (state.ttsPaintedParaIndex == null || !docContent) return;
  const paraIndex = state.ttsPaintedParaIndex;
  state.ttsPaintedParaIndex = null;
  const el = docContent.querySelector(`.doc-paragraph[data-para="${paraIndex}"]`);
  const para = state.paragraphs.find((p) => Number(p.index) === Number(paraIndex));
  if (!el || !para) return;
  const paraMatches = (state.currentMatches || []).filter(
    (m) => Number(m.paragraph_index) === Number(paraIndex)
  );
  el.innerHTML = renderParagraphWithOptionalReplacement(
    para.text,
    paraIndex,
    paraMatches
  );
  el.classList.remove("tts-reading");
}

function clearTtsHighlight() {
  restoreTtsPaintedParagraph();
  docContent
    ?.querySelectorAll(".doc-paragraph.tts-reading")
    .forEach((el) => el.classList.remove("tts-reading"));
  docContent
    ?.querySelectorAll(".tts-word.active")
    .forEach((el) => el.classList.remove("active"));
  state.ttsTokens = [];
  state.ttsWordIndex = 0;
}

function setActiveTtsWord(wordIndex) {
  state.ttsWordIndex = wordIndex;
  if (!docContent) return;
  docContent.querySelectorAll(".tts-word.active").forEach((el) => {
    el.classList.remove("active");
  });
  const word = docContent.querySelector(`.tts-word[data-tts-i="${wordIndex}"]`);
  if (!word) return;
  word.classList.add("active");
  word.scrollIntoView({ block: "nearest", behavior: "smooth" });
}

function paintTtsParagraph(paraIndex, fromOffset, endOffset = null) {
  restoreTtsPaintedParagraph();
  const el = docContent?.querySelector(`.doc-paragraph[data-para="${paraIndex}"]`);
  const para = state.paragraphs.find((p) => Number(p.index) === Number(paraIndex));
  if (!el || !para) return [];

  const full = String(para.text || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  const start = Math.max(0, Math.min(fromOffset || 0, full.length));
  const stop =
    endOffset == null
      ? full.length
      : Math.max(start, Math.min(endOffset, full.length));
  const before = full.slice(0, start);
  const rest = full.slice(start, stop);
  const after = full.slice(stop);
  const tokens = rest.match(/\S+\s*/g) || (rest ? [rest] : []);

  el.innerHTML =
    escapeHtml(before) +
    tokens
      .map(
        (tok, i) =>
          `<span class="tts-word" data-tts-i="${i}">${escapeHtml(tok)}</span>`
      )
      .join("") +
    escapeHtml(after);
  el.classList.add("tts-reading");
  state.ttsPaintedParaIndex = paraIndex;
  state.ttsPaintedFromOffset = start;
  state.ttsTokens = tokens;
  if (tokens.length) setActiveTtsWord(0);
  el.scrollIntoView({ block: "nearest", behavior: "smooth" });
  return tokens;
}

function updateTtsButtons() {
  if (!ttsPlayBtn || !ttsStopBtn) return;
  const ready = state.loaded;
  const active = state.ttsStatus === "playing" || state.ttsStatus === "paused";
  ttsStopBtn.disabled = !ready || !active;
  if (!ready) {
    ttsPlayBtn.disabled = true;
    ttsPlayBtn.textContent = "הקרא";
    return;
  }
  ttsPlayBtn.disabled = state.ttsLoading;
  if (state.ttsLoading) {
    ttsPlayBtn.textContent = "טוען…";
    ttsPlayBtn.title = "מכין הקראה מהשרת";
  } else if (state.ttsStatus === "playing") {
    ttsPlayBtn.textContent = "השהה";
    ttsPlayBtn.title = "השהיית הקראה (גם רווח / לחיצה על הטקסט)";
  } else if (state.ttsStatus === "paused") {
    ttsPlayBtn.textContent = "המשך";
    ttsPlayBtn.title = "המשך הקראה מהמקום שנעצר";
  } else {
    ttsPlayBtn.textContent = "הקרא";
    ttsPlayBtn.title =
      "הקראה מהסמן והמשך לפיסקאות הבאות עד עצירה, או רק את הטקסט שסומן. עצירה: רווח / לחיצה / Esc";
  }
}

/** קורא סמן/סימון חי מהמסמך (לפני שאיבוד פוקוס בלחיצה על כפתור). */
function captureTtsReadPlan() {
  const sel = window.getSelection();
  if (!sel || !sel.rangeCount) return null;
  const anchor = sel.anchorNode;
  if (!anchor || !docContent.contains(anchor)) return null;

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
  if (!startPara || !endPara || !docContent.contains(startPara)) return null;

  const startIdx = parseInt(startPara.dataset.para, 10);
  const endIdx = parseInt(endPara.dataset.para, 10);
  if (Number.isNaN(startIdx) || Number.isNaN(endIdx)) return null;

  const startOff = getTextOffsetInNode(
    startPara,
    range.startContainer,
    range.startOffset
  );
  const endOff = getTextOffsetInNode(
    endPara,
    range.endContainer,
    range.endOffset
  );

  if (sel.isCollapsed) {
    return { kind: "caret", paraIndex: startIdx, offset: startOff };
  }

  const lo = Math.min(startIdx, endIdx);
  const hi = Math.max(startIdx, endIdx);
  const startAt = startIdx <= endIdx ? startOff : endOff;
  const endAt = startIdx <= endIdx ? endOff : startOff;

  const segments = [];
  const nodes = [
    ...(docContent.querySelectorAll(".doc-paragraph[data-para]") || []),
  ];
  for (const el of nodes) {
    const paraIndex = parseInt(el.dataset.para, 10);
    if (Number.isNaN(paraIndex) || paraIndex < lo || paraIndex > hi) continue;
    const para = state.paragraphs.find((p) => Number(p.index) === paraIndex);
    const full = String(para?.text ?? getParagraphPlainText(el))
      .replace(/\r\n/g, "\n")
      .replace(/\r/g, "\n");
    let a = 0;
    let b = full.length;
    if (paraIndex === lo) a = Math.min(startAt, full.length);
    if (paraIndex === hi) b = Math.min(endAt, full.length);
    if (b <= a) continue;
    const text = full.slice(a, b);
    if (!text.trim()) continue;
    segments.push({ paraIndex, start: a, end: b, text });
  }
  if (!segments.length) return null;
  return { kind: "selection", segments };
}

function rememberTtsReadPlan() {
  const plan = captureTtsReadPlan();
  if (plan) state.ttsReadPlan = plan;
}

function buildTtsQueueFromPlan(plan) {
  if (!plan) return [];
  if (plan.kind === "caret") {
    const startIdx = Number(plan.paraIndex);
    if (!Number.isFinite(startIdx)) return [];
    const ordered = [...state.paragraphs].sort(
      (a, b) => Number(a.index) - Number(b.index)
    );
    const queue = [];
    for (const para of ordered) {
      const paraIndex = Number(para.index);
      if (paraIndex < startIdx) continue;
      const full = String(para.text || "")
        .replace(/\r\n/g, "\n")
        .replace(/\r/g, "\n");
      const offset =
        paraIndex === startIdx
          ? Math.max(0, Math.min(plan.offset || 0, full.length))
          : 0;
      const text = full.slice(offset);
      if (!text.trim()) continue;
      queue.push({
        paraIndex,
        text,
        fromOffset: offset,
        endOffset: full.length,
      });
    }
    return queue;
  }
  return (plan.segments || []).map((s) => ({
    paraIndex: s.paraIndex,
    text: s.text,
    fromOffset: s.start,
    endOffset: s.end,
  }));
}

function getTtsStartPoint() {
  const fromCaret = capturePdfSelectionProgress();
  if (fromCaret) {
    return { paraIndex: fromCaret.paraIndex, charOffset: fromCaret.charOffset };
  }
  if (state.ttsReadPlan?.kind === "caret") {
    return {
      paraIndex: state.ttsReadPlan.paraIndex,
      charOffset: state.ttsReadPlan.offset || 0,
    };
  }
  if (state.ttsReadPlan?.kind === "selection" && state.ttsReadPlan.segments?.[0]) {
    const s = state.ttsReadPlan.segments[0];
    return { paraIndex: s.paraIndex, charOffset: s.start };
  }
  return null;
}

function buildTtsQueue(fromParaIndex, fromCharOffset) {
  // תאימות לאחור — ההקראה הרגילה עוברת דרך buildTtsQueueFromPlan
  return buildTtsQueueFromPlan({
    kind: "caret",
    paraIndex: fromParaIndex,
    offset: fromCharOffset,
  });
}

function syncTtsWordFromAudio() {
  const audio = state.ttsAudio;
  const n = state.ttsTokens.length;
  if (!audio || !n || !audio.duration || !Number.isFinite(audio.duration)) return;
  const ratio = Math.min(1, Math.max(0, audio.currentTime / audio.duration));
  const idx = Math.min(n - 1, Math.floor(ratio * n));
  if (idx !== state.ttsWordIndex) setActiveTtsWord(idx);
}

function stopTts(options = {}) {
  const silent = options.silent === true;
  state.ttsLoading = false;
  clearTtsAudioElement();
  state.ttsQueue = [];
  state.ttsQueueIndex = 0;
  state.ttsPrefetch = {};
  state.ttsStatus = "idle";
  clearTtsHighlight();
  updateTtsButtons();
  if (!silent) showToast("ההקראה נעצרה", 1600);
}

function pauseTts() {
  if (state.ttsStatus !== "playing") return;
  const audio = state.ttsAudio;
  if (audio) {
    try {
      audio.pause();
    } catch {
      /* ignore */
    }
  }
  state.ttsStatus = "paused";
  updateTtsButtons();
}

async function resumeTts() {
  if (state.ttsStatus !== "paused") return;
  const audio = state.ttsAudio;
  if (!audio) {
    await speakTtsQueueFrom(state.ttsQueueIndex);
    return;
  }
  try {
    await audio.play();
    state.ttsStatus = "playing";
    updateTtsButtons();
  } catch (e) {
    showToast(e.message || "לא ניתן להמשיך הקראה");
  }
}

async function fetchTtsBlob(text) {
  const key = text.slice(0, 200) + "|" + text.length;
  if (state.ttsPrefetch[key]) return state.ttsPrefetch[key];
  const res = await apiFetch("/tts", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ text }),
  });
  if (!res.ok) {
    let detail = "שגיאה בהקראה";
    try {
      const data = await res.json();
      detail = data.detail || detail;
      if (Array.isArray(detail)) detail = detail.map((d) => d.msg || d).join("; ");
    } catch {
      /* ignore */
    }
    throw new Error(detail);
  }
  const blob = await res.blob();
  state.ttsPrefetch[key] = blob;
  return blob;
}

function prefetchTtsItem(index) {
  const item = state.ttsQueue[index];
  if (!item) return;
  fetchTtsBlob(item.text).catch(() => {});
}

async function speakTtsQueueFrom(index) {
  if (index >= state.ttsQueue.length) {
    stopTts({ silent: true });
    showToast("ההקראה הסתיימה", 1800);
    return;
  }

  const item = state.ttsQueue[index];
  state.ttsQueueIndex = index;
  state.ttsLoading = true;
  updateTtsButtons();
  paintTtsParagraph(
    item.paraIndex,
    item.fromOffset || 0,
    item.endOffset != null ? item.endOffset : null
  );
  prefetchTtsItem(index + 1);

  let blob;
  try {
    blob = await fetchTtsBlob(item.text);
  } catch (e) {
    state.ttsLoading = false;
    stopTts({ silent: true });
    showToast(e.message || "שגיאה בהקראה", 5000, { error: true });
    return;
  }

  if (state.ttsQueueIndex !== index) return;

  clearTtsAudioElement();
  const url = URL.createObjectURL(blob);
  state.ttsObjectUrl = url;
  const audio = new Audio(url);
  state.ttsAudio = audio;
  audio.ontimeupdate = () => syncTtsWordFromAudio();
  audio.onended = () => {
    if (state.ttsAudio !== audio) return;
    if (state.ttsStatus === "idle") return;
    speakTtsQueueFrom(index + 1);
  };
  audio.onerror = () => {
    if (state.ttsAudio !== audio) return;
    stopTts({ silent: true });
    showToast("שגיאה בניגון ההקראה", 3500, { error: true });
  };

  try {
    await audio.play();
  } catch (e) {
    state.ttsLoading = false;
    stopTts({ silent: true });
    showToast(e.message || "הדפדפן חסם ניגון אודיו");
    return;
  }

  state.ttsLoading = false;
  state.ttsStatus = "playing";
  updateTtsButtons();
}

async function ensureTtsConfigured() {
  if (state.ttsConfigured === true) return true;
  try {
    const status = await api("/tts/status");
    state.ttsConfigured = !!status.configured;
    if (!state.ttsConfigured) {
      showToast(
        status.message ||
          "חסר OPENAI_API_KEY ב־.env — צרי מפתח ב־platform.openai.com",
        6000,
        { error: true }
      );
      return false;
    }
    return true;
  } catch (e) {
    showToast(e.message || "לא ניתן לבדוק הגדרות הקראה");
    return false;
  }
}

async function startTts() {
  if (!state.loaded) {
    showToast("טעני קודם מסמך Word");
    return;
  }
  if (!(await ensureTtsConfigured())) return;

  // קודם מנסים סמן חי; אם הלחיצה כבר הורידה פוקוס — משתמשים בזיכרון
  rememberTtsReadPlan();
  const plan = state.ttsReadPlan;
  if (!plan) {
    showToast(
      "שימי את הסמן בפסקה להקראה, או סמני טקסט — ואז לחצי «הקרא»",
      4500
    );
    return;
  }
  const queue = buildTtsQueueFromPlan(plan);
  if (!queue.length) {
    showToast("אין טקסט להקראה מהמיקום שנבחר");
    return;
  }

  clearTtsAudioElement();
  state.ttsQueue = queue;
  state.ttsQueueIndex = 0;
  state.ttsPrefetch = {};
  showToast(
    plan.kind === "selection"
      ? "מקריאה את הקטע שסומן"
      : queue.length > 1
        ? `מקריאה מהסמן והמשך ל־${queue.length} פסקאות (עד עצירה)`
        : "מקריאה מהסמן עד סוף הפסקה",
    2200
  );
  await speakTtsQueueFrom(0);
}

async function onTtsPlayClick() {
  if (state.ttsLoading) return;
  if (state.ttsStatus === "playing") {
    pauseTts();
    return;
  }
  if (state.ttsStatus === "paused") {
    await resumeTts();
    return;
  }
  await startTts();
}

function isTtsActive() {
  return state.ttsStatus === "playing" || state.ttsStatus === "paused";
}

if (ttsPlayBtn) {
  // לפני שהכפתור גונב פוקוס — שומרים סמן/סימון
  ttsPlayBtn.addEventListener(
    "pointerdown",
    () => {
      rememberTtsReadPlan();
    },
    true
  );
  ttsPlayBtn.addEventListener("click", () => {
    onTtsPlayClick();
  });
}
if (ttsStopBtn) {
  ttsStopBtn.addEventListener("click", () => {
    if (isTtsActive() || state.ttsLoading) stopTts();
  });
}

docContent?.addEventListener(
  "mousedown",
  (e) => {
    if (!isTtsActive() && !state.ttsLoading) return;
    if (!e.target.closest(".doc-paragraph")) return;
    stopTts({ silent: true });
  },
  true
);

docContent?.addEventListener("mouseup", () => {
  rememberTtsReadPlan();
});
docContent?.addEventListener("keyup", () => {
  rememberTtsReadPlan();
});
document.addEventListener("selectionchange", () => {
  const anchor = window.getSelection()?.anchorNode;
  if (anchor && docContent?.contains(anchor)) {
    rememberTtsReadPlan();
  }
});

document.addEventListener(
  "keydown",
  (e) => {
    if (state.activeScreen !== "edit") return;
    if (!isTtsActive()) return;

    if (e.key === "Escape") {
      e.preventDefault();
      stopTts();
      return;
    }

    if (e.code === "Space" || e.key === " ") {
      if (state.ttsStatus !== "playing") return;
      const tag = (e.target.tagName || "").toLowerCase();
      if (tag === "input" || tag === "textarea" || tag === "select") return;
      e.preventDefault();
      e.stopPropagation();
      pauseTts();
    }
  },
  true
);

updateTtsButtons();
(async () => {
  try {
    const status = await api("/tts/status");
    state.ttsConfigured = !!status.configured;
  } catch {
    state.ttsConfigured = false;
  }
})();


document.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z" && !e.shiftKey) {
    const tag = (e.target.tagName || "").toLowerCase();
    // שדות טופס רגילים (חיפוש/פרויקט/OCR) — משאירים ביטול טקסט מקורי של הדפדפן
    if (tag === "input" || tag === "textarea") return;
    if (state.activeScreen !== "edit") return;
    // גם בתוך פסקה הניתנת לעריכה: ביטול דרך השרת (רב-שלבי ועקבי)
    e.preventDefault();
    if (!undoBtn.disabled) doUndo();
  }
});

saveBtn.addEventListener("click", doSave);
saveBtnSticky.addEventListener("click", doSave);
if (saveAsBtn) saveAsBtn.addEventListener("click", doSaveAs);

function capturePanelScrolls() {
  return {
    doc: docContent?.scrollTop ?? 0,
    pdf: pdfPages?.scrollTop ?? 0,
    quotes: quotesList?.scrollTop ?? 0,
    pdfAnchorY: state.pdfSyncAnchorContentY || 0,
    pdfAnchorWord: state.pdfSyncAnchorWordIndex || 0,
    pdfLastWord: state.pdfSyncLastWordIndex,
  };
}

function restorePanelScrolls(scrolls, options = {}) {
  if (!scrolls) return;
  const apply = () => {
    if (docContent) docContent.scrollTop = scrolls.doc;
    if (pdfPages) pdfPages.scrollTop = scrolls.pdf;
    if (quotesList) quotesList.scrollTop = scrolls.quotes;
    if (scrolls.pdfAnchorY != null) {
      state.pdfSyncAnchorContentY = scrolls.pdfAnchorY;
    }
    if (scrolls.pdfAnchorWord != null) {
      state.pdfSyncAnchorWordIndex = scrolls.pdfAnchorWord;
    }
    if (scrolls.pdfLastWord !== undefined) {
      state.pdfSyncLastWordIndex = scrolls.pdfLastWord;
    }
  };
  apply();
  requestAnimationFrame(apply);
  if (options.stubborn) {
    [40, 120, 250, 450, 700].forEach((ms) => setTimeout(apply, ms));
  }
}

/** שמירה לקובץ חדש/אחר; זוכר את הקובץ להמשך. מחזיר true אם נשמר. */
async function saveAsToNewFile(blob, filename, options = {}) {
  if (!window.showSaveFilePicker) return false;
  try {
    const handle = await window.showSaveFilePicker({
      suggestedName: filename || "document.docx",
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
    let written = null;
    try {
      written = await handle.getFile();
    } catch {
      written = null;
    }
    if (!written || (blob.size > 0 && Math.abs(written.size - blob.size) > 2)) {
      throw new Error("הכתיבה לקובץ לא אומתה");
    }
    await setDocxFileHandle(handle);
    state.docxFile = written;
    state.docxName = handle.name || state.docxName;
    state.autosaveHintShown = false;
    showToast(`נשמר: ${handle.name} — מכאן והלאה נשמר אוטומטית`, 4000);
    setDirty(false);
    setSaveHint("נשמר", "ok");
    updateStatusBar();
    return true;
  } catch (e) {
    if (e.name === "AbortError") {
      if (!options.silentAbort) {
        showToast("השמירה בוטלה — העבודה שמורה בשרת ולא תאבד", 4000);
      }
      return false;
    }
    console.warn("saveAs failed", e);
    return false;
  }
}

async function doSaveAs() {
  try {
    await flushPendingEdits();
    await ensureServerSession();
    await apiWithSessionRetry("/save", { method: "POST" });
    const res = await apiFetch("/download");
    if (!res.ok) throw new Error("שגיאה בקבלת הקובץ לשמירה");
    const blob = await res.blob();
    const filename = state.docxFile?.name || state.docxName || "document.docx";
    await saveAsToNewFile(blob, filename);
  } catch (e) {
    showToast(e.message);
  }
}

async function doSave() {
  const scrolls = capturePanelScrolls();
  state.freezeViewScroll = true;
  try {
    await flushPendingEdits();
    await ensureServerSession();

    const result = await apiWithSessionRetry("/save", { method: "POST" });
    if (!result.success) return;

    // השרת שומר תמיד עותק עבודה לדיסק. אם אין שום שינוי (לא בשרת ולא בלקוח) —
    // אין מה לייצא. אחרת נמשיך לכתוב לקובץ של המשתמשת.
    if (!result.changed && !state.dirty) {
      showToast("אין שינויים לשמירה");
      return;
    }

    let res = await apiFetch("/download");
    if (!res.ok) {
      await ensureServerSession({ force: true });
      res = await apiFetch("/download");
      if (!res.ok) throw new Error("שגיאה בקבלת הקובץ לשמירה");
    }
    const blob = await res.blob();
    const filename = state.docxFile?.name || result.docx_name || "document.docx";

    let savedOk = false;

    // 1) יש קובץ ידוע — כותבים אליו ישירות, בלי שום שאלה
    if (state.docxFileHandle) {
      let status = "failed";
      try {
        status = await saveBlobToKnownDocx(blob);
      } catch (e) {
        console.warn("save to known handle failed", e);
        status = "failed";
      }

      if (status === "ok") {
        showToast(`נשמר: ${state.docxFileHandle.name}`);
        setDirty(false);
        setSaveHint("נשמר", "ok");
        savedOk = true;
      } else if (status === "mismatch") {
        await setDocxFileHandle(null);
        showToast("הקובץ הזכור אינו תואם למסמך הפתוח — בחרי היכן לשמור", 4000);
      } else if (status === "denied") {
        showToast("נדרשת הרשאת כתיבה לקובץ — אשרי בבקשה", 4000);
      }
    }

    // 2) אין קובץ ידוע (או שנכשל) — פעם אחת בוחרים מיקום, ונזכור להמשך
    if (!savedOk) {
      savedOk = await saveAsToNewFile(blob, filename, { silentAbort: false });
    }

    if (!savedOk) {
      await downloadDocxBlob(filename);
      showToast("הקובץ הורד לתיקיית ההורדות — העבודה שמורה גם בשרת", 5000);
      setDirty(false);
    }

    clearDocumentSelectionMemory();
    state.blockDomToServerSync = false;
    state.replacing = false;
    state.loaded = true;
    updateStatusBar();
    updateTtsButtons();
  } catch (e) {
    showToast(e.message);
  } finally {
    state.freezeViewScroll = false;
    // משחזרים Word + PDF + ציטוטים למיקום שלפני השמירה
    restorePanelScrolls(scrolls, { stubborn: true });
  }
}

downloadBtn.addEventListener("click", async () => {
  try {
    await downloadDocxBlob(state.docxFile?.name || state.docxName || "document.docx");
  } catch (e) {
    showToast(e.message);
  }
});

function escapeHtml(str) {
  const div = document.createElement("div");
  div.textContent = str;
  return div.innerHTML;
}
