const state = {
  loaded: false,
  loading: false,
  quotes: [],
  paragraphs: [],
  selectedQuoteId: null,
  currentMatches: [],
  docxFile: null,
  quotesFile: null,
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
};

const SCROLL_DURATION_MS = 500;
const SCROLL_COOLDOWN_MS = 250;
const HOVER_DELAY_MS = 280;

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
const pdfFrame = $("#pdf-frame");
const pdfPlaceholder = $("#pdf-placeholder");
const pdfPanel = $("#pdf-panel");
const pdfClearBtn = $("#pdf-clear-btn");
const pdfTitleName = $("#pdf-title-name");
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

async function loadFiles() {
  if (!state.docxFile || !state.quotesFile || state.loading) return;
  state.loading = true;
  const form = new FormData();
  form.append("docx", state.docxFile);
  form.append("quotes_file", state.quotesFile);
  try {
    statusBar.textContent = "טוען קבצים...";
    const result = await api("/load", { method: "POST", body: form });
    state.loaded = true;
    state.paragraphs = result.paragraphs || [];
    state.quotes = result.quotes || [];
    state.selectedQuoteId = null;
    state.currentMatches = [];
    await renderDocument();
    renderQuotes();

    const paraCount = result.paragraph_count ?? state.paragraphs.length;
    const quoteCount = result.quote_count ?? state.quotes.length;
    const readyCount = result.ready_count ?? state.quotes.filter((q) => !q.replace_error).length;
    const invalidCount = result.invalid_count ?? quoteCount - readyCount;
    const readyPart =
      invalidCount > 0
        ? ` — ${readyCount} מוכנים להחלפה, ${invalidCount} חסרים ניקוד`
        : "";
    statusBar.textContent = `${result.docx_name} | ${result.quotes_name} — ${paraCount} פסקאות, ${quoteCount} ציטוטים${readyPart}`;
    state.statusMessage = statusBar.textContent;

    undoBtn.disabled = false;
    searchInput.disabled = false;
    downloadBtn.disabled = false;
    setDirty(false);

    if (paraCount === 0) {
      showToast("המסמך נטען אך לא נמצא טקסט");
    } else if (quoteCount === 0) {
      showToast('לא נמצאו ציטוטים — בדקי את שמות העמודות בקובץ');
    } else if (invalidCount > 0) {
      showToast(
        `${readyCount} ציטוטים מוכנים להחלפה. ${invalidCount} שורות חסרות ניקוד בעמודת «טקסט_מנוקד» — מסומנות באדום.`,
        6000
      );
    } else {
      const saveHint = state.docxFileHandle
        ? " — שמירה תעדכן את קובץ ה-Word המקורי"
        : "";
      showToast(`הקבצים נטענו${saveHint}`);
    }
  } catch (e) {
    statusBar.textContent = "שגיאה בטעינה";
    showToast(e.message);
  } finally {
    state.loading = false;
  }
}

function onFileChange() {
  if (state.docxFile && state.quotesFile) {
    loadFiles();
  } else {
    const parts = [];
    if (state.docxFile) parts.push(state.docxFile.name);
    if (state.quotesFile) parts.push(state.quotesFile.name);
    statusBar.textContent = parts.length
      ? `נבחר: ${parts.join(" + ")} — בחרי את הקובץ השני`
      : "בחרי קובץ Word וקובץ ציטוטים";
  }
}

docxInput.addEventListener("change", () => {
  state.docxFile = docxInput.files[0] || null;
  if (state.docxFile) state.docxFileHandle = null;
  state.loaded = false;
  onFileChange();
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
      state.loaded = false;
      onFileChange();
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
  state.loaded = false;
  onFileChange();
});

function clearPdfViewer() {
  if (state.pdfUrl) {
    URL.revokeObjectURL(state.pdfUrl);
  }
  state.pdfUrl = null;
  state.pdfName = "";
  if (pdfFrame) {
    pdfFrame.src = "";
    pdfFrame.classList.add("hidden");
  }
  if (pdfPlaceholder) pdfPlaceholder.classList.remove("hidden");
  if (pdfPanel) pdfPanel.classList.add("panel-pdf--empty");
  if (pdfClearBtn) pdfClearBtn.disabled = true;
  if (pdfTitleName) pdfTitleName.textContent = "";
}

function loadPdfFile(file) {
  if (!file) return;
  clearPdfViewer();
  state.pdfUrl = URL.createObjectURL(file);
  state.pdfName = file.name || "סריקה.pdf";
  if (pdfFrame) {
    pdfFrame.src = state.pdfUrl;
    pdfFrame.classList.remove("hidden");
  }
  if (pdfPlaceholder) pdfPlaceholder.classList.add("hidden");
  if (pdfPanel) pdfPanel.classList.remove("panel-pdf--empty");
  if (pdfClearBtn) pdfClearBtn.disabled = false;
  if (pdfTitleName) pdfTitleName.textContent = `— ${state.pdfName}`;
  showToast(`PDF נטען: ${state.pdfName}`);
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
    if (pdfInput) pdfInput.value = "";
    showToast("PDF הוסר");
  });
}

async function refreshAll(options = {}) {
  const [docData, quotesData] = await Promise.all([
    api("/document"),
    api("/quotes"),
  ]);
  state.paragraphs = docData.paragraphs;
  state.quotes = quotesData.quotes;
  if (options.skipFlushEdits) state.skipFlushEdits = true;
  await renderDocument(state.currentMatches);
  state.skipFlushEdits = false;
  renderQuotes(searchInput.value);
  scrollToSelectedQuote();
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
