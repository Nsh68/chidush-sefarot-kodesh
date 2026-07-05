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
};

const SCROLL_DURATION_MS = 800;
const SCROLL_COOLDOWN_MS = 500;
const HOVER_DELAY_MS = 450;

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
    statusBar.textContent = `${result.docx_name} | ${result.quotes_name} — ${paraCount} פסקאות, ${quoteCount} ציטוטים`;
    state.statusMessage = statusBar.textContent;

    undoBtn.disabled = false;
    searchInput.disabled = false;
    downloadBtn.disabled = false;
    setDirty(false);

    if (paraCount === 0) {
      showToast("המסמך נטען אך לא נמצא טקסט");
    } else if (quoteCount === 0) {
      showToast('לא נמצאו ציטוטים — בדקי את שמות העמודות בקובץ');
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

async function refreshAll() {
  const [docData, quotesData] = await Promise.all([
    api("/document"),
    api("/quotes"),
  ]);
  state.paragraphs = docData.paragraphs;
  state.quotes = quotesData.quotes;
  await renderDocument(state.currentMatches);
  renderQuotes(searchInput.value);
}

function renderParagraphText(text, matches) {
  if (!matches.length) return escapeHtml(text);
  const sorted = [...matches].sort((a, b) => a.start - b.start);
  let html = "";
  let pos = 0;
  for (const m of sorted) {
    const start = Number(m.start);
    const end = Number(m.end);
    if (end <= start || start < pos) continue;
    html += escapeHtml(text.slice(pos, start));
    html += `<span class="quote-match">${escapeHtml(text.slice(start, end))}</span>`;
    pos = end;
  }
  html += escapeHtml(text.slice(pos));
  return html;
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
  if (!container || !element || !container.contains(element)) return;
  const targetTop = getCenterScrollTop(container, element);
  await animateScrollTop(container, targetTop);
}

async function scrollDocToQuote() {
  const target =
    docContent.querySelector(".quote-match") ||
    docContent.querySelector(".doc-paragraph.highlighted");
  if (target) await centerInContainer(docContent, target);
}

async function scrollQuotesToRow(quoteId) {
  const row = quotesList.querySelector(`.quote-row[data-id="${quoteId}"]`);
  if (row) await centerInContainer(quotesList, row);
}

function scrollBothPanelsToQuote(quoteId) {
  afterLayout(async () => {
    const token = lockScrollDuringAnimation();
    const row = quotesList.querySelector(`.quote-row[data-id="${quoteId}"]`);
    const docTarget =
      docContent.querySelector(".quote-match") ||
      docContent.querySelector(".doc-paragraph.highlighted");

    const jobs = [];
    if (row) jobs.push(scrollQuotesToRow(quoteId));
    if (docTarget) jobs.push(scrollDocToQuote());
    await Promise.all(jobs);

    if (token !== state.scrollAnimToken) return;
    unlockScrollAfterAnimation(token);
  });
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
  await selectQuote(next.id, false, true);
}

function getParagraphPlainText(el) {
  return el.innerText.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
}

function collectParagraphEditsFromDOM() {
  const edits = [];
  docContent.querySelectorAll(".doc-paragraph[data-para]").forEach((el) => {
    const idx = parseInt(el.dataset.para, 10);
    const text = getParagraphPlainText(el);
    const para = state.paragraphs.find((p) => p.index === idx);
    if (para && para.text !== text) edits.push({ idx, text });
  });
  return edits;
}

async function syncParagraphEdit(paraIndex, text, options = {}) {
  const para = state.paragraphs.find((p) => p.index === paraIndex);
  if (!para || para.text === text) return;

  try {
    const result = await api("/edit-paragraph", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ paragraph_index: paraIndex, text }),
    });
    if (result.success && result.changed) {
      para.text = result.text ?? text;
      setDirty(true);
      if (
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
    if (!options.silent) showToast(e.message);
  }
}

async function syncParagraphFromElement(el, options = {}) {
  const paraIndex = parseInt(el.dataset.para, 10);
  if (Number.isNaN(paraIndex)) return;
  await syncParagraphEdit(paraIndex, getParagraphPlainText(el), options);
}

async function flushPendingEdits() {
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
    syncParagraphFromElement(para, { silent: true });
  });

  docContent.addEventListener("input", (e) => {
    const para = e.target.closest(".doc-paragraph[contenteditable]");
    if (!para) return;
    clearTimeout(state.editDebounceTimer);
    state.editDebounceTimer = setTimeout(() => {
      syncParagraphFromElement(para, { silent: true });
    }, 1200);
  });
}

bindDocumentEditors();

async function renderDocument(highlightMatches = []) {
  if (state.manualEditActive && state.editingParaIndex != null) {
    await flushPendingEdits();
    applyQuoteHighlights(highlightMatches);
    if (highlightMatches.length) {
      afterLayout(() => scrollDocToQuote());
    }
    return;
  }

  await flushPendingEdits();

  if (!state.paragraphs.length) {
    docContent.innerHTML = '<p class="placeholder">אין תוכן במסמך</p>';
    return;
  }

  const highlightParaIndices = new Set(
    highlightMatches.map((m) => Number(m.paragraph_index))
  );

  docContent.innerHTML = state.paragraphs
    .map((p) => {
      const paraIdx = Number(p.index);
      const isHighlighted = highlightParaIndices.has(paraIdx);
      const paraMatches = highlightMatches.filter(
        (m) => Number(m.paragraph_index) === paraIdx
      );
      const text = renderParagraphText(p.text, paraMatches);
      const tableClass = p.source === "table" ? " doc-table-row" : "";
      const tableHint =
        p.source === "table"
          ? ' title="שורת טבלה — הפרידי בין תאים עם  |  אם צריך"'
          : "";
      return `<div class="doc-paragraph doc-editable${tableClass}${isHighlighted ? " highlighted" : ""}" data-para="${p.index}" data-source="${p.source || "paragraph"}" contenteditable="true"${tableHint}>${text}</div>`;
    })
    .join("");

  if (highlightMatches.length) {
    afterLayout(() => scrollDocToQuote());
  }
}

function applyQuoteHighlights(highlightMatches) {
  const highlightParaIndices = new Set(
    highlightMatches.map((m) => Number(m.paragraph_index))
  );

  docContent.querySelectorAll(".doc-paragraph[data-para]").forEach((el) => {
    const paraIdx = parseInt(el.dataset.para, 10);
    const para = state.paragraphs.find((p) => p.index === paraIdx);
    if (!para) return;

    if (paraIdx === state.editingParaIndex) {
      el.classList.toggle(
        "highlighted",
        highlightParaIndices.has(paraIdx)
      );
      return;
    }

    const paraMatches = highlightMatches.filter(
      (m) => Number(m.paragraph_index) === paraIdx
    );
    el.innerHTML = renderParagraphText(para.text, paraMatches);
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
      return `
    <div class="quote-row ${statusClass(quote.status)}${isSelected ? " selected" : ""}"
         data-id="${quote.id}">
      <div class="quote-row-body">
        <div class="quote-plain">${escapeHtml(quote.plain_text || "")}</div>
        <div class="quote-meta">
          <span>${escapeHtml(quote.source || "—")}</span>
          <span class="quote-status ${statusLabelClass(quote.status)}">${quote.status}</span>
        </div>
      </div>
      <div class="quote-row-actions">
        <button class="btn btn-gold btn-sm row-replace-btn" data-id="${quote.id}" ${quote.status === "הוחלף" || state.replacing ? "disabled" : ""}>החלף</button>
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

searchInput.addEventListener("input", () => renderQuotes(searchInput.value));

quotesList.addEventListener("mousemove", (e) => {
  if (state.scrollLocked || state.replacing || state.manualEditActive) return;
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
  if (state.scrollLocked) return;
  clearTimeout(state.hoverTimer);
  state.hoverTimer = setTimeout(() => {
    if (state.scrollLocked) return;
    selectQuote(quoteId, false);
  }, HOVER_DELAY_MS);
}

async function selectQuote(quoteId, isClick = false, force = false) {
  if (state.scrollLocked && !isClick && !force) return;
  if (
    !isClick &&
    !force &&
    quoteId === state.selectedQuoteId &&
    state.currentMatches.length
  ) {
    return;
  }
  const requestId = ++state.locateRequestId;
  state.selectedQuoteId = quoteId;
  const quote = state.quotes.find((q) => q.id === quoteId);
  if (!quote) return;

  updateSelectedRow(quoteId, "locating");
  statusBar.textContent = "מחפש במסמך...";

  try {
    const loc = await api("/locate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ quote_id: quoteId }),
    });
    if (requestId !== state.locateRequestId) return;

    state.currentMatches = loc.matches || [];
    updateSelectedRow(quoteId, loc.found ? "" : "not-found");
    restoreStatusBar();

    if (loc.found) {
      await renderDocument(state.currentMatches);
      scrollBothPanelsToQuote(quoteId);
      if (loc.total_matches > 1 && isClick) {
        showToast(`נמצאו ${loc.total_matches} מופעים — מחליף את הראשון`);
      }
    } else {
      state.currentMatches = [];
      await renderDocument();
      if (isClick) {
        showToast("הציטוט לא נמצא במסמך — ייתכן הבדל בין OCR לטבלה");
      }
    }
  } catch (e) {
    if (requestId === state.locateRequestId) {
      updateSelectedRow(quoteId, "not-found");
      restoreStatusBar();
      showToast(e.message);
    }
  }
}

async function doReplace(quoteId) {
  if (state.replacing) return;
  state.replacing = true;
  renderQuotes(searchInput.value);

  try {
    if (state.selectedQuoteId !== quoteId || !state.currentMatches.length) {
      await selectQuote(quoteId, true);
      if (!state.currentMatches.length) return;
    }

    const result = await api("/replace", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ quote_id: quoteId, match_index: 0 }),
    });

    if (result.success) {
      showToast("הוחלף — לחצי 'שמור מסמך' לשמירה לקובץ");
      setDirty(true);
      state.currentMatches = [];
      await refreshAll();
      await advanceToNextQuote(quoteId);
    } else {
      showToast(result.error || "שגיאה בהחלפה");
    }
  } catch (e) {
    showToast(e.message);
  } finally {
    state.replacing = false;
    renderQuotes(searchInput.value);
  }
}

async function doSkip(quoteId) {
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
    await refreshAll();
    await advanceToNextQuote(quoteId);
  } catch (e) {
    showToast(e.message);
  }
}

async function doUndo() {
  try {
    const result = await api("/undo", { method: "POST" });
    if (result.success) {
      showToast("בוטל");
      setDirty(true);
      await refreshAll();
      renderQuotes(searchInput.value);
    } else {
      showToast(result.error || "אין מה לבטל");
    }
  } catch (e) {
    showToast(e.message);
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

    if (state.docxFileHandle) {
      try {
        await writeBlobToHandle(state.docxFileHandle, blob);
        showToast(`נשמר בקובץ המקורי: ${state.docxFileHandle.name}`);
        setDirty(false);
        return;
      } catch {
        showToast("לא ניתן לכתוב לקובץ המקורי — מוריד עותק");
      }
    }

    if (window.showSaveFilePicker) {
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
        return;
      } catch (e) {
        if (e.name === "AbortError") {
          showToast("השמירה בוטלה");
          return;
        }
      }
    }

    await downloadDocxBlob(filename);
    showToast("הקובץ הורד — שמרי אותו במקום המסמך המקורי");
    setDirty(false);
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
