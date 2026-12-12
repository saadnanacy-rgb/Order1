"use strict";

/* ================= الإعدادات ================= */
const STORAGE_KEY_1 = "excel_ocr_list1_v3";
const STORAGE_KEY_2 = "excel_ocr_list2_v3";
const STORAGE_KEY_OPTS = "excel_ocr_opts_v5";
const CACHE_NAME = "excel-ocr-sorter-v5";

const TESS_VER = "5.1.1";
const CDN = {
  xlsx: "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js",
  worker: `https://cdn.jsdelivr.net/npm/tesseract.js@${TESS_VER}/dist/worker.min.js`,
  core: `https://cdn.jsdelivr.net/npm/tesseract.js-core@${TESS_VER}`,
  lang: "https://tessdata.projectnaptha.com/4.0.0"
};

/* ================= الحالة ================= */
let opts = Object.assign({ stripLeading: true, stripTrailing: false, fuzzy: true, lang: "ara+eng" }, loadJSON(STORAGE_KEY_OPTS, {}));
let list1 = loadJSON(STORAGE_KEY_1, []);
let list2 = loadJSON(STORAGE_KEY_2, []);
let finalList = [];
let removedFromFirst = [];   // [{item, by}]
let list2Match = [];         // لكل صنف حذف: الأصناف المطابقة في الأولى أو ""
let isOcrRunning = false;

const $ = (id) => document.getElementById(id);
const offlineBadge = $("offlineBadge"), cacheOfflineBtn = $("cacheOfflineBtn"), langSelect = $("langSelect");
const optStripLeading = $("optStripLeading"), optStripTrailing = $("optStripTrailing"), optFuzzy = $("optFuzzy");
const step1Input = $("step1Input"), step1Label = $("step1Label"), step1Progress = $("step1Progress"), step1ProgressText = $("step1ProgressText"), step1ProgressFill = $("step1ProgressFill");
const list1Count = $("list1Count"), list1El = $("list1El"), empty1 = $("empty1"), manual1Input = $("manual1Input"), manual1Btn = $("manual1Btn"), clear1Btn = $("clear1Btn"), export1Btn = $("export1Btn");
const step2Input = $("step2Input"), step2Label = $("step2Label"), step2Progress = $("step2Progress"), step2ProgressText = $("step2ProgressText"), step2ProgressFill = $("step2ProgressFill");
const list2Count = $("list2Count"), list2El = $("list2El"), empty2 = $("empty2"), manual2Input = $("manual2Input"), manual2Btn = $("manual2Btn"), clear2Btn = $("clear2Btn"), export2Btn = $("export2Btn");
const finalCount = $("finalCount"), finalSummary = $("finalSummary"), finalListEl = $("finalListEl"), emptyFinal = $("emptyFinal"), export3Btn = $("export3Btn"), exportAllBtn = $("exportAllBtn");
const removedDetails = $("removedDetails"), removedCount = $("removedCount"), removedListEl = $("removedListEl");

/* ================= التخزين ================= */
function loadJSON(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    const v = raw ? JSON.parse(raw) : fallback;
    if (Array.isArray(fallback)) return Array.isArray(v) ? v : fallback;
    return v && typeof v === "object" && !Array.isArray(v) ? v : fallback;
  } catch (e) { return fallback; }
}
function saveAll() {
  try {
    localStorage.setItem(STORAGE_KEY_1, JSON.stringify(list1));
    localStorage.setItem(STORAGE_KEY_2, JSON.stringify(list2));
    localStorage.setItem(STORAGE_KEY_OPTS, JSON.stringify(opts));
  } catch (e) { /* التخزين ممتلئ أو غير متاح */ }
}

/* ================= أوفلاين / Service Worker ================= */
if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("./sw.js").then(checkOfflineReadiness).catch(() => {
    offlineBadge.textContent = "المتصفح لا يدعم الحفظ";
  });
  navigator.serviceWorker.addEventListener("message", (event) => {
    if (event.data && event.data.type === "PRECACHE_DONE") {
      cacheOfflineBtn.disabled = false;
      if (event.data.successCount === event.data.total) {
        cacheOfflineBtn.textContent = "تم تجهيز التطبيق للعمل بدون إنترنت ✓";
        offlineBadge.textContent = "جاهز بدون نت ✓";
        offlineBadge.className = "badge badge-ok";
      } else {
        cacheOfflineBtn.textContent = `تم تحميل ${event.data.successCount} من ${event.data.total} — أعد المحاولة`;
      }
    }
  });
}

async function checkOfflineReadiness() {
  if (!("caches" in window)) return;
  try {
    const cache = await caches.open(CACHE_NAME);
    const need = [CDN.xlsx, CDN.worker, `${CDN.lang}/ara.traineddata.gz`, `${CDN.lang}/eng.traineddata.gz`];
    const found = await Promise.all(need.map((u) => cache.match(u)));
    if (found.every(Boolean)) {
      offlineBadge.textContent = "جاهز بدون نت ✓";
      offlineBadge.className = "badge badge-ok";
      cacheOfflineBtn.textContent = "مجهز للعمل بدون إنترنت ✓";
    } else {
      offlineBadge.textContent = "يحتاج تجهيز للأوفلاين";
      offlineBadge.className = "badge badge-warn";
    }
  } catch (e) {}
}

cacheOfflineBtn.addEventListener("click", async () => {
  if (!("serviceWorker" in navigator)) return;
  try {
    const reg = await navigator.serviceWorker.ready;
    const sw = navigator.serviceWorker.controller || reg.active;
    if (!sw) {
      alert("أعد تحميل الصفحة مرة واحدة ثم اضغط الزر لتفعيل الحفظ بدون نت.");
      return;
    }
    cacheOfflineBtn.disabled = true;
    cacheOfflineBtn.textContent = "جاري تحميل ملفات اللغة والإكسل (~25MB)...";
    sw.postMessage({ type: "PRECACHE_OFFLINE" });
  } catch (e) {
    alert("تعذر الاتصال بخدمة الحفظ بدون نت.");
  }
});

/* ================= التطبيع والمطابقة ================= */
function normalizeForCompare(str) {
  return String(str)
    .normalize("NFKC")
    .replace(/[٠-٩]/g, (d) => String(d.charCodeAt(0) - 0x0660))
    .replace(/[۰-۹]/g, (d) => String(d.charCodeAt(0) - 0x06F0))
    .replace(/[\u064B-\u065F\u0670\u0640\u200E\u200F\u202A-\u202E\u2066-\u2069]/g, "")
    .replace(/[أإآٱ]/g, "ا")
    .replace(/ة/g, "ه")
    .replace(/[ىئ]/g, "ي")
    .replace(/ؤ/g, "و")
    .replace(/[^A-Za-z0-9\u0621-\u064A]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

function levenshtein(a, b) {
  if (a === b) return 0;
  if (!a.length) return b.length;
  if (!b.length) return a.length;
  let prev = new Array(b.length + 1);
  for (let j = 0; j <= b.length; j++) prev[j] = j;
  for (let i = 1; i <= a.length; i++) {
    const cur = [i];
    for (let j = 1; j <= b.length; j++) {
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    }
    prev = cur;
  }
  return prev[b.length];
}

function isSimilar(ka, kb, fuzzy) {
  if (!ka || !kb) return false;
  if (ka === kb) return true;
  if (!fuzzy) return false;
  const max = Math.max(ka.length, kb.length);
  if (max < 5 || Math.abs(ka.length - kb.length) > 2) return false;
  // الأرقام يجب أن تتطابق تماماً (لتفادي دمج 250 مع 500)
  const na = ka.match(/\d+/g) || [], nb = kb.match(/\d+/g) || [];
  if (na.join(",") !== nb.join(",")) return false;
  return 1 - levenshtein(ka, kb) / max >= 0.85;
}

/* ================= التنظيف والترتيب ================= */
function cleanOcrLine(raw) {
  let s = String(raw)
    .normalize("NFKC")
    .replace(/[\u200E\u200F\u202A-\u202E\u2066-\u2069]/g, " ")
    .replace(/[|\[\]{}_=~—–<>«»•·°®©"'`\\]/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  if (opts.stripLeading) s = s.replace(/^(?:[\d٠-٩]{1,4}[\s.\-:)]+)+/, "").trim();
  if (opts.stripTrailing) {
    // حذف الأرقام/الأسعار الزائدة في نهاية السطر فقط دون المساس بلواحق الأسماء (مثل XR أو D)
    s = s.replace(/(?:\s+[\d٠-٩]+(?:[.,][\d٠-٩]+)?(?:\s*(?:ج\.?م|جنيه|ج|EGP|LE))?)+$/i, "").trim();
  }

  if (!/[A-Za-z\u0621-\u064A]{2,}/.test(s)) return null;
  const letters = (s.match(/[A-Za-z\u0621-\u064A]/g) || []).length;
  const nonSpace = s.replace(/\s+/g, "").length;
  if (!nonSpace || letters / nonSpace < 0.45) return null;
  return s;
}

const collator = new Intl.Collator(["en", "ar"], { sensitivity: "base", numeric: true });

function cleanAndSort(list, isRawOcr) {
  const seen = new Map();
  for (const raw of list) {
    const cleaned = isRawOcr ? cleanOcrLine(raw) : String(raw).replace(/\s+/g, " ").trim();
    if (!cleaned || cleaned.length < 2) continue;
    const key = normalizeForCompare(cleaned);
    if (key && !seen.has(key)) seen.set(key, cleaned);
  }
  return Array.from(seen.values()).sort((a, b) => collator.compare(a, b));
}

/* حساب الحذف: يرجع النهائي + المحذوف + مطابقة كل صنف حذف */
function computeSubtraction(first, toDelete, fuzzy) {
  const delKeys = toDelete.map(normalizeForCompare);
  const firstKeys = first.map(normalizeForCompare);
  const kept = [], removed = [];
  first.forEach((item, i) => {
    let by = null;
    for (let j = 0; j < delKeys.length; j++) {
      if (isSimilar(firstKeys[i], delKeys[j], fuzzy)) { by = toDelete[j]; break; }
    }
    if (by === null) kept.push(item); else removed.push({ item, by });
  });
  const matches = toDelete.map((_, j) => {
    const found = [];
    for (let i = 0; i < first.length; i++) {
      if (isSimilar(firstKeys[i], delKeys[j], fuzzy)) found.push(first[i]);
    }
    return found.join(" / ");
  });
  return { kept: cleanAndSort(kept, false), removed, matches };
}

/* ================= معالجة الصور ================= */
function preprocessImage(file) {
  return new Promise((resolve) => {
    const img = new Image();
    const url = URL.createObjectURL(file);
    img.onload = () => {
      URL.revokeObjectURL(url);
      const maxDim = Math.max(img.width, img.height);
      const scale = maxDim > 2200 ? 2200 / maxDim : Math.min(2, Math.max(1, 1600 / maxDim));
      const w = Math.max(1, Math.round(img.width * scale));
      const h = Math.max(1, Math.round(img.height * scale));
      const canvas = document.createElement("canvas");
      canvas.width = w; canvas.height = h;
      const ctx = canvas.getContext("2d");
      ctx.fillStyle = "#fff";
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(img, 0, 0, w, h);
      try {
        const imgData = ctx.getImageData(0, 0, w, h);
        const d = imgData.data;
        for (let i = 0; i < d.length; i += 4) {
          const gray = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
          d[i] = d[i + 1] = d[i + 2] = Math.min(255, Math.max(0, (gray - 128) * 1.25 + 128));
        }
        ctx.putImageData(imgData, 0, 0);
      } catch (e) {}
      canvas.toBlob((blob) => resolve(blob || file), "image/png");
    };
    img.onerror = () => { URL.revokeObjectURL(url); resolve(file); };
    img.src = url;
  });
}

function setOcrBusy(busy) {
  isOcrRunning = busy;
  step1Input.disabled = busy;
  step2Input.disabled = busy;
  step1Label.classList.toggle("disabled", busy);
  step2Label.classList.toggle("disabled", busy);
}

async function runOcrOnFiles(files, lang, box, text, fill) {
  setOcrBusy(true);
  box.classList.remove("hidden");
  fill.style.width = "0%";
  const lines = [];
  let current = 0;
  const total = files.length;
  const worker = await Tesseract.createWorker(lang, 1, {
    workerPath: CDN.worker,
    corePath: CDN.core,
    langPath: CDN.lang,
    logger: (m) => {
      if (m.status === "recognizing text") {
        fill.style.width = `${Math.round(((current + (m.progress || 0)) / total) * 100)}%`;
      }
    }
  });
  try {
    for (let i = 0; i < total; i++) {
      current = i;
      text.textContent = `جاري تحسين وقراءة صورة ${i + 1} من ${total}...`;
      const blob = await preprocessImage(files[i]);
      const res = await worker.recognize(blob);
      lines.push(...res.data.text.split(/\r?\n/).map((l) => l.trim()).filter(Boolean));
    }
    fill.style.width = "100%";
  } finally {
    await worker.terminate();
    box.classList.add("hidden");
    setOcrBusy(false);
  }
  return lines;
}

/* ================= العرض ================= */
function renderEditableList(arr, ulEl, emptyEl, countEl, exportBtn, onUpdate) {
  ulEl.innerHTML = "";
  countEl.textContent = arr.length;
  emptyEl.classList.toggle("hidden", arr.length > 0);
  exportBtn.disabled = arr.length === 0;

  arr.forEach((text, index) => {
    const li = document.createElement("li");
    li.className = "item-row";
    const num = document.createElement("span");
    num.className = "item-index";
    num.textContent = `${index + 1}.`;
    const span = document.createElement("span");
    span.className = "item-text";
    span.textContent = text;

    const editBtn = document.createElement("button");
    editBtn.className = "item-edit-btn";
    editBtn.type = "button";
    editBtn.textContent = "تعديل";
    editBtn.onclick = () => {
      const updated = prompt("تعديل الصنف:", text);
      if (updated !== null && updated.trim()) {
        const next = arr.slice();
        next[index] = updated.trim();
        onUpdate(cleanAndSort(next, false));
      }
    };

    const delBtn = document.createElement("button");
    delBtn.className = "item-del-btn";
    delBtn.type = "button";
    delBtn.textContent = "حذف";
    delBtn.onclick = () => {
      const next = arr.slice();
      next.splice(index, 1);
      onUpdate(next);
    };

    li.append(num, span, editBtn, delBtn);
    ulEl.appendChild(li);
  });
}

function appendRow(ul, index, text, extra) {
  const li = document.createElement("li");
  li.className = "item-row";
  const num = document.createElement("span");
  num.className = "item-index";
  num.textContent = `${index + 1}.`;
  const span = document.createElement("span");
  span.className = "item-text";
  span.textContent = text;
  li.append(num, span);
  if (extra) {
    const ex = document.createElement("span");
    ex.className = "item-extra";
    ex.textContent = extra;
    li.appendChild(ex);
  }
  ul.appendChild(li);
}

function renderAll() {
  optStripLeading.checked = opts.stripLeading;
  optStripTrailing.checked = opts.stripTrailing;
  optFuzzy.checked = opts.fuzzy;
  if (opts.lang) langSelect.value = opts.lang;

  renderEditableList(list1, list1El, empty1, list1Count, export1Btn, (next) => { list1 = next; saveAll(); renderAll(); });
  renderEditableList(list2, list2El, empty2, list2Count, export2Btn, (next) => { list2 = next; saveAll(); renderAll(); });

  const r = computeSubtraction(list1, list2, opts.fuzzy);
  finalList = r.kept;
  removedFromFirst = r.removed;
  list2Match = r.matches;

  finalListEl.innerHTML = "";
  finalCount.textContent = finalList.length;
  emptyFinal.classList.toggle("hidden", finalList.length > 0);
  export3Btn.disabled = finalList.length === 0;
  exportAllBtn.disabled = !(list1.length || list2.length || finalList.length);
  finalSummary.textContent = `الأولى (${list1.length}) − المحذوف فعلياً (${removedFromFirst.length}) = المتبقي (${finalList.length})`;
  finalList.forEach((t, i) => appendRow(finalListEl, i, t));

  removedListEl.innerHTML = "";
  removedCount.textContent = removedFromFirst.length;
  removedDetails.classList.toggle("hidden", removedFromFirst.length === 0);
  removedFromFirst.forEach((x, i) => appendRow(removedListEl, i, x.item, normalizeForCompare(x.item) === normalizeForCompare(x.by) ? "" : `≈ ${x.by}`));
}

/* ================= الأحداث ================= */
[[optStripLeading, "stripLeading"], [optStripTrailing, "stripTrailing"], [optFuzzy, "fuzzy"]].forEach(([el, key]) => {
  el.addEventListener("change", () => { opts[key] = el.checked; saveAll(); renderAll(); });
});
langSelect.addEventListener("change", () => { opts.lang = langSelect.value; saveAll(); });

function bindOcr(input, getLang, getTarget, setTarget, ui, errMsg) {
  input.addEventListener("change", async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length || isOcrRunning) { input.value = ""; return; }
    try {
      if (typeof Tesseract === "undefined") throw new Error("Tesseract غير محمّل");
      const lines = await runOcrOnFiles(files, getLang(), ui.box, ui.text, ui.fill);
      setTarget(cleanAndSort([...getTarget(), ...cleanAndSort(lines, true)], false));
      saveAll();
      renderAll();
    } catch (err) {
      console.error(err);
      alert(errMsg);
    } finally {
      input.value = "";
    }
  });
}
bindOcr(step1Input, () => langSelect.value, () => list1, (v) => (list1 = v),
  { box: step1Progress, text: step1ProgressText, fill: step1ProgressFill },
  "تعذر قراءة الصور. تأكد من الاتصال بالإنترنت أو من تجهيز الأوفلاين بالزر في الأعلى.");
bindOcr(step2Input, () => "ara", () => list2, (v) => (list2 = v),
  { box: step2Progress, text: step2ProgressText, fill: step2ProgressFill },
  "تعذر قراءة صور الحذف. تأكد من الاتصال بالإنترنت أو من تجهيز الأوفلاين بالزر في الأعلى.");

function bindManual(btn, input, getList, setList) {
  const add = () => {
    const lines = input.value.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
    if (!lines.length) return;
    setList(cleanAndSort([...getList(), ...lines], false));
    input.value = "";
    saveAll();
    renderAll();
  };
  btn.addEventListener("click", add);
  input.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); add(); } });
  input.addEventListener("paste", () => setTimeout(() => {
    if (/\r?\n/.test(input.value)) add();   // لصق عدة أسطر دفعة واحدة
  }, 0));
}
bindManual(manual1Btn, manual1Input, () => list1, (v) => (list1 = v));
bindManual(manual2Btn, manual2Input, () => list2, (v) => (list2 = v));

clear1Btn.addEventListener("click", () => {
  if (list1.length && confirm("هل تريد مسح القائمة الأولى؟")) { list1 = []; saveAll(); renderAll(); }
});
clear2Btn.addEventListener("click", () => {
  if (list2.length && confirm("هل تريد مسح قائمة الحذف؟")) { list2 = []; saveAll(); renderAll(); }
});

/* ================= التصدير ================= */
function getLocalDateStr() {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
}

function buildAndDownload(rows, header, sheetName, filePrefix, cols) {
  if (typeof XLSX === "undefined") { alert("مكتبة إكسل غير محملة. اتصل بالإنترنت مرة واحدة ثم أعد المحاولة."); return; }
  const ws = XLSX.utils.aoa_to_sheet([header, ...rows]);
  ws["!cols"] = cols;
  const wb = XLSX.utils.book_new();
  wb.Workbook = { Views: [{ RTL: true }] };
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  XLSX.writeFile(wb, `${filePrefix}_${getLocalDateStr()}.xlsx`);
}

function exportFirst() {
  if (!list1.length) return;
  buildAndDownload(list1.map((t, i) => [i + 1, t]), ["م", "الصنف"], "الأصناف الأولى", "1_first_items", [{ wch: 8 }, { wch: 45 }]);
}
function exportDeleted() {
  if (!list2.length) return;
  const rows = list2.map((t, i) => [i + 1, t, list2Match[i] || "", list2Match[i] ? "تم حذفه من الأولى" : "غير موجود في الأولى"]);
  buildAndDownload(rows, ["م", "الصنف المطلوب حذفه", "المطابق في الأولى", "الحالة"], "أصناف الحذف", "2_deleted_items", [{ wch: 8 }, { wch: 40 }, { wch: 40 }, { wch: 22 }]);
}
function exportFinal() {
  if (!finalList.length) return;
  buildAndDownload(finalList.map((t, i) => [i + 1, t]), ["م", "الصنف"], "النهائي بعد الحذف", "3_final_after_delete", [{ wch: 8 }, { wch: 45 }]);
}

export1Btn.addEventListener("click", exportFirst);
export2Btn.addEventListener("click", exportDeleted);
export3Btn.addEventListener("click", exportFinal);
exportAllBtn.addEventListener("click", () => {
  [exportFirst, exportDeleted, exportFinal].forEach((fn, i) => setTimeout(fn, i * 400));
});

renderAll();
