/* Cell Translator – Excel add-in
 * Translates the text in the selected cells and keeps an undo history.
 * The ribbon buttons and the task pane share this one page (shared runtime),
 * so "Undo" works no matter which one you used to translate.
 */

const LANGUAGES = {
  en: "English", ar: "Arabic", fr: "French", es: "Spanish", de: "German",
  it: "Italian", pt: "Portuguese", nl: "Dutch", ru: "Russian", tr: "Turkish",
  zh: "Chinese (Simplified)", "zh-TW": "Chinese (Traditional)", ja: "Japanese",
  ko: "Korean", hi: "Hindi", ur: "Urdu", fa: "Persian", he: "Hebrew",
  id: "Indonesian", ms: "Malay", th: "Thai", vi: "Vietnamese", pl: "Polish",
  uk: "Ukrainian", sv: "Swedish", no: "Norwegian", da: "Danish", fi: "Finnish",
  el: "Greek", cs: "Czech", ro: "Romanian", hu: "Hungarian", bn: "Bengali",
  sw: "Swahili",
};

const MAX_UNDO = 20;          // how many translations you can undo
const MAX_CELLS = 2000;       // safety limit per translation
const CHUNK_LIMIT = 450;      // the free API accepts up to 500 chars per request
const PARALLEL_REQUESTS = 4;

const undoStack = [];
let busy = false;

/* ---------------- settings (saved in the browser storage) ---------------- */

function getSettings() {
  return {
    from: localStorage.getItem("ct.from") || "en",
    to: localStorage.getItem("ct.to") || "ar",
    mode: localStorage.getItem("ct.mode") || "replace",
    email: localStorage.getItem("ct.email") || "",
  };
}

function saveSettings(s) {
  localStorage.setItem("ct.from", s.from);
  localStorage.setItem("ct.to", s.to);
  localStorage.setItem("ct.mode", s.mode);
  localStorage.setItem("ct.email", s.email);
}

/* ---------------- translation service ---------------- */

// Split long text into pieces the API accepts, preferring sentence boundaries.
function splitText(text) {
  if (text.length <= CHUNK_LIMIT) return [text];
  const parts = text.match(/[^.!?。！？\n]+[.!?。！？\n]*\s*/g) || [text];
  const chunks = [];
  let current = "";
  for (let part of parts) {
    while (part.length > CHUNK_LIMIT) {          // one very long sentence
      if (current) { chunks.push(current); current = ""; }
      let cut = part.lastIndexOf(" ", CHUNK_LIMIT);
      if (cut < CHUNK_LIMIT / 2) cut = CHUNK_LIMIT;
      chunks.push(part.slice(0, cut));
      part = part.slice(cut);
    }
    if ((current + part).length > CHUNK_LIMIT) { chunks.push(current); current = ""; }
    current += part;
  }
  if (current) chunks.push(current);
  return chunks;
}

async function translateChunk(text, from, to, email) {
  const url = new URL("https://api.mymemory.translated.net/get");
  url.searchParams.set("q", text);
  url.searchParams.set("langpair", `${from}|${to}`);
  if (email) url.searchParams.set("de", email);

  const res = await fetch(url.toString());
  if (!res.ok) throw new Error(`Translation service error (${res.status}).`);
  const data = await res.json();
  if (String(data.responseStatus) !== "200") {
    throw new Error(data.responseDetails || "The translation service refused the request.");
  }
  const translated = decodeEntities(data.responseData.translatedText);
  if (/^MYMEMORY WARNING/i.test(translated)) throw new Error(translated); // daily limit reached
  return translated;
}

function decodeEntities(s) {
  const t = document.createElement("textarea");
  t.innerHTML = s;
  return t.value;
}

async function translateText(text, from, to, email) {
  // keep leading/trailing spaces as they were
  const lead = text.match(/^\s*/)[0];
  const trail = text.match(/\s*$/)[0];
  const core = text.trim();
  const pieces = splitText(core);
  const out = [];
  for (const p of pieces) out.push(await translateChunk(p.trim(), from, to, email));
  return lead + out.join(" ") + trail;
}

// Run tasks with a few at a time, reporting progress.
async function runLimited(items, worker, onProgress) {
  const results = new Array(items.length);
  let next = 0, done = 0;
  async function lane() {
    while (next < items.length) {
      const i = next++;
      results[i] = await worker(items[i]);
      onProgress(++done, items.length);
    }
  }
  await Promise.all(Array.from({ length: Math.min(PARALLEL_REQUESTS, items.length) }, lane));
  return results;
}

/* ---------------- Excel actions ---------------- */

function isTranslatable(value, formula) {
  if (typeof value !== "string" || value.trim() === "") return false;
  if (typeof formula === "string" && formula.startsWith("=")) return false; // keep formulas
  if (/^[\d\s.,:;%+\-\/()$€£¥]*$/.test(value)) return false;               // numbers, dates, codes
  return true;
}

async function translateSelection() {
  if (busy) return;
  const settings = getSettings();
  if (settings.from === settings.to) throw new Error("“From” and “To” are the same language.");
  busy = true;
  setBusy(true);
  try {
    await Excel.run(async (ctx) => {
      const selected = ctx.workbook.getSelectedRange();
      const sheet = selected.worksheet;
      // Ignore the empty part of a selection (e.g. a whole column).
      const target = selected.getIntersectionOrNullObject(sheet.getUsedRange(true));
      sheet.load("name");
      target.load("isNullObject,address,values,formulas,rowCount,columnCount");
      await ctx.sync();

      if (target.isNullObject) throw new Error("The selected cells are empty.");
      if (target.rowCount * target.columnCount > MAX_CELLS) {
        throw new Error(`Please select ${MAX_CELLS} cells or fewer.`);
      }

      const dest = settings.mode === "right"
        ? target.getOffsetRange(0, target.columnCount)
        : target;
      dest.load("address,formulas");
      await ctx.sync();

      // Find the unique texts to translate.
      const unique = new Set();
      target.values.forEach((row, r) => row.forEach((v, c) => {
        if (isTranslatable(v, target.formulas[r][c])) unique.add(v);
      }));
      if (unique.size === 0) throw new Error("No text found in the selected cells.");

      const texts = [...unique];
      const translated = await runLimited(
        texts,
        (t) => translateText(t, settings.from, settings.to, settings.email),
        (done, total) => setStatus(`Translating… ${done} / ${total}`)
      );
      const lookup = new Map(texts.map((t, i) => [t, translated[i]]));

      // Build the new cell contents, leaving other cells untouched.
      const before = dest.formulas;
      const after = before.map((row) => row.slice());
      target.values.forEach((row, r) => row.forEach((v, c) => {
        if (lookup.has(v)) {
          let t = lookup.get(v);
          if (/^[=+\-@]/.test(t)) t = "'" + t;   // don't let text become a formula
          after[r][c] = t;
        }
      }));

      dest.formulas = after;
      await ctx.sync();

      undoStack.push({
        sheet: sheet.name,
        address: dest.address.split("!").pop(),
        formulas: before,
      });
      if (undoStack.length > MAX_UNDO) undoStack.shift();

      const name = (code) => LANGUAGES[code] || code;
      setStatus(`Translated ${texts.length} text(s) from ${name(settings.from)} to ${name(settings.to)}.`, "ok");
    });
  } finally {
    busy = false;
    setBusy(false);
  }
}

async function undoTranslation() {
  if (busy) return;
  const last = undoStack.pop();
  if (!last) throw new Error("Nothing to undo.");
  busy = true;
  setBusy(true);
  try {
    await Excel.run(async (ctx) => {
      const range = ctx.workbook.worksheets.getItem(last.sheet).getRange(last.address);
      range.formulas = last.formulas;
      range.select();
      await ctx.sync();
    });
    setStatus(`Undone. ${undoStack.length} more step(s) can be undone.`, "ok");
  } catch (e) {
    undoStack.push(last); // keep it so the user can try again
    throw e;
  } finally {
    busy = false;
    setBusy(false);
  }
}

/* ---------------- ribbon buttons ---------------- */

// Ribbon buttons can't show messages by themselves, so on an error
// we open the task pane where the message is visible.
function ribbonAction(fn) {
  return async (event) => {
    try {
      await fn();
    } catch (e) {
      setStatus(e.message || String(e), "error");
      try { await Office.addin.showAsTaskpane(); } catch (_) { /* ignore */ }
    } finally {
      event.completed();
    }
  };
}

/* ---------------- task pane UI ---------------- */

const $ = (id) => document.getElementById(id);

function setStatus(text, kind = "") {
  const el = $("status");
  if (!el) return;
  el.textContent = text;
  el.className = kind;
}

function setBusy(on) {
  ["translate", "undo"].forEach((id) => { if ($(id)) $(id).disabled = on; });
}

function readForm() {
  return {
    from: $("from").value,
    to: $("to").value,
    mode: document.querySelector('input[name="mode"]:checked').value,
    email: $("email").value.trim(),
  };
}

function initUI() {
  const s = getSettings();
  for (const sel of [$("from"), $("to")]) {
    const sorted = Object.entries(LANGUAGES).sort((a, b) => a[1].localeCompare(b[1]));
    for (const [code, name] of sorted) sel.add(new Option(name, code));
  }
  $("from").value = s.from;
  $("to").value = s.to;
  document.querySelector(`input[name="mode"][value="${s.mode}"]`).checked = true;
  $("email").value = s.email;

  const save = () => saveSettings(readForm());
  ["from", "to", "email"].forEach((id) => $(id).addEventListener("change", save));
  document.querySelectorAll('input[name="mode"]').forEach((r) => r.addEventListener("change", save));

  $("swap").onclick = () => {
    [$("from").value, $("to").value] = [$("to").value, $("from").value];
    save();
  };

  const uiAction = (fn) => async () => {
    save();
    try { await fn(); } catch (e) { setStatus(e.message || String(e), "error"); }
  };
  $("translate").onclick = uiAction(translateSelection);
  $("undo").onclick = uiAction(undoTranslation);
}

Office.onReady(() => {
  Office.actions.associate("translateSelection", ribbonAction(translateSelection));
  Office.actions.associate("undoTranslation", ribbonAction(undoTranslation));
  initUI();
});
