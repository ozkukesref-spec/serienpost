import { render, fieldsUsed, splitList, isEmail, formatValue, escapeHtml } from "./merge.js";
import { readListFile, parseCsvText, contactsToList, OPS, matchRule } from "./recipients.js";
import { graph, me, listContacts, sendMessage, naaSupported } from "./graph.js";

const $ = (id) => document.getElementById(id);
const LS = "serienpost.";
const fkey = (n) => String(n).normalize("NFC").toLowerCase();

const state = {
  sheets: [],
  sheetIdx: 0,
  columns: [],
  rows: [], // {data, sel}
  map: { to: "", name: "", cc: "", bcc: "", att: "" },
  rules: [],
  common: [], // {name, contentType, bytes}
  perFiles: new Map(), // lowercase name -> File
  previewIdx: 0,
  log: [],
  run: null, // {paused, stop}
  lastFocus: "editor",
  savedRange: null,
  sourceMode: false,
};

// ---------- settings & persistence ----------
const cfg = () => ({ clientId: localStorage.getItem(LS + "clientId") || __DEFAULT_CLIENT_ID__, tenant: localStorage.getItem(LS + "tenant") || "common" });

const OPTION_IDS = ["optFormat", "optImportance", "optReadReceipt", "optDelivery", "optCc", "optBcc", "optReplyTo", "optFrom", "optMode", "optSaveSent", "optDelay", "optSchedule", "optStart", "optMissing"];

function getOptions() {
  const o = {};
  for (const id of OPTION_IDS) {
    const el = $(id);
    o[id] = el.type === "checkbox" ? el.checked : el.value;
  }
  return o;
}
function setOptions(o) {
  for (const id of OPTION_IDS) {
    if (!(id in (o || {}))) continue;
    const el = $(id);
    if (el.type === "checkbox") el.checked = !!o[id];
    else el.value = o[id];
  }
  $("scheduleRow").classList.toggle("hidden", !$("optSchedule").checked);
}

function templateHtml() {
  return state.sourceMode ? $("source").value : $("editor").innerHTML;
}
function setTemplateHtml(html) {
  $("editor").innerHTML = html;
  $("source").value = html;
}

function autosave() {
  localStorage.setItem(LS + "draft", JSON.stringify({ subject: $("subject").value, html: templateHtml(), options: getOptions(), map: state.map, rules: state.rules }));
}
function restore() {
  try {
    const d = JSON.parse(localStorage.getItem(LS + "draft") || "null");
    if (!d) return;
    $("subject").value = d.subject || "";
    setTemplateHtml(d.html || "");
    setOptions(d.options);
    if (d.map) state.map = { ...state.map, ...d.map };
    if (d.rules) state.rules = d.rules;
  } catch {}
}

// ---------- UI helpers ----------
function toast(msg, err = false) {
  const t = $("toast");
  t.textContent = msg;
  t.className = "toast" + (err ? " err" : "");
  clearTimeout(toast.h);
  toast.h = setTimeout(() => t.classList.add("hidden"), err ? 7000 : 3500);
}
function showTab(name) {
  document.querySelectorAll(".tab").forEach((s) => s.classList.toggle("active", s.id === "tab-" + name));
  document.querySelectorAll(".tabs button").forEach((b) => b.classList.toggle("active", b.dataset.tab === name));
  if (name === "send") renderPreview();
  if (name === "log") renderLog();
}
function el(tag, props = {}, ...kids) {
  const e = document.createElement(tag);
  Object.assign(e, props);
  for (const k of kids) e.append(k);
  return e;
}
const kb = (n) => (n < 1024 * 1024 ? Math.max(1, Math.round(n / 1024)) + " KB" : (n / 1024 / 1024).toFixed(1) + " MB");
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// ---------- recipients ----------
function guessColumn(cols, patterns) {
  for (const p of patterns) {
    const c = cols.find((c) => p.test(c));
    if (c) return c;
  }
  return "";
}

function loadSheets(sheets) {
  state.sheets = sheets.filter((s) => s.columns.length);
  if (!state.sheets.length) return toast("Die Datei enthält keine Daten.", true);
  const sel = $("selSheet");
  sel.innerHTML = "";
  state.sheets.forEach((s, i) => sel.append(el("option", { value: i, textContent: `${s.name} (${s.rows.length})` })));
  $("sheetPicker").classList.toggle("hidden", state.sheets.length < 2);
  useSheet(0);
}

function useSheet(i) {
  state.sheetIdx = i;
  const s = state.sheets[i];
  state.columns = s.columns;
  state.rows = s.rows.map((data) => ({ data, sel: true }));
  const cols = s.columns;
  const keep = (v) => (cols.includes(v) ? v : "");
  state.map = {
    to: keep(state.map.to) || guessColumn(cols, [/^e-?mail(adresse)?$/i, /mail/i]),
    name: keep(state.map.name) || guessColumn(cols, [/^(anzeige)?name$/i, /^voller name$/i]),
    cc: keep(state.map.cc) || guessColumn(cols, [/^cc$/i]),
    bcc: keep(state.map.bcc) || guessColumn(cols, [/^bcc$/i]),
    att: keep(state.map.att) || guessColumn(cols, [/^anh(a|ä)ng/i, /^datei/i, /attach/i]),
  };
  state.rules = state.rules.filter((r) => cols.includes(r.col));
  state.previewIdx = 0;
  $("listInfo").textContent = `${s.rows.length} Zeilen, ${cols.length} Spalten geladen.`;
  ["mappingCard", "filterCard", "tableCard"].forEach((id) => ($(id).hidden = false));
  renderMapping();
  renderRules();
  renderTable();
  renderChips();
  autosave();
}

function renderMapping() {
  const fill = (id, key, optional) => {
    const sel = $(id);
    sel.innerHTML = "";
    if (optional) sel.append(el("option", { value: "", textContent: "– keine –" }));
    state.columns.forEach((c) => sel.append(el("option", { value: c, textContent: c })));
    sel.value = state.map[key] || "";
    sel.onchange = () => { state.map[key] = sel.value; renderTable(); autosave(); };
  };
  fill("mapTo", "to", false);
  fill("mapName", "name", true);
  fill("mapCc", "cc", true);
  fill("mapBcc", "bcc", true);
  fill("mapAtt", "att", true);
  if (!state.map.to) state.map.to = $("mapTo").value;
}

function renderRules() {
  const box = $("filterRules");
  box.innerHTML = "";
  state.rules.forEach((r, i) => {
    const col = el("select");
    state.columns.forEach((c) => col.append(el("option", { value: c, textContent: c })));
    col.value = r.col;
    const op = el("select");
    OPS.forEach(([v, t]) => op.append(el("option", { value: v, textContent: t })));
    op.value = r.op;
    const val = el("input", { type: "text", value: r.value || "" });
    val.disabled = r.op === "empty" || r.op === "filled";
    const del = el("button", { className: "btn ghost small", textContent: "✕", title: "Entfernen" });
    col.onchange = () => { r.col = col.value; changed(); };
    op.onchange = () => { r.op = op.value; val.disabled = r.op === "empty" || r.op === "filled"; changed(); };
    val.oninput = () => { r.value = val.value; changed(false); };
    del.onclick = () => { state.rules.splice(i, 1); renderRules(); changed(); };
    box.append(el("div", { className: "rule" }, col, op, val, del));
  });
  function changed() { renderTable(); autosave(); }
}

function addressesOf(row, col) {
  return col ? splitList(formatValue(row[col])) : [];
}

// Recipients that will actually get a mail
function activeRecipients() {
  const seen = new Set();
  const out = [];
  state.rows.forEach((r, idx) => {
    r.filtered = !state.rules.every((rule) => matchRule(r.data, rule, formatValue));
    r.dupe = false;
    if (!r.sel || r.filtered) return;
    const to = addressesOf(r.data, state.map.to);
    const key = to.join(";").toLowerCase();
    if ($("chkDedupe").checked && key && seen.has(key)) { r.dupe = true; return; }
    seen.add(key);
    out.push({ row: r.data, idx, to });
  });
  return out;
}

function renderTable() {
  const active = activeRecipients();
  const t = $("recTable");
  t.innerHTML = "";
  const head = el("tr", {}, el("th", { textContent: "" }), el("th", { textContent: "#" }));
  state.columns.forEach((c) => head.append(el("th", { textContent: c })));
  t.append(el("thead", {}, head));
  const body = el("tbody");
  const MAX = 500;
  state.rows.slice(0, MAX).forEach((r, i) => {
    const cb = el("input", { type: "checkbox", checked: r.sel });
    cb.onchange = () => { r.sel = cb.checked; renderTable(); };
    const tr = el("tr", {}, el("td", {}, cb), el("td", { textContent: i + 1 }));
    const to = addressesOf(r.data, state.map.to);
    if (!r.sel || r.filtered || r.dupe) tr.className = "off";
    else if (!to.length || !to.every(isEmail)) tr.className = "bad";
    if (r.filtered) tr.title = "Durch Filter ausgeschlossen";
    if (r.dupe) tr.title = "Doppelte Adresse";
    state.columns.forEach((c) => tr.append(el("td", { textContent: formatValue(r.data[c]), className: c === state.map.to ? "addr" : "" })));
    body.append(tr);
  });
  t.append(body);
  $("selCount").textContent = `${active.length} von ${state.rows.length} Empfängern ausgewählt` + (state.rows.length > MAX ? ` (Tabelle zeigt die ersten ${MAX})` : "");
}

function renderChips() {
  const box = $("fieldChips");
  box.innerHTML = "";
  if (!state.columns.length) return box.append(el("span", { className: "hint", textContent: "Erst eine Empfängerliste laden." }));
  [...state.columns, "Datum", "Nr"].forEach((c) => {
    const b = el("button", { className: "chip", textContent: c, type: "button" });
    b.onmousedown = (e) => e.preventDefault(); // keep editor selection
    b.onclick = () => insertField(c);
    box.append(b);
  });
}

function insertField(name) {
  const token = `{{${name}}}`;
  if (state.lastFocus === "subject") {
    const s = $("subject");
    const a = s.selectionStart ?? s.value.length, b = s.selectionEnd ?? a;
    s.value = s.value.slice(0, a) + token + s.value.slice(b);
    s.focus();
    s.setSelectionRange(a + token.length, a + token.length);
  } else if (state.sourceMode) {
    const s = $("source");
    const a = s.selectionStart, b = s.selectionEnd;
    s.value = s.value.slice(0, a) + token + s.value.slice(b);
  } else {
    const ed = $("editor");
    ed.focus();
    const sel = window.getSelection();
    if (state.savedRange && ed.contains(state.savedRange.startContainer)) {
      sel.removeAllRanges();
      sel.addRange(state.savedRange);
    }
    if (!sel.rangeCount || !ed.contains(sel.anchorNode)) {
      ed.append(token);
    } else {
      const range = sel.getRangeAt(0);
      range.deleteContents();
      const node = document.createTextNode(token);
      range.insertNode(node);
      range.setStartAfter(node);
      range.collapse(true);
      sel.removeAllRanges();
      sel.addRange(range);
    }
  }
  autosave();
}

// ---------- attachments ----------
async function fileToAtt(file, name = file.name) {
  return { name, contentType: file.type || "application/octet-stream", bytes: new Uint8Array(await file.arrayBuffer()) };
}

function renderCommon() {
  const ul = $("commonList");
  ul.innerHTML = "";
  state.common.forEach((a, i) => {
    const del = el("button", { textContent: "✕", title: "Entfernen" });
    del.onclick = () => { state.common.splice(i, 1); renderCommon(); };
    ul.append(el("li", {}, el("span", { textContent: `${a.name} (${kb(a.bytes?.length || 0)})` }), del));
  });
}

function addPerFiles(files) {
  for (const f of files) state.perFiles.set(fkey(f.name), f);
  $("perInfo").textContent = `${state.perFiles.size} Dateien bereit.`;
}

function attachmentNames(row, idx) {
  if (!state.map.att) return [];
  const { out } = render(formatValue(row[state.map.att]), row, idx);
  return out.split(/[;\n]/).map((s) => s.trim().split(/[\\/]/).pop()).filter(Boolean);
}

// ---------- building a message ----------
function htmlToText(html) {
  const d = document.createElement("div");
  d.innerHTML = html.replace(/<br\s*\/?>/gi, "\n").replace(/<\/(p|div|li|h\d)>/gi, "$&\n");
  return d.textContent.replace(/\n{3,}/g, "\n\n").trim();
}

// Pasted or imported images (data: URLs) become inline attachments referenced via cid:
function extractInlineImages(html) {
  const images = [];
  const out = html.replace(/src=(["'])data:(image\/[a-z+.-]+);base64,([^"']+)\1/gi, (all, q, type, b64) => {
    const n = images.length + 1;
    const ext = type.split("/")[1].replace("jpeg", "jpg").replace("+xml", "");
    const cid = `bild${n}@serienpost`;
    images.push({ name: `bild${n}.${ext}`, contentType: type, base64: b64.replace(/\s/g, ""), isInline: true, contentId: cid });
    return `src=${q}cid:${cid}${q}`;
  });
  return { html: out, images };
}

function prepareTemplate() {
  const o = getOptions();
  const html = o.optFormat === "html";
  const raw = templateHtml();
  if (!html) return { html, body: htmlToText(raw), images: [] };
  const { html: body, images } = extractInlineImages(raw);
  return { html, body, images };
}

function buildMessage(rec, tpl, o) {
  const { row, idx } = rec;
  const subject = render($("subject").value, row, idx);
  const body = render(tpl.body, row, idx, { html: tpl.html });
  const unresolved = new Set([...subject.unresolved, ...body.unresolved]);
  const nameCol = state.map.name;
  const displayName = nameCol ? formatValue(row[nameCol]).trim() : "";
  const to = rec.to.map((a, i) => (i === 0 && displayName ? { address: a, name: displayName } : { address: a }));
  const cc = [...addressesOf(row, state.map.cc), ...splitList(o.optCc)];
  const bcc = [...addressesOf(row, state.map.bcc), ...splitList(o.optBcc)];
  const names = attachmentNames(row, idx);
  const missing = names.filter((n) => !state.perFiles.has(fkey(n)));
  const bodyHtml = tpl.html ? `<html><head><meta charset="utf-8"></head><body>${body.out}</body></html>` : body.out;
  return {
    subject: subject.out,
    body: bodyHtml,
    previewBody: body.out,
    html: tpl.html,
    to, cc, bcc,
    replyTo: splitList(o.optReplyTo),
    from: o.optFrom.trim(),
    importance: o.optImportance,
    readReceipt: o.optReadReceipt,
    deliveryReceipt: o.optDelivery,
    attachmentNames: names,
    missing,
    unresolved,
  };
}

async function withAttachments(msg, tpl) {
  const files = msg.attachmentNames.filter((n) => state.perFiles.has(fkey(n)));
  const per = await Promise.all(files.map((n) => { const f = state.perFiles.get(fkey(n)); return fileToAtt(f, n); }));
  msg.attachments = [...tpl.images, ...state.common, ...per];
  return msg;
}

// ---------- preview & checks ----------
function renderPreview() {
  const list = activeRecipients();
  const meta = $("previewMeta");
  const body = $("previewBody");
  const attUl = $("previewAtt");
  meta.innerHTML = ""; attUl.innerHTML = "";
  if (!list.length) {
    $("previewPos").textContent = "–";
    body.textContent = "Keine Empfänger ausgewählt.";
    return;
  }
  state.previewIdx = Math.min(Math.max(state.previewIdx, 0), list.length - 1);
  $("previewPos").textContent = `${state.previewIdx + 1} / ${list.length}`;
  const o = getOptions();
  const tpl = prepareTemplate();
  const m = buildMessage(list[state.previewIdx], { ...tpl, body: tpl.html ? templateHtml() : tpl.body }, o);
  const fmt = (arr) => arr.map((a) => (typeof a === "string" ? a : a.name ? `${a.name} <${a.address}>` : a.address)).join("; ");
  const add = (k, v, cls) => { if (v) meta.append(el("dt", { textContent: k }), el("dd", { textContent: v, className: cls || "" })); };
  add("An", fmt(m.to));
  add("CC", fmt(m.cc));
  add("BCC", fmt(m.bcc));
  add("Betreff", m.subject);
  if (m.unresolved.size) add("Unbekannt", [...m.unresolved].join(", "), "unresolved");
  body.className = "preview" + (m.html ? "" : " text");
  if (m.html) body.innerHTML = sanitizePreview(m.previewBody);
  else body.textContent = m.previewBody;
  [...state.common.map((a) => a.name), ...m.attachmentNames].forEach((n) => {
    const miss = m.missing.includes(n);
    attUl.append(el("li", { className: miss ? "missing" : "", textContent: "📎 " + n + (miss ? " (fehlt)" : "") }));
  });
}

// Preview renders user content inside the pane: strip scripts and event handlers.
function sanitizePreview(html) {
  const doc = new DOMParser().parseFromString(html, "text/html");
  doc.querySelectorAll("script,iframe,object,embed,link,meta,style[data-x]").forEach((n) => n.remove());
  doc.querySelectorAll("*").forEach((n) => {
    for (const a of [...n.attributes]) {
      if (/^on/i.test(a.name) || (/^(href|src)$/i.test(a.name) && /^\s*javascript:/i.test(a.value))) n.removeAttribute(a.name);
    }
  });
  return doc.body.innerHTML;
}

function runChecks() {
  const o = getOptions();
  const list = activeRecipients();
  const issues = [];
  if (!cfg().clientId) issues.push(["err", "Anwendungs-ID fehlt (⚙ Einstellungen)."]);
  if (!list.length) issues.push(["err", "Keine Empfänger ausgewählt."]);
  if (!$("subject").value.trim()) issues.push(["warn", "Der Betreff ist leer."]);
  const tpl = prepareTemplate();
  let badAddr = 0, missing = 0, unresolved = new Set();
  for (const rec of list) {
    if (!rec.to.length || !rec.to.every(isEmail)) badAddr++;
    const m = buildMessage(rec, tpl, o);
    if (m.missing.length) missing++;
    m.unresolved.forEach((u) => unresolved.add(u));
    [...m.cc, ...m.bcc].forEach((a) => { if (!isEmail(a)) badAddr++; });
  }
  if (badAddr) issues.push(["err", `${badAddr} ungültige oder fehlende E-Mail-Adressen.`]);
  if (missing) issues.push([o.optMissing === "skip" ? "warn" : "warn", `${missing} Empfänger mit fehlenden Anhängen (${o.optMissing === "skip" ? "werden übersprungen" : "gehen ohne diese Datei raus"}).`]);
  if (unresolved.size) issues.push(["err", `Unbekannte Platzhalter: ${[...unresolved].join(", ")}`]);
  if (o.optSchedule) {
    const t = new Date(o.optStart);
    if (isNaN(t)) issues.push(["err", "Bitte einen Startzeitpunkt wählen."]);
    else if (t < new Date()) issues.push(["err", "Der Startzeitpunkt liegt in der Vergangenheit."]);
  }
  const size = state.common.reduce((s, a) => s + a.bytes.length, 0) + tpl.images.reduce((s, a) => s + a.base64.length * 0.75, 0);
  if (size > 20 * 1024 * 1024) issues.push(["warn", `Gemeinsame Anhänge sind ${kb(size)} groß. Viele Server nehmen höchstens 20–25 MB an.`]);
  if (!o.optSchedule && Number(o.optDelay) < 2 && list.length > 30) issues.push(["warn", "Exchange Online erlaubt etwa 30 Mails pro Minute. Eine Pause von mindestens 2 Sekunden ist sicherer."]);
  if (list.length > 10000) issues.push(["warn", "Exchange Online erlaubt höchstens 10.000 Empfänger pro Tag."]);
  if (!issues.some(([k]) => k === "err")) issues.push(["ok", `Bereit: ${list.length} Nachrichten.`]);
  const ul = el("ul", { className: "issues" });
  issues.forEach(([k, t]) => ul.append(el("li", { className: k, textContent: t })));
  $("checkResult").innerHTML = "";
  $("checkResult").append(ul);
  return !issues.some(([k]) => k === "err");
}

// ---------- sending ----------
async function login() {
  try {
    const u = await me(cfg());
    $("account").textContent = u.displayName + " · " + (u.mail || u.userPrincipalName);
    return u;
  } catch (e) {
    toast(e.message, true);
    throw e;
  }
}

async function sendTest() {
  const list = activeRecipients();
  if (!list.length) return toast("Keine Empfänger ausgewählt.", true);
  const self = Office.context.mailbox.userProfile.emailAddress;
  const o = getOptions();
  const tpl = prepareTemplate();
  const msg = buildMessage(list[state.previewIdx] || list[0], tpl, o);
  msg.subject = "[Test] " + msg.subject;
  msg.to = [{ address: self }]; msg.cc = []; msg.bcc = [];
  try {
    $("btnTest").disabled = true;
    await withAttachments(msg, tpl);
    await sendMessage(cfg(), msg, { mode: "send", saveToSent: false });
    toast(`Testmail an ${self} gesendet.`);
  } catch (e) {
    toast("Testmail fehlgeschlagen: " + e.message, true);
  } finally {
    $("btnTest").disabled = false;
  }
}

async function startRun(onlyIdx) {
  if (state.run) return;
  if (!runChecks()) return toast("Bitte zuerst die rot markierten Punkte beheben.", true);
  let list = activeRecipients();
  if (onlyIdx) list = list.filter((r) => onlyIdx.has(r.idx));
  const o = getOptions();
  const verb = o.optMode === "draft" ? "als Entwürfe speichern" : o.optSchedule ? "planen" : "senden";
  if (!confirm(`${list.length} Nachrichten jetzt ${verb}?`)) return;
  try { await login(); } catch { return; }

  const tpl = prepareTemplate();
  const delay = Math.max(0, Number(o.optDelay) || 0);
  const start = o.optSchedule ? new Date(o.optStart) : null;
  const run = (state.run = { paused: false, stop: false });
  if (!onlyIdx) state.log = [];
  $("progressBox").classList.remove("hidden");
  $("btnSend").disabled = true;
  const prog = $("progress");
  prog.max = list.length; prog.value = 0;
  let ok = 0, fail = 0, skip = 0;

  for (let i = 0; i < list.length; i++) {
    while (run.paused && !run.stop) await sleep(300);
    if (run.stop) break;
    const rec = list[i];
    const msg = buildMessage(rec, tpl, o);
    const entry = { idx: rec.idx, nr: rec.idx + 1, to: rec.to.join("; "), subject: msg.subject, time: new Date(), status: "", info: "" };
    state.log = state.log.filter((l) => l.idx !== rec.idx);
    state.log.push(entry);
    if (msg.missing.length && o.optMissing === "skip") {
      entry.status = "übersprungen"; entry.info = "Fehlt: " + msg.missing.join(", "); skip++;
    } else {
      try {
        msg.deferUntil = start ? new Date(start.getTime() + i * delay * 1000) : null;
        await withAttachments(msg, tpl);
        const r = await sendMessage(cfg(), msg, { mode: o.optMode, saveToSent: o.optSaveSent });
        entry.status = { sent: "gesendet", scheduled: "geplant", draft: "Entwurf" }[r.status];
        if (r.status === "scheduled") entry.info = msg.deferUntil.toLocaleString("de-DE");
        if (msg.missing.length) entry.info = "Ohne: " + msg.missing.join(", ");
        ok++;
      } catch (e) {
        entry.status = "Fehler"; entry.info = e.message; fail++;
      }
      entry.time = new Date();
    }
    prog.value = i + 1;
    $("progressText").textContent = `${i + 1} / ${list.length} · ${ok} ok · ${fail} Fehler · ${skip} übersprungen`;
    if (!start && delay && i < list.length - 1 && o.optMode === "send") {
      for (let w = 0; w < delay * 10 && !run.stop; w++) await sleep(100);
    }
  }
  state.run = null;
  $("btnSend").disabled = false;
  $("btnPause").textContent = "Pause";
  localStorage.setItem(LS + "lastLog", JSON.stringify(state.log));
  toast(`Fertig: ${ok} ok, ${fail} Fehler, ${skip} übersprungen.`, fail > 0);
  showTab("log");
}

function renderLog() {
  const t = $("logTable");
  t.innerHTML = "";
  if (!state.log.length) { $("logSummary").textContent = "Noch kein Versand"; return; }
  const counts = state.log.reduce((m, l) => ((m[l.status] = (m[l.status] || 0) + 1), m), {});
  $("logSummary").textContent = Object.entries(counts).map(([k, v]) => `${v} ${k}`).join(" · ");
  t.append(el("thead", {}, el("tr", {}, ...["#", "Status", "An", "Betreff", "Zeit", "Info"].map((h) => el("th", { textContent: h })))));
  const body = el("tbody");
  const cls = (s) => (s === "Fehler" ? "st-err" : s === "übersprungen" ? "st-skip" : "st-ok");
  [...state.log].sort((a, b) => a.nr - b.nr).forEach((l) => {
    body.append(el("tr", {},
      el("td", { textContent: l.nr }),
      el("td", { textContent: l.status, className: cls(l.status) }),
      el("td", { textContent: l.to }),
      el("td", { textContent: l.subject }),
      el("td", { textContent: new Date(l.time).toLocaleTimeString("de-DE") }),
      el("td", { textContent: l.info, title: l.info })));
  });
  t.append(body);
}

function download(name, text, type) {
  const a = el("a", { href: URL.createObjectURL(new Blob([text], { type })), download: name });
  document.body.append(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}

function exportLog() {
  const q = (s) => `"${String(s ?? "").replace(/"/g, '""')}"`;
  const lines = [["Nr", "Status", "An", "Betreff", "Zeit", "Info"].join(";")];
  state.log.forEach((l) => lines.push([l.nr, l.status, l.to, l.subject, new Date(l.time).toLocaleString("de-DE"), l.info].map(q).join(";")));
  download("serienpost-protokoll.csv", "﻿" + lines.join("\r\n"), "text/csv");
}

// ---------- template from Outlook item ----------
function asyncCall(fn, ...args) {
  return new Promise((res, rej) => fn(...args, (r) => (r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(new Error(r.error?.message || "Fehler")))));
}

async function importFromItem() {
  const item = Office.context.mailbox.item;
  if (!item) return toast("Keine Mail geöffnet.", true);
  try {
    const subject = typeof item.subject === "string" ? item.subject : await asyncCall(item.subject.getAsync.bind(item.subject));
    let html = await asyncCall(item.body.getAsync.bind(item.body), Office.CoercionType.Html);
    const doc = new DOMParser().parseFromString(html, "text/html");
    doc.querySelectorAll("script").forEach((n) => n.remove());
    html = doc.body.innerHTML;

    let imported = 0;
    if (Office.context.requirements.isSetSupported("Mailbox", "1.8")) {
      const atts = typeof item.getAttachmentsAsync === "function" ? await asyncCall(item.getAttachmentsAsync.bind(item)) : item.attachments || [];
      const files = atts.filter((a) => a.attachmentType === "file" || a.attachmentType === Office.MailboxEnums?.AttachmentType?.File);
      const inline = [];
      for (const a of files) {
        const c = await asyncCall(item.getAttachmentContentAsync.bind(item), a.id);
        if (c.format !== "base64") continue;
        if (a.isInline) inline.push({ a, b64: c.content });
        else {
          state.common.push({ name: a.name, contentType: a.contentType, bytes: Uint8Array.from(atob(c.content), (ch) => ch.charCodeAt(0)) });
          imported++;
        }
      }
      // Replace cid: references with data URLs so the editor shows them; they become inline attachments again on send
      const cids = [...html.matchAll(/src=["']cid:([^"']+)["']/gi)].map((m) => m[1]);
      cids.forEach((cid, i) => {
        const hit = inline.find(({ a }) => a.contentId && a.contentId.replace(/[<>]/g, "") === cid)
          || inline.find(({ a }) => cid.toLowerCase().startsWith(a.name.toLowerCase()))
          || inline[i];
        if (hit) html = html.split(`cid:${cid}`).join(`data:${hit.a.contentType || "image/png"};base64,${hit.b64}`);
      });
    }
    $("subject").value = subject || "";
    setTemplateHtml(html);
    renderCommon();
    autosave();
    toast("Vorlage übernommen" + (imported ? `, ${imported} Anhänge als „Anhänge für alle“.` : "."));
  } catch (e) {
    toast("Übernehmen fehlgeschlagen: " + e.message, true);
  }
}

// ---------- wiring ----------
function wire() {
  document.querySelectorAll(".tabs button").forEach((b) => (b.onclick = () => showTab(b.dataset.tab)));
  $("btnSettings").onclick = () => showTab("settings");

  $("fileList").onchange = async (e) => {
    const f = e.target.files[0];
    if (!f) return;
    try { loadSheets(await readListFile(f)); } catch (err) { toast(err.message, true); }
    e.target.value = "";
  };
  $("selSheet").onchange = (e) => useSheet(Number(e.target.value));
  $("btnPaste").onclick = () => { $("pasteArea").classList.toggle("hidden"); $("btnPasteApply").classList.toggle("hidden"); };
  $("btnPasteApply").onclick = () => {
    const s = parseCsvText($("pasteArea").value);
    loadSheets([{ name: "Eingefügt", ...s }]);
  };
  $("btnContacts").onclick = async () => {
    try {
      $("btnContacts").disabled = true;
      await login();
      loadSheets(await contactsToList(await listContacts(cfg())));
    } catch (e) { toast("Kontakte laden fehlgeschlagen: " + e.message, true); }
    finally { $("btnContacts").disabled = false; }
  };
  $("btnAddRule").onclick = () => { state.rules.push({ col: state.columns[0], op: "contains", value: "" }); renderRules(); renderTable(); };
  $("chkDedupe").onchange = renderTable;
  $("btnSelAll").onclick = () => { state.rows.forEach((r) => (r.sel = true)); renderTable(); };
  $("btnSelNone").onclick = () => { state.rows.forEach((r) => (r.sel = false)); renderTable(); };

  // editor
  const ed = $("editor");
  $("subject").onfocus = () => (state.lastFocus = "subject");
  ed.onfocus = () => (state.lastFocus = "editor");
  $("source").onfocus = () => (state.lastFocus = "editor");
  const saveRange = () => { const s = window.getSelection(); if (s.rangeCount && ed.contains(s.anchorNode)) state.savedRange = s.getRangeAt(0).cloneRange(); };
  ed.onkeyup = ed.onmouseup = saveRange;
  ed.oninput = $("subject").oninput = $("source").oninput = autosave;
  ed.addEventListener("paste", (e) => {
    const file = [...(e.clipboardData?.files || [])].find((f) => f.type.startsWith("image/"));
    if (!file) return;
    e.preventDefault();
    const r = new FileReader();
    r.onload = () => document.execCommand("insertImage", false, r.result);
    r.readAsDataURL(file);
  });
  document.querySelectorAll("#toolbar button[data-cmd]").forEach((b) => {
    b.onmousedown = (e) => e.preventDefault();
    b.onclick = () => {
      if (state.sourceMode) return;
      if (b.dataset.cmd === "createLink") {
        const url = prompt("Link-Adresse:", "https://");
        if (url) document.execCommand("createLink", false, url);
      } else document.execCommand(b.dataset.cmd);
      autosave();
    };
  });
  $("btnSource").onclick = () => {
    if (state.sourceMode) $("editor").innerHTML = $("source").value;
    else $("source").value = $("editor").innerHTML;
    state.sourceMode = !state.sourceMode;
    $("editor").classList.toggle("hidden", state.sourceMode);
    $("source").classList.toggle("hidden", !state.sourceMode);
  };
  $("btnFromItem").onclick = importFromItem;

  $("fileCommon").onchange = async (e) => {
    for (const f of e.target.files) state.common.push(await fileToAtt(f));
    renderCommon();
    e.target.value = "";
  };
  $("filePer").onchange = (e) => addPerFiles(e.target.files);
  $("folderPer").onchange = (e) => addPerFiles(e.target.files);

  $("btnSaveProject").onclick = () => {
    const data = { app: "serienpost", version: 1, subject: $("subject").value, html: templateHtml(), options: getOptions(), map: state.map, rules: state.rules };
    download("serienpost-projekt.json", JSON.stringify(data, null, 2), "application/json");
  };
  $("fileProject").onchange = async (e) => {
    try {
      const d = JSON.parse(await e.target.files[0].text());
      if (d.app !== "serienpost") throw new Error("Keine Serienpost-Projektdatei.");
      $("subject").value = d.subject || "";
      setTemplateHtml(d.html || "");
      setOptions(d.options);
      state.map = { ...state.map, ...d.map };
      state.rules = d.rules || [];
      if (state.columns.length) { renderMapping(); renderRules(); renderTable(); }
      autosave();
      toast("Projekt geladen.");
    } catch (err) { toast(err.message, true); }
    e.target.value = "";
  };

  OPTION_IDS.forEach((id) => ($(id).onchange = () => { $("scheduleRow").classList.toggle("hidden", !$("optSchedule").checked); autosave(); }));

  $("btnPrev").onclick = () => { state.previewIdx--; renderPreview(); };
  $("btnNext").onclick = () => { state.previewIdx++; renderPreview(); };
  $("btnCheck").onclick = runChecks;
  $("btnTest").onclick = sendTest;
  $("btnSend").onclick = () => startRun();
  $("btnPause").onclick = () => { if (!state.run) return; state.run.paused = !state.run.paused; $("btnPause").textContent = state.run.paused ? "Weiter" : "Pause"; };
  $("btnStop").onclick = () => { if (state.run && confirm("Versand abbrechen? Bereits gesendete Mails bleiben gesendet.")) state.run.stop = true; };
  $("btnRetry").onclick = () => {
    const failed = new Set(state.log.filter((l) => l.status === "Fehler").map((l) => l.idx));
    if (!failed.size) return toast("Keine fehlgeschlagenen Nachrichten.");
    showTab("send");
    startRun(failed);
  };
  $("btnExportLog").onclick = exportLog;

  $("setClientId").value = cfg().clientId;
  $("setTenant").value = cfg().tenant === "common" ? "" : cfg().tenant;
  $("btnSaveSettings").onclick = () => {
    localStorage.setItem(LS + "clientId", $("setClientId").value.trim());
    localStorage.setItem(LS + "tenant", $("setTenant").value.trim() || "common");
    toast("Gespeichert.");
  };
  $("btnLogin").onclick = login;
}

Office.onReady(() => {
  wire();
  restore();
  try { state.log = JSON.parse(localStorage.getItem(LS + "lastLog") || "[]"); } catch {}
  if (!$("optStart").value) {
    const d = new Date(Date.now() + 60 * 60 * 1000);
    d.setMinutes(0, 0, 0);
    $("optStart").value = new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 16);
  }
  if (!naaSupported()) toast("Hinweis: Diese Outlook-Version unterstützt die Add-in-Anmeldung nicht. Bitte Outlook aktualisieren.", true);
  if (!cfg().clientId) showTab("settings");
});
