// Template engine for Serienpost.
// Syntax:
//   {{Spalte}}                     value of a column
//   {{Spalte|Ersatz}}              value, or "Ersatz" if empty
//   {{#wenn Spalte}}…{{/wenn}}     block only if column is not empty
//   {{#wenn Spalte = Wert}}…{{sonst}}…{{/wenn}}   comparison (= or !=), case-insensitive
//   {{Datum}} {{Nr}}               today's date / running number (unless a column has that name)

export function formatValue(v) {
  if (v === null || v === undefined) return "";
  if (v instanceof Date) {
    const hasTime = v.getUTCHours() || v.getUTCMinutes();
    // read-excel-file returns dates as UTC midnight
    return hasTime
      ? v.toLocaleString("de-DE", { timeZone: "UTC", dateStyle: "medium", timeStyle: "short" })
      : v.toLocaleDateString("de-DE", { timeZone: "UTC", day: "2-digit", month: "2-digit", year: "numeric" });
  }
  if (typeof v === "number") return v.toLocaleString("de-DE", { useGrouping: false, maximumFractionDigits: 10 });
  if (typeof v === "boolean") return v ? "ja" : "nein";
  return String(v);
}

const norm = (s) => String(s).trim().toLowerCase();

export function makeLookup(row, index) {
  const map = new Map();
  for (const [k, v] of Object.entries(row)) map.set(norm(k), v);
  return (name) => {
    const key = norm(name);
    if (map.has(key)) return { found: true, value: formatValue(map.get(key)) };
    if (key === "datum") return { found: true, value: new Date().toLocaleDateString("de-DE", { day: "2-digit", month: "2-digit", year: "numeric" }) };
    if (key === "nr") return { found: true, value: String(index + 1) };
    return { found: false, value: "" };
  };
}

// Parse into a tree of nodes: {t:"text",v} | {t:"field",name,def} | {t:"if",cond,yes,no}
export function parse(tpl) {
  const re = /\{\{\s*([^{}]*?)\s*\}\}/g;
  const root = { children: [] };
  const stack = [{ node: root, target: root.children }];
  let last = 0;
  let m;
  while ((m = re.exec(tpl))) {
    const top = stack[stack.length - 1];
    if (m.index > last) top.target.push({ t: "text", v: tpl.slice(last, m.index) });
    last = re.lastIndex;
    const inner = m[1];
    let mm;
    if ((mm = /^#\s*wenn\s+(.+)$/i.exec(inner))) {
      const node = { t: "if", cond: parseCond(mm[1]), yes: [], no: [], raw: m[0] };
      top.target.push(node);
      stack.push({ node, target: node.yes });
    } else if (/^sonst$/i.test(inner) && top.node.t === "if") {
      top.target = top.node.no;
    } else if (/^\/\s*wenn$/i.test(inner) && stack.length > 1) {
      stack.pop();
    } else if (inner === "") {
      top.target.push({ t: "text", v: m[0] });
    } else {
      const bar = inner.indexOf("|");
      const name = bar >= 0 ? inner.slice(0, bar).trim() : inner;
      const def = bar >= 0 ? inner.slice(bar + 1) : null;
      top.target.push({ t: "field", name, def, raw: m[0] });
    }
  }
  if (last < tpl.length) stack[stack.length - 1].target.push({ t: "text", v: tpl.slice(last) });
  return root.children;
}

function parseCond(s) {
  const m = /^(.+?)\s*(!=|=)\s*(.*)$/.exec(s);
  if (!m) return { name: s.trim(), op: "filled" };
  return { name: m[1].trim(), op: m[2], value: m[3].trim().replace(/^["']|["']$/g, "") };
}

function evalCond(cond, lookup, unresolved) {
  const r = lookup(cond.name);
  if (!r.found) unresolved.add(cond.name);
  const v = r.value.trim();
  if (cond.op === "filled") return v !== "";
  const eq = norm(v) === norm(cond.value);
  return cond.op === "=" ? eq : !eq;
}

function renderNodes(nodes, lookup, escape, unresolved) {
  let out = "";
  for (const n of nodes) {
    if (n.t === "text") out += n.v;
    else if (n.t === "field") {
      const r = lookup(n.name);
      if (!r.found) {
        unresolved.add(n.name);
        out += n.def !== null ? escape(n.def) : escape(n.raw);
      } else {
        out += escape(r.value.trim() === "" && n.def !== null ? n.def : r.value);
      }
    } else if (n.t === "if") {
      out += renderNodes(evalCond(n.cond, lookup, unresolved) ? n.yes : n.no, lookup, escape, unresolved);
    }
  }
  return out;
}

export const escapeHtml = (s) =>
  String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

// Rich-text editors sometimes put tags or entities inside {{…}}. Clean those up first.
export function cleanHtmlFields(html) {
  return html.replace(/\{\{([\s\S]*?)\}\}/g, (all, inner) => {
    const txt = inner
      .replace(/<[^>]*>/g, "")
      .replace(/&nbsp;/g, " ")
      .replace(/&amp;/g, "&")
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
      .replace(/&quot;/g, '"')
      .replace(/&#39;/g, "'");
    return "{{" + txt + "}}";
  });
}

export function render(tpl, row, index, { html = false } = {}) {
  const unresolved = new Set();
  const source = html ? cleanHtmlFields(tpl) : tpl;
  const out = renderNodes(parse(source), makeLookup(row, index), html ? escapeHtml : (s) => String(s), unresolved);
  return { out, unresolved };
}

// Column names used anywhere in a template (for checks)
export function fieldsUsed(tpl) {
  const names = new Set();
  const walk = (nodes) => {
    for (const n of nodes) {
      if (n.t === "field") names.add(n.name);
      if (n.t === "if") { names.add(n.cond.name); walk(n.yes); walk(n.no); }
    }
  };
  walk(parse(cleanHtmlFields(tpl)));
  return names;
}

export function splitList(s) {
  return String(s ?? "")
    .split(/[;,\n]/)
    .map((x) => x.trim())
    .filter(Boolean);
}

export const isEmail = (s) => /^[^\s@<>()",;]+@[^\s@<>()",;]+\.[^\s@<>()",;]{2,}$/.test(String(s).trim());
