import Papa from "papaparse";
import readXlsxFile from "read-excel-file/universal-single-thread";

function toObjects(matrix) {
  const rows = matrix.filter((r) => r && r.some((c) => c !== null && c !== undefined && String(c).trim() !== ""));
  if (!rows.length) return { columns: [], rows: [] };
  const seen = new Map();
  const columns = rows[0].map((h, i) => {
    let name = String(h ?? "").trim() || `Spalte ${i + 1}`;
    const n = seen.get(name) || 0;
    seen.set(name, n + 1);
    if (n) name = `${name} (${n + 1})`;
    return name;
  });
  const objects = rows.slice(1).map((r) => {
    const o = {};
    columns.forEach((c, i) => (o[c] = r[i] ?? ""));
    return o;
  });
  return { columns, rows: objects };
}

function decodeText(buf) {
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(buf).replace(/^﻿/, "");
  } catch {
    // Excel on German Windows saves CSV as Windows-1252
    return new TextDecoder("windows-1252").decode(buf);
  }
}

export function parseCsvText(text) {
  const res = Papa.parse(text.trim(), { delimiter: "", skipEmptyLines: "greedy" });
  return toObjects(res.data);
}

export async function readListFile(file) {
  const buf = await file.arrayBuffer();
  const name = file.name.toLowerCase();
  if (name.endsWith(".xlsx")) {
    const sheets = await readXlsxFile(buf);
    return sheets.map((s) => ({ name: s.sheet, ...toObjects(s.data) }));
  }
  if (name.endsWith(".xls")) throw new Error("Das alte .xls-Format wird nicht unterstützt. Bitte in Excel als .xlsx oder .csv speichern.");
  return [{ name: file.name, ...parseCsvText(decodeText(buf)) }];
}

// Outlook contacts via Microsoft Graph
export async function contactsToList(contacts) {
  const columns = ["Anrede", "Vorname", "Nachname", "Name", "E-Mail", "Firma", "Position", "Abteilung", "Telefon", "Mobil", "Ort", "Kategorien"];
  const rows = [];
  for (const c of contacts) {
    const mails = (c.emailAddresses || []).map((e) => e.address).filter(Boolean);
    if (!mails.length) continue;
    const addr = c.businessAddress?.city ? c.businessAddress : c.homeAddress || {};
    rows.push({
      Anrede: c.title || "",
      Vorname: c.givenName || "",
      Nachname: c.surname || "",
      Name: c.displayName || "",
      "E-Mail": mails[0],
      Firma: c.companyName || "",
      Position: c.jobTitle || "",
      Abteilung: c.department || "",
      Telefon: (c.businessPhones || [])[0] || (c.homePhones || [])[0] || "",
      Mobil: c.mobilePhone || "",
      Ort: addr.city || "",
      Kategorien: (c.categories || []).join("; "),
    });
  }
  return [{ name: "Outlook-Kontakte", columns, rows }];
}

export const OPS = [
  ["contains", "enthält"],
  ["eq", "ist gleich"],
  ["neq", "ist nicht"],
  ["starts", "beginnt mit"],
  ["empty", "ist leer"],
  ["filled", "ist nicht leer"],
  ["gt", "größer als"],
  ["lt", "kleiner als"],
];

function num(s) {
  const n = Number(String(s).replace(/\./g, "").replace(",", "."));
  return Number.isFinite(n) ? n : null;
}

export function matchRule(row, rule, fmt) {
  if (!rule.col) return true;
  const v = fmt(row[rule.col]).trim().toLowerCase();
  const w = String(rule.value ?? "").trim().toLowerCase();
  switch (rule.op) {
    case "contains": return v.includes(w);
    case "eq": return v === w;
    case "neq": return v !== w;
    case "starts": return v.startsWith(w);
    case "empty": return v === "";
    case "filled": return v !== "";
    case "gt": { const a = num(v), b = num(w); return a !== null && b !== null ? a > b : v > w; }
    case "lt": { const a = num(v), b = num(w); return a !== null && b !== null ? a < b : v < w; }
    default: return true;
  }
}
