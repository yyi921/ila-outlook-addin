/* iLA process engine.
   Pure logic: no Outlook, no page, no network. The task pane calls it today (Manual mode);
   a server can call the same file later (Automatic mode).

   A process ("recipe") is plain JSON:
     criteria  who/what the email must look like (sender, subject, body, attachments)
     inputs    what to read from the email (tables, text, file lists) or from control files
     fields    single values picked out of the email (by pattern, cell or formula)
     outputs   files to build (csv / xlsx / xls), one formula per column
     reply     text of the draft reply

   An email is { subject, from: {name, address}, received, bodyText,
                 attachments: [{ name, size, getBytes() }] }.                              */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.ILAEngine = factory();
})(typeof self !== "undefined" ? self : this, function () {
"use strict";

const SCHEMA = 1;
const WEIGHTS = { sender: 0.3, subject: 0.3, attachments: 0.25, body: 0.15 };
const MATCH_THRESHOLD = 0.5;   // at or above this a process is shown as a match

/* ---------- Small helpers ---------- */

const str = (v) => (v == null ? "" : String(v));
const low = (v) => str(v).toLowerCase();
const isBlank = (v) => v == null || str(v).trim() === "";
const extOf = (name) => { const m = /\.([^.\\/]+)$/.exec(str(name)); return m ? m[1].toLowerCase() : ""; };
const list = (v) => (Array.isArray(v) ? v : []);

function fail(msg) { const e = new Error(msg); e.ila = true; return e; }

function toNum(v, what) {
  if (typeof v === "number") return v;
  if (isBlank(v)) return 0;
  let s = str(v).trim(), neg = false;
  if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
  s = s.replace(/[$€£,\s]/g, "");
  if (/-$/.test(s)) { neg = !neg; s = s.slice(0, -1); }
  if (!/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(s)) throw fail(`"${str(v)}" is not a number${what ? " (" + what + ")" : ""}.`);
  const n = parseFloat(s);
  return neg ? -n : n;
}
function looksNumeric(v) {
  if (typeof v === "number") return true;
  if (isBlank(v)) return false;
  try { toNum(v); return true; } catch { return false; }
}
/* Numbers are written without floating-point noise (0.1 + 0.2 gives 0.3). */
function cleanNum(n) { return Math.round(n * 1e10) / 1e10; }
function cellText(v) { return typeof v === "number" ? String(cleanNum(v)) : str(v); }

/* ---------- Dates ---------- */

const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
const pad = (n, w) => String(n).padStart(w || 2, "0");

/* Returns { y, m, d } or null. Day comes before month unless order is "MDY". */
function parseDate(v, order) {
  if (v instanceof Date && !isNaN(v)) return { y: v.getFullYear(), m: v.getMonth() + 1, d: v.getDate() };
  if (typeof v === "number" && v > 20000 && v < 80000) {       // Excel day number
    const t = new Date(Math.round((v - 25569) * 86400000));
    return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate() };
  }
  const s = str(v).trim();
  let m;
  const ok = (y, mo, d) => (mo >= 1 && mo <= 12 && d >= 1 && d <= 31 ? { y: y < 100 ? 2000 + y : y, m: mo, d } : null);
  if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s))) return ok(+m[1], +m[2], +m[3]);
  if ((m = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4}|\d{2})\b/.exec(s)))
    return order === "MDY" ? ok(+m[3], +m[1], +m[2]) : ok(+m[3], +m[2], +m[1]);
  if ((m = /^(\d{4})(\d{2})(\d{2})$/.exec(s))) return ok(+m[1], +m[2], +m[3]);
  if ((m = /^(\d{2})(\d{2})(\d{2})$/.exec(s))) return ok(+m[1], +m[2], +m[3]);       // YYMMDD
  if ((m = /^(\d{1,2})(?:st|nd|rd|th)?[\s\-]+([A-Za-z]{3,})\.?,?[\s\-]+(\d{4}|\d{2})/.exec(s))) {
    const mo = MONTHS.indexOf(m[2].slice(0, 3).toLowerCase()) + 1;
    return mo ? ok(+m[3], mo, +m[1]) : null;
  }
  if ((m = /^([A-Za-z]{3,})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})/.exec(s))) {
    const mo = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase()) + 1;
    return mo ? ok(+m[3], mo, +m[2]) : null;
  }
  return null;
}
function formatDate(d, fmt) {
  const mon = MONTHS[d.m - 1];
  return str(fmt || "YYYY-MM-DD").replace(/YYYY|YY|MMM|MM|M|DD|D/g, (t) => ({
    YYYY: pad(d.y, 4), YY: pad(d.y % 100), MMM: mon[0].toUpperCase() + mon.slice(1),
    MM: pad(d.m), M: String(d.m), DD: pad(d.d), D: String(d.d),
  })[t]);
}
const isoDate = (d) => formatDate(d, "YYYY-MM-DD");

/* ---------- Formulas ----------
   [Column]            a column of the current row
   name                a field (or subject, sender, senderName, received, today)
   "text"  12.5        literals
   + - * /  &          arithmetic and joining text
   = <> < > <= >=      comparisons
   functions           see FUNCTIONS below                                                */

function tokenize(src) {
  const out = []; let i = 0; const s = str(src);
  while (i < s.length) {
    const c = s[i];
    if (/\s/.test(c)) { i++; continue; }
    if (c === '"' || c === "'") {
      let j = i + 1, v = "";
      while (j < s.length && s[j] !== c) { if (s[j] === "\\" && s[j + 1] === c) j++; v += s[j++]; }
      if (j >= s.length) throw fail(`Formula has an unclosed quote: ${s}`);
      out.push({ t: "str", v }); i = j + 1; continue;
    }
    if (c === "[") {
      const j = s.indexOf("]", i);
      if (j < 0) throw fail(`Formula has an unclosed [ : ${s}`);
      out.push({ t: "col", v: s.slice(i + 1, j).trim() }); i = j + 1; continue;
    }
    let m;
    if ((m = /^(\d+\.?\d*|\.\d+)/.exec(s.slice(i)))) { out.push({ t: "num", v: parseFloat(m[1]) }); i += m[1].length; continue; }
    if ((m = /^[A-Za-z_][A-Za-z0-9_]*/.exec(s.slice(i)))) { out.push({ t: "id", v: m[0] }); i += m[0].length; continue; }
    if ((m = /^(<=|>=|<>|!=|[-+*\/&=<>(),])/.exec(s.slice(i)))) { out.push({ t: "op", v: m[1] }); i += m[1].length; continue; }
    throw fail(`Formula has an unexpected "${c}": ${s}`);
  }
  return out;
}

function parseFormula(src) {
  const toks = tokenize(src); let p = 0;
  const peek = () => toks[p];
  const isOp = (v) => peek() && peek().t === "op" && peek().v === v;
  const take = (v) => { if (!isOp(v)) throw fail(`Formula expected "${v}": ${src}`); p++; };

  function primary() {
    const t = toks[p++];
    if (!t) throw fail(`Formula ends too early: ${src}`);
    if (t.t === "num" || t.t === "str") return { k: "lit", v: t.v };
    if (t.t === "col") return { k: "col", v: t.v };
    if (t.t === "id") {
      if (isOp("(")) {
        p++; const args = [];
        if (!isOp(")")) { do { args.push(compare()); } while (isOp(",") && ++p); }
        take(")");
        return { k: "call", v: t.v.toLowerCase(), args };
      }
      return { k: "ref", v: t.v };
    }
    if (t.t === "op" && t.v === "(") { const e = compare(); take(")"); return e; }
    if (t.t === "op" && t.v === "-") return { k: "neg", a: primary() };
    if (t.t === "op" && t.v === "+") return primary();
    throw fail(`Formula has a misplaced "${t.v}": ${src}`);
  }
  const binary = (next, ops) => () => {
    let left = next();
    while (peek() && peek().t === "op" && ops.includes(peek().v)) { const op = toks[p++].v; left = { k: "bin", op, a: left, b: next() }; }
    return left;
  };
  const mul = binary(primary, ["*", "/"]);
  const add = binary(mul, ["+", "-"]);
  const cat = binary(add, ["&"]);
  const compare = binary(cat, ["=", "<>", "!=", "<", ">", "<=", ">="]);

  const tree = compare();
  if (p < toks.length) throw fail(`Formula has something extra after "${toks[p - 1].v}": ${src}`);
  return tree;
}

function truthy(v) { return v === true || (typeof v === "number" ? v !== 0 : !isBlank(v) && low(v) !== "false"); }

function compareValues(a, b) {
  if (looksNumeric(a) && looksNumeric(b)) return toNum(a) - toNum(b);
  const x = low(a).trim(), y = low(b).trim();
  return x < y ? -1 : x > y ? 1 : 0;
}

function safeRegex(pattern, flags) {
  try { return new RegExp(pattern, flags); } catch (e) { throw fail(`Pattern "${pattern}" is not valid: ${e.message}`); }
}
function firstMatch(text, pattern) {
  const m = safeRegex(pattern, "im").exec(str(text));
  if (!m) return "";
  return str(m[1] !== undefined ? m[1] : m[0]).trim();
}

const FUNCTIONS = {
  num: (c, a) => toNum(a),
  text: (c, a) => cellText(a),
  round: (c, a, n) => { const f = Math.pow(10, n == null ? 2 : toNum(n)), x = cleanNum(toNum(a) * f); return (Math.sign(x) * Math.round(Math.abs(x))) / f; },
  fixed: (c, a, n) => cleanNum(toNum(a)).toFixed(n == null ? 2 : toNum(n)),
  abs: (c, a) => Math.abs(toNum(a)),
  upper: (c, a) => str(a).toUpperCase(),
  lower: (c, a) => low(a),
  trim: (c, a) => str(a).trim().replace(/\s+/g, " "),
  left: (c, a, n) => cellText(a).slice(0, toNum(n)),
  right: (c, a, n) => { const s = cellText(a), k = toNum(n); return k <= 0 ? "" : s.slice(-k); },
  mid: (c, a, start, n) => cellText(a).substr(toNum(start) - 1, toNum(n)),
  len: (c, a) => cellText(a).length,
  replace: (c, a, find, rep) => cellText(a).split(str(find)).join(str(rep)),
  contains: (c, a, b) => low(cellText(a)).includes(low(cellText(b))),
  match: (c, a, pattern) => firstMatch(cellText(a), str(pattern)),
  blank: (c, a) => isBlank(a),
  not: (c, a) => !truthy(a),
  and: (c, ...a) => a.every(truthy),
  or: (c, ...a) => a.some(truthy),
  date: (c, a, fmt, order) => {
    if (isBlank(a)) return "";
    const d = parseDate(a, str(order).toUpperCase());
    if (!d) throw fail(`"${cellText(a)}" is not a date iLA can read.`);
    return formatDate(d, fmt);
  },
  rownum: (c) => c.rownum || 0,
  sum: (c, table, col) => tableRows(c, table).reduce((t, r) => t + toNum(columnOf(r, str(col), str(table)), col), 0),
  count: (c, table) => tableRows(c, table).length,
  lookup: (c, table, keyCol, key, returnCol, fallback) => {
    const hit = tableRows(c, table).find((r) => compareValues(columnOf(r, str(keyCol), str(table)), key) === 0);
    if (hit) return columnOf(hit, str(returnCol), str(table));
    if (fallback !== undefined) return fallback;
    throw fail(`"${cellText(key)}" was not found in ${table} (column ${keyCol}).`);
  },
};

function tableRows(c, name) {
  const t = c.tables && c.tables[str(name)];
  if (!t) throw fail(`There is no table called "${name}".`);
  return t.rows;
}
/* Column names are matched without regard to case or surrounding spaces. */
function columnOf(row, name, where) {
  if (Object.prototype.hasOwnProperty.call(row, name)) return row[name];
  const want = low(name).trim().replace(/\s+/g, " ");
  for (const k of Object.keys(row)) if (low(k).trim().replace(/\s+/g, " ") === want) return row[k];
  throw fail(`Column "${name}" was not found${where ? " in " + where : ""}. Columns: ${Object.keys(row).join(", ") || "none"}.`);
}

function evalNode(n, c) {
  switch (n.k) {
    case "lit": return n.v;
    case "col":
      if (!c.row) throw fail(`[${n.v}] can only be used on a line that repeats for each row.`);
      return columnOf(c.row, n.v, c.rowTable);
    case "ref":
      if (c.fields && Object.prototype.hasOwnProperty.call(c.fields, n.v)) return c.fields[n.v];
      if (low(n.v) === "true") return true;
      if (low(n.v) === "false") return false;
      throw fail(`"${n.v}" is not a known field.`);
    case "neg": return -toNum(evalNode(n.a, c));
    case "call": {
      if (n.v === "if") {   // only the branch that is needed is worked out
        if (n.args.length < 2) throw fail("if() needs a test and a value.");
        return truthy(evalNode(n.args[0], c)) ? evalNode(n.args[1], c) : n.args[2] ? evalNode(n.args[2], c) : "";
      }
      const fn = FUNCTIONS[n.v];
      if (!fn) throw fail(`"${n.v}" is not a function iLA knows.`);
      return fn(c, ...n.args.map((a) => evalNode(a, c)));
    }
    case "bin": {
      const a = evalNode(n.a, c), b = evalNode(n.b, c);
      switch (n.op) {
        case "+": return cleanNum(toNum(a) + toNum(b));
        case "-": return cleanNum(toNum(a) - toNum(b));
        case "*": return cleanNum(toNum(a) * toNum(b));
        case "/": { const d = toNum(b); if (d === 0) throw fail("A formula divides by zero."); return cleanNum(toNum(a) / d); }
        case "&": return cellText(a) + cellText(b);
        case "=": return compareValues(a, b) === 0;
        case "<>": case "!=": return compareValues(a, b) !== 0;
        case "<": return compareValues(a, b) < 0;
        case ">": return compareValues(a, b) > 0;
        case "<=": return compareValues(a, b) <= 0;
        case ">=": return compareValues(a, b) >= 0;
      }
    }
  }
  throw fail("Formula could not be worked out.");
}

const formulaCache = new Map();
function compile(src) {
  if (!formulaCache.has(src)) formulaCache.set(src, parseFormula(src));
  return formulaCache.get(src);
}
function evaluate(src, ctx) { return evalNode(compile(src), ctx || {}); }

/* "Journal {date(received, "YYMMDD")}.csv": text with {formulas} in it. */
function fillTemplate(tpl, ctx) {
  return str(tpl).replace(/\{([^{}]+)\}/g, (m, f) => cellText(evaluate(f, ctx)));
}

/* ---------- CSV ---------- */

function parseCsv(text) {
  const rows = []; let row = [], cell = "", q = false;
  const s = str(text).replace(/^﻿/, "");
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (q) {
      if (c === '"') { if (s[i + 1] === '"') { cell += '"'; i++; } else q = false; }
      else cell += c;
    } else if (c === '"') q = true;
    else if (c === ",") { row.push(cell); cell = ""; }
    else if (c === "\n" || c === "\r") {
      if (c === "\r" && s[i + 1] === "\n") i++;
      row.push(cell); rows.push(row); row = []; cell = "";
    } else cell += c;
  }
  if (cell !== "" || row.length) { row.push(cell); rows.push(row); }
  return rows;
}
function csvCell(v) { const s = cellText(v); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }
function toCsv(rows) { return rows.map((r) => r.map(csvCell).join(",")).join("\r\n") + "\r\n"; }

function utf8(text) { return new TextEncoder().encode(text); }
function fromUtf8(bytes) { return new TextDecoder("utf-8").decode(bytes); }

/* ---------- Reading files ---------- */

function libs(ctx) {
  const g = typeof self !== "undefined" ? self : globalThis;
  return { XLSX: (ctx && ctx.XLSX) || g.XLSX, pdfjsLib: (ctx && ctx.pdfjsLib) || g.pdfjsLib, PDFLib: (ctx && ctx.PDFLib) || g.PDFLib };
}

/* Every sheet as a grid of plain values. Dates become "YYYY-MM-DD" text. */
function readWorkbook(bytes, name, ctx) {
  const ext = extOf(name);
  if (ext === "csv" || ext === "txt" || ext === "tsv") {
    const text = fromUtf8(bytes);
    const grid = ext === "tsv" ? text.split(/\r?\n/).map((l) => l.split("\t")) : parseCsv(text);
    return [{ name: "Sheet1", grid }];
  }
  const { XLSX } = libs(ctx);
  if (!XLSX) throw fail("The spreadsheet reader did not load.");
  let wb;
  try { wb = XLSX.read(bytes, { type: "array", cellNF: true, cellText: false }); }
  catch (e) { throw fail(`${name} could not be opened as a spreadsheet: ${e.message}`); }
  return wb.SheetNames.map((sn) => {
    const ws = wb.Sheets[sn], grid = [];
    if (!ws["!ref"]) return { name: sn, grid };
    const range = XLSX.utils.decode_range(ws["!ref"]);
    for (let r = 0; r <= range.e.r; r++) {
      const line = [];
      for (let c = 0; c <= range.e.c; c++) {
        const cell = ws[XLSX.utils.encode_cell({ r, c })];
        let v = "";
        if (cell && cell.v != null) {
          if (cell.t === "n" && cell.z && XLSX.SSF.is_date(cell.z)) {
            const d = XLSX.SSF.parse_date_code(cell.v);
            v = d ? isoDate({ y: d.y, m: d.m, d: d.d }) : cell.v;
          } else if (cell.t === "d" && cell.v instanceof Date) v = isoDate(parseDate(cell.v));
          else if (cell.t === "e") v = "";
          else v = typeof cell.v === "string" ? cell.v.trim() : cell.v;
        }
        line.push(v);
      }
      grid.push(line);
    }
    return { name: sn, grid };
  });
}

/* Grid to rows keyed by the header line. Fully blank rows are dropped. */
function gridToTable(grid, headerRow) {
  let h = (headerRow || 0) - 1;
  if (h < 0) h = grid.findIndex((r) => r.filter((v) => !isBlank(v)).length >= 2);   // first line with 2+ values
  if (h < 0) h = 0;
  const seen = {};
  const headers = list(grid[h]).map((v, i) => {
    let k = str(v).trim().replace(/\s+/g, " ") || "Column " + (i + 1);
    if (seen[k]) k = k + " " + ++seen[k]; else seen[k] = 1;
    return k;
  });
  const rows = [];
  for (let r = h + 1; r < grid.length; r++) {
    if (list(grid[r]).every(isBlank)) continue;
    const o = {};
    headers.forEach((k, i) => { o[k] = grid[r][i] == null ? "" : grid[r][i]; });
    rows.push(o);
  }
  return { headers, rows, grid };
}

/* Text of a PDF, one line of text per line on the page. Scans return "". */
async function readPdfText(bytes, ctx) {
  const { pdfjsLib } = libs(ctx);
  if (!pdfjsLib) throw fail("The PDF reader did not load.");
  let doc;
  try { doc = await pdfjsLib.getDocument({ data: new Uint8Array(bytes), useSystemFonts: true, isEvalSupported: false }).promise; }
  catch (e) { throw fail(`The PDF could not be opened: ${e.message}`); }
  const pages = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const content = await (await doc.getPage(p)).getTextContent();
    const items = content.items.filter((i) => i.str && i.str.trim())
      .map((i) => ({ s: i.str, x: i.transform[4], y: i.transform[5], w: i.width || 0 }));
    items.sort((a, b) => (Math.abs(a.y - b.y) > 3 ? b.y - a.y : a.x - b.x));
    const lines = []; let cur = null;
    for (const it of items) {
      if (!cur || Math.abs(cur.y - it.y) > 3) { cur = { y: it.y, parts: [], end: null }; lines.push(cur); }
      if (cur.end != null && it.x - cur.end > 1) cur.parts.push(it.x - cur.end > 12 ? "   " : " ");
      cur.parts.push(it.s); cur.end = it.x + it.w;
    }
    pages.push(lines.map((l) => l.parts.join("").replace(/\s+$/, "")).join("\n"));
  }
  const pageCount = doc.numPages;
  try { await doc.destroy(); } catch { /* nothing to release */ }
  return { text: pages.join("\n\n").trim(), pages: pageCount };
}

/* ---------- Matching an email to a process ---------- */

function attachmentFits(att, sel) {
  const ext = low(sel.ext).replace(/^\./, "");
  if (ext && extOf(att.name) !== ext) return false;
  return list(sel.nameKeywords).concat(sel.nameContains ? [sel.nameContains] : [])
    .every((k) => isBlank(k) || low(att.name).includes(low(k).trim()));
}

function senderFits(address, entry) {
  const a = low(address).trim(), e = low(entry).trim().replace(/^@/, "");
  if (!a || !e) return false;
  return e.includes("@") ? a === e : a.endsWith("@" + e) || a.endsWith("." + e);
}

function keywordPart(keywords, hay) {
  const ks = list(keywords).filter((k) => !isBlank(k));
  if (!ks.length) return null;
  const h = low(hay).replace(/\s+/g, " ");
  const hit = ks.filter((k) => h.includes(low(k).trim().replace(/\s+/g, " ")));
  return { score: hit.length / ks.length, hit, missed: ks.filter((k) => !hit.includes(k)) };
}

/* How closely an email fits a process: 0 to 1, with the detail behind it. */
function score(recipe, email) {
  const c = recipe.criteria || {}, parts = [];
  const atts = list(email.attachments);

  const senders = list(c.senders).filter((s) => !isBlank(s));
  if (senders.length) {
    const ok = senders.some((s) => senderFits(email.from && email.from.address, s));
    parts.push({ key: "sender", label: "Sender", score: ok ? 1 : 0, hit: ok ? [email.from.address] : [], missed: ok ? [] : senders });
  }
  const sub = keywordPart(c.subjectKeywords, email.subject);
  if (sub) parts.push({ key: "subject", label: "Subject", ...sub });
  const want = list(c.attachments);
  if (want.length) {
    const label = (s) => [list(s.nameKeywords).filter((k) => !isBlank(k)).join(" "), s.ext ? "." + low(s.ext).replace(/^\./, "") : ""].join("").trim() || "any file";
    const hit = want.filter((s) => atts.some((a) => attachmentFits(a, s)));
    parts.push({ key: "attachments", label: "Attachments", score: hit.length / want.length, hit: hit.map(label), missed: want.filter((s) => !hit.includes(s)).map(label) });
  }
  const body = keywordPart(c.bodyKeywords, email.bodyText);
  if (body) parts.push({ key: "body", label: "Body", ...body });

  const weights = Object.assign({}, WEIGHTS, recipe.weights || {});
  const total = parts.reduce((t, p) => t + (weights[p.key] || 0), 0);
  const value = total ? parts.reduce((t, p) => t + p.score * (weights[p.key] || 0), 0) / total : 0;

  const missing = list(recipe.inputs).filter((i) => i.source === "attachment" && !atts.some((a) => attachmentFits(a, i)))
    .map((i) => [i.nameContains, i.ext ? "." + low(i.ext).replace(/^\./, "") : ""].join("").trim() || "an attachment");
  return { score: Math.round(value * 100) / 100, parts, runnable: missing.length === 0, missing, isMatch: value >= MATCH_THRESHOLD };
}

/* Processes ordered from the closest match down. */
function rank(processes, email) {
  return processes.map((p) => ({ process: p, match: score(p.recipe, email) }))
    .sort((a, b) => b.match.score - a.match.score || low(a.process.recipe.name).localeCompare(low(b.process.recipe.name)));
}

/* ---------- Checking a process ---------- */

const FORMATS = ["csv", "xlsx", "xls", "pdf"];
const FIELD_SOURCES = ["subject", "body", "sender", "senderName", "received", "attachmentName", "text", "cell", "formula"];
const RESERVED = ["subject", "sender", "senderName", "received", "today", "true", "false"];

function validate(recipe) {
  const errs = [];
  const need = (ok, msg) => { if (!ok) errs.push(msg); };
  if (!recipe || typeof recipe !== "object") return ["The process is empty."];
  need(!isBlank(recipe.name), "The process needs a name.");
  const c = recipe.criteria || {};
  need(list(c.senders).length || list(c.subjectKeywords).length || list(c.bodyKeywords).length || list(c.attachments).length,
    "The process needs at least one rule for recognising its emails.");

  const inputNames = new Set();
  list(recipe.inputs).forEach((i, n) => {
    const at = `Input ${n + 1} (${i.name || "unnamed"})`;
    need(/^[A-Za-z_][A-Za-z0-9_]*$/.test(str(i.name)), `${at}: the name must be one word.`);
    need(!inputNames.has(i.name), `${at}: the name is used twice.`);
    inputNames.add(i.name);
    need(["table", "text", "lines", "files"].includes(i.kind), `${at}: kind must be table, text, lines or files.`);
    need(["attachment", "control", "body"].includes(i.source), `${at}: source must be attachment, control or body.`);
    if (i.source === "body") need(i.kind === "text" || i.kind === "lines", `${at}: the email body can only be read as text or lines.`);
    if (i.kind === "lines") {
      need(!isBlank(i.pattern), `${at}: lines need a pattern.`);
      try { if (!isBlank(i.pattern)) need(/\(\?<\w+>/.test(i.pattern) && new RegExp(i.pattern), `${at}: the pattern needs named groups such as (?<Amount>...).`); }
      catch (e) { errs.push(`${at}: the pattern is not valid (${e.message}).`); }
    }
  });

  const fieldNames = new Set();
  list(recipe.fields).forEach((f, n) => {
    const at = `Field ${n + 1} (${f.name || "unnamed"})`;
    need(/^[A-Za-z_][A-Za-z0-9_]*$/.test(str(f.name)), `${at}: the name must be one word.`);
    need(!RESERVED.includes(f.name), `${at}: "${f.name}" is a built-in name.`);
    need(!fieldNames.has(f.name), `${at}: the name is used twice.`);
    fieldNames.add(f.name);
    need(FIELD_SOURCES.includes(f.from), `${at}: unknown source "${f.from}".`);
    if (["attachmentName", "text", "cell"].includes(f.from)) need(inputNames.has(f.input), `${at}: there is no input called "${f.input}".`);
    if (f.from === "cell") need(/^[A-Za-z]{1,3}\d{1,6}$/.test(str(f.pattern).trim()), `${at}: a cell looks like B3.`);
    else if (f.from === "formula") { try { parseFormula(f.pattern); } catch (e) { errs.push(`${at}: ${e.message}`); } }
    else if (!isBlank(f.pattern)) { try { new RegExp(f.pattern); } catch (e) { errs.push(`${at}: the pattern is not valid (${e.message}).`); } }
  });

  need(list(recipe.outputs).length > 0, "The process does not produce a file.");
  list(recipe.outputs).forEach((o, n) => {
    const at = `Output ${n + 1} (${o.filename || "unnamed"})`;
    need(!isBlank(o.filename), `${at}: needs a file name.`);
    need(FORMATS.includes(o.format), `${at}: format must be csv, xlsx, xls or pdf.`);
    const pairs = list(o.details).concat(list(o.footer));
    if (o.format === "pdf") {
      need(list(o.headers).length > 0 || pairs.length > 0, `${at}: a PDF needs details or a table.`);
      need(list(o.headers).length === 0 || list(o.lines).length > 0, `${at}: the table needs at least one line.`);
      if (!isBlank(o.template)) need(pairs.length > 0, `${at}: a template needs details to fill it in with.`);
    } else {
      need(list(o.headers).length > 0, `${at}: needs column headings.`);
      need(list(o.lines).length > 0, `${at}: needs at least one line.`);
    }
    pairs.forEach((d) => {
      need(!isBlank(d.label), `${at}: a detail has no label.`);
      if (!isBlank(d.value)) { try { parseFormula(d.value); } catch (e) { errs.push(`${at}, ${d.label}: ${e.message}`); } }
    });
    if (!isBlank(o.splitBy)) need(inputNames.has(o.splitBy), `${at}: there is no input called "${o.splitBy}" to split by.`);
    if (!isBlank(o.append)) {
      need(o.format === "pdf", `${at}: only a PDF can have attachments added to it.`);
      const inp = list(recipe.inputs).find((i) => i.name === o.append);
      need(inp && inp.source === "attachment", `${at}: "${o.append}" is not an attachment input.`);
    }
    list(o.lines).forEach((l, k) => {
      const lat = `${at}, line ${k + 1}`;
      if (!isBlank(l.rowsFrom)) need(inputNames.has(l.rowsFrom), `${lat}: there is no input called "${l.rowsFrom}".`);
      need(list(l.values).length === list(o.headers).length, `${lat}: has ${list(l.values).length} values for ${list(o.headers).length} columns.`);
      list(l.values).concat(isBlank(l.where) ? [] : [l.where]).forEach((v) => {
        if (isBlank(v)) return;
        try { parseFormula(v); } catch (e) { errs.push(`${lat}: ${e.message}`); }
      });
    });
  });
  for (const part of [recipe.reply && recipe.reply.to, recipe.reply && recipe.reply.body]) {
    for (const m of str(part).matchAll(/\{([^{}]+)\}/g)) { try { parseFormula(m[1]); } catch (e) { errs.push(`Draft reply: ${e.message}`); } }
  }
  return errs;
}

/* ---------- Running a process ---------- */

const MIME = {
  csv: "text/csv",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  xls: "application/vnd.ms-excel",
  pdf: "application/pdf",
};

function pickAttachments(email, sel) { return list(email.attachments).filter((a) => attachmentFits(a, sel)); }

function controlFile(ctx, name) {
  const wanted = low(name).trim();
  const file = list(ctx.controlFiles).find((f) => low(f.name) === wanted) ||
               list(ctx.controlFiles).find((f) => wanted && low(f.name).includes(wanted));
  if (!file) throw fail(`Control file "${name}" is not saved with this process.`);
  return file;
}

async function loadInput(input, email, ctx) {
  let file = null;
  if (input.source === "attachment") {
    const found = pickAttachments(email, input);
    if (input.kind === "files") {
      const rows = found.map((a) => ({ Name: a.name, Extension: extOf(a.name), Size: a.size || 0 }));
      return { name: input.name, headers: ["Name", "Extension", "Size"], rows, grid: [], fileName: "" };
    }
    if (!found.length) throw fail(`This email has no ${[input.nameContains, input.ext ? "." + input.ext : ""].join("").trim() || ""} attachment for "${input.name}".`);
    file = found[0];
  } else if (input.source === "control") {
    file = controlFile(ctx, input.nameContains);
  }

  if (input.source === "body") {
    return finishText(input, str(email.bodyText), "");
  }
  const bytes = file.bytes || (await file.getBytes());
  if (input.kind === "table") {
    if (extOf(file.name) === "pdf") throw fail(`"${input.name}" reads ${file.name} as a table, but a PDF has to be read as text or lines.`);
    const sheets = readWorkbook(bytes, file.name, ctx);
    let sheet = sheets[0];
    if (!isBlank(input.sheet)) {
      sheet = sheets.find((s) => low(s.name).trim() === low(input.sheet).trim());
      if (!sheet) throw fail(`${file.name} has no sheet called "${input.sheet}". Sheets: ${sheets.map((s) => s.name).join(", ")}.`);
    }
    if (!sheet) throw fail(`${file.name} is empty.`);
    return Object.assign({ name: input.name, fileName: file.name }, gridToTable(sheet.grid, input.headerRow));
  }
  let text;
  if (extOf(file.name) === "pdf") {
    text = (await readPdfText(bytes, ctx)).text;
    if (!text) throw fail(`${file.name} has no readable text (it looks like a scan), so iLA cannot read values from inside it.`);
  } else if (["xlsx", "xls", "xlsm"].includes(extOf(file.name))) {
    text = readWorkbook(bytes, file.name, ctx).map((s) => toCsv(s.grid)).join("\n");
  } else text = fromUtf8(bytes);
  return finishText(input, text, file.name);
}

function finishText(input, text, fileName) {
  if (input.kind !== "lines") return { name: input.name, text, fileName, headers: [], rows: [], grid: [] };
  const re = safeRegex(input.pattern, "i");
  const rows = [], headers = [];
  for (const line of text.split(/\r?\n/)) {
    const m = re.exec(line);
    if (!m || !m.groups) continue;
    const o = {};
    for (const k of Object.keys(m.groups)) { o[k] = str(m.groups[k]).trim(); if (!headers.includes(k)) headers.push(k); }
    rows.push(o);
  }
  return { name: input.name, text, fileName, headers, rows, grid: [] };
}

function cellAt(grid, ref) {
  const m = /^([A-Za-z]{1,3})(\d{1,6})$/.exec(str(ref).trim());
  let col = 0;
  for (const ch of m[1].toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  const row = grid[+m[2] - 1];
  return row && row[col - 1] != null ? row[col - 1] : "";
}

function fieldValue(f, email, tables, fields) {
  let raw;
  switch (f.from) {
    case "subject": raw = email.subject; break;
    case "body": raw = email.bodyText; break;
    case "sender": raw = email.from && email.from.address; break;
    case "senderName": raw = email.from && email.from.name; break;
    case "received": raw = email.received; break;
    case "attachmentName": raw = tables[f.input].fileName; break;
    case "text": raw = tables[f.input].text != null ? tables[f.input].text : toCsv(tables[f.input].grid); break;
    case "cell": raw = cellAt(tables[f.input].grid, f.pattern); break;
    case "formula": raw = evaluate(f.pattern, { fields, tables }); break;
  }
  let v = raw;
  if (!["cell", "formula"].includes(f.from) && !isBlank(f.pattern)) v = firstMatch(str(raw), f.pattern);
  if (isBlank(v)) {
    if (f.optional) return "";
    throw fail(`Could not find "${f.name}" in the ${f.from === "attachmentName" ? "attachment name" : f.from}.`);
  }
  if (f.type === "number") return toNum(v, f.name);
  if (f.type === "date") {
    const d = parseDate(v);
    if (!d) throw fail(`"${cellText(v)}" (${f.name}) is not a date iLA can read.`);
    return isoDate(d);
  }
  return typeof v === "string" ? v.trim() : v;
}

async function buildFile(output, rows, parts, ctx) {
  if (output.format === "pdf") return buildPdf(output, rows, parts, ctx);
  const table = output.includeHeader === false ? rows : [output.headers].concat(rows);
  if (output.format === "csv") return utf8(toCsv(table));
  const { XLSX } = libs(ctx);
  if (!XLSX) throw fail("The spreadsheet writer did not load.");
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(table.map((r) => r.map((v) => (typeof v === "number" ? cleanNum(v) : v)))), "Sheet1");
  return new Uint8Array(XLSX.write(wb, { type: "array", bookType: output.format === "xls" ? "biff8" : "xlsx" }));
}

/* ---------- PDF output ----------
   Either a fillable PDF template is filled in (details and footer labels are its field names),
   or iLA lays out a plain page: title, details, table, footer. PDFs from the email can be
   added after it. */

/* The built-in PDF fonts cover Western European text only. */
function pdfText(v) {
  return cellText(v)
    .replace(/[‘’′]/g, "'").replace(/[“”″]/g, '"').replace(/[–—−]/g, "-")
    .replace(/…/g, "...").replace(/[•●]/g, "*").replace(/[\t   ]/g, " ")
    .replace(/[^\n\x20-\x7E\xA1-\xFF]/g, "?");
}
function wrapText(text, font, size, width) {
  const out = [];
  for (const para of pdfText(text).split(/\r?\n/)) {
    let line = "";
    for (let word of para.split(" ")) {
      while (font.widthOfTextAtSize(word, size) > width && word.length > 1) {      // a word wider than the column
        let n = word.length;
        while (n > 1 && font.widthOfTextAtSize((line ? line + " " : "") + word.slice(0, n), size) > width) n--;
        if (line && n <= 1) { out.push(line); line = ""; continue; }
        out.push((line ? line + " " : "") + word.slice(0, n)); line = ""; word = word.slice(n);
      }
      const next = line ? line + " " + word : word;
      if (line && font.widthOfTextAtSize(next, size) > width) { out.push(line); line = word; } else line = next;
    }
    out.push(line);
  }
  return out;
}

async function fillPdfTemplate(PDFLib, template, pairs) {
  let doc;
  try { doc = await PDFLib.PDFDocument.load(template.bytes, { ignoreEncryption: true }); }
  catch (e) { throw fail(`${template.name} could not be opened as a PDF: ${e.message}`); }
  const form = doc.getForm();
  const names = form.getFields().map((f) => f.getName());
  if (!names.length) throw fail(`${template.name} has no fillable fields, so iLA cannot fill it in. Without a template iLA lays the PDF out itself.`);
  for (const d of pairs) {
    const name = names.find((n) => low(n).trim() === low(d.label).trim());
    if (!name) throw fail(`${template.name} has no field called "${d.label}". Its fields: ${names.join(", ")}.`);
    const f = form.getField(name);
    if (typeof f.setText === "function") f.setText(pdfText(d.value));
    else if (typeof f.check === "function") { if (truthy(d.value)) f.check(); else f.uncheck(); }
    else if (typeof f.select === "function") f.select(pdfText(d.value));
    else throw fail(`Field "${name}" in ${template.name} is not a kind iLA can fill in.`);
  }
  form.flatten();
  return doc;
}

async function drawPdf(PDFLib, title, details, headers, rows, footer) {
  const doc = await PDFLib.PDFDocument.create();
  const font = await doc.embedFont(PDFLib.StandardFonts.Helvetica), bold = await doc.embedFont(PDFLib.StandardFonts.HelveticaBold);
  const W = 595.28, H = 841.89, M = 40, right = W - M, avail = W - 2 * M;
  const grey = PDFLib.rgb(0.93, 0.93, 0.93), rule = PDFLib.rgb(0.8, 0.8, 0.8);
  let page = doc.addPage([W, H]), y = H - M;
  const room = (h) => { if (y - h < M) { page = doc.addPage([W, H]); y = H - M; return true; } return false; };
  const put = (t, x, f, size) => page.drawText(t, { x, y: y - size, font: f, size });

  if (!isBlank(title)) {
    for (const l of wrapText(title, bold, 16, avail)) { room(22); put(l, M, bold, 16); y -= 22; }
    y -= 6;
  }
  if (details.length) {
    const labelW = Math.min(190, Math.max(...details.map((d) => bold.widthOfTextAtSize(pdfText(d.label), 10))) + 14);
    for (const d of details) {
      const lines = wrapText(d.value, font, 10, avail - labelW);
      room(lines.length * 14);
      put(pdfText(d.label), M, bold, 10);
      for (const l of lines) { put(l, M + labelW, font, 10); y -= 14; }
    }
    y -= 10;
  }
  if (headers.length) {
    const size = 9, padX = 4, lineH = 11.5;
    const numeric = headers.map((h, c) => rows.length > 0 && rows.every((r) => isBlank(r[c]) || looksNumeric(r[c])));
    let widths = headers.map((h, c) => Math.max(bold.widthOfTextAtSize(pdfText(h), size),
      ...rows.slice(0, 500).map((r) => font.widthOfTextAtSize(pdfText(r[c]).split("\n")[0], size))) + 2 * padX + 2);
    const total = widths.reduce((a, b) => a + b, 0);
    if (total > avail) {                       // narrow the widest columns until the table fits
      const floor = Math.min(60, avail / headers.length);
      let over = total - avail;
      const wide = widths.map((w, i) => ({ w, i })).filter((x) => x.w > floor).sort((a, b) => b.w - a.w);
      const spare = wide.reduce((a, x) => a + (x.w - floor), 0);
      wide.forEach((x) => { widths[x.i] = x.w - Math.min(x.w - floor, (over * (x.w - floor)) / spare); });
    } else widths = widths.map((w) => (w * avail) / total);
    const xs = widths.map((w, i) => M + widths.slice(0, i).reduce((a, b) => a + b, 0));
    const drawRow = (cells, f, fill) => {
      const wrapped = cells.map((c, i) => wrapText(c, f, size, widths[i] - 2 * padX));
      const h = Math.max(...wrapped.map((l) => l.length)) * lineH + 6;
      const moved = room(h);
      if (moved && !fill) drawRow(headers, bold, true);
      if (fill) page.drawRectangle({ x: M, y: y - h, width: avail, height: h, color: grey });
      wrapped.forEach((lines, i) => lines.forEach((l, k) => {
        const x = numeric[i] ? xs[i] + widths[i] - padX - f.widthOfTextAtSize(l, size) : xs[i] + padX;
        page.drawText(l, { x, y: y - 3 - size - k * lineH, font: f, size });
      }));
      y -= h;
      page.drawLine({ start: { x: M, y }, end: { x: right, y }, thickness: 0.5, color: rule });
    };
    drawRow(headers, bold, true);
    rows.forEach((r) => drawRow(headers.map((h, c) => r[c]), font, false));
    y -= 12;
  }
  for (const d of footer) {
    room(15);
    const v = pdfText(d.value).split("\n")[0], l = pdfText(d.label);
    put(v, right - 4 - font.widthOfTextAtSize(v, 10), font, 10);
    put(l, right - 110 - bold.widthOfTextAtSize(l, 10), bold, 10);
    y -= 15;
  }
  return doc;
}

async function buildPdf(output, rows, parts, ctx) {
  const { PDFLib } = libs(ctx);
  if (!PDFLib) throw fail("The PDF writer did not load.");
  const doc = parts.template
    ? await fillPdfTemplate(PDFLib, parts.template, parts.details.concat(parts.footer))
    : await drawPdf(PDFLib, parts.title, parts.details, list(output.headers), rows.map((r) => r.map(cellText)), parts.footer);
  for (const f of parts.append) {
    let src;
    try { src = await PDFLib.PDFDocument.load(f.bytes, { ignoreEncryption: true }); }
    catch (e) { throw fail(`${f.name} could not be added to the PDF: ${e.message}`); }
    (await doc.copyPages(src, src.getPageIndices())).forEach((pg) => doc.addPage(pg));
  }
  return new Uint8Array(await doc.save());
}

function safeFilename(name, format) {
  let n = str(name).replace(/[\\/:*?"<>|\r\n]+/g, " ").replace(/\s+/g, " ").trim() || "output";
  if (extOf(n) !== format) n += "." + format;
  return n;
}

/* Runs a process on an email. Nothing is sent or saved here: the caller gets the
   files and the reply text back and decides what to do with them. */
async function run(recipe, email, ctx) {
  ctx = ctx || {};
  const errs = validate(recipe);
  if (errs.length) throw fail("This process is not complete: " + errs[0]);

  const tables = {};
  for (const input of list(recipe.inputs)) tables[input.name] = await loadInput(input, email, ctx);

  const received = parseDate(str(email.received)) || parseDate(new Date());
  const today = parseDate(ctx.today ? str(ctx.today) : new Date());
  const fields = {
    subject: str(email.subject), sender: str(email.from && email.from.address), senderName: str(email.from && email.from.name),
    received: isoDate(received), today: isoDate(today),
  };
  for (const f of list(recipe.fields)) fields[f.name] = fieldValue(f, email, tables, fields);

  const outputs = [], warnings = [], used = {};
  for (const o of recipe.outputs) {
    // splitBy: one file per row of that input (for example one PDF per attachment).
    const groups = isBlank(o.splitBy) ? [null] : tables[o.splitBy].rows;
    if (!groups.length) warnings.push(`${o.filename}: nothing to build, because ${o.splitBy} is empty.`);
    for (let g = 0; g < groups.length; g++) {
      const base = { row: groups[g], rowTable: o.splitBy, fields, tables, rownum: g + 1 };
      const at = groups[g] ? `${o.filename}, ${o.splitBy} ${g + 1}` : o.filename;
      const rows = [];
      let pairs, title, filename;
      try {
        for (const line of list(o.lines)) {
          const own = isBlank(line.rowsFrom) || line.rowsFrom === o.splitBy;     // a line about the split row itself
          const source = own ? [groups[g]] : tables[line.rowsFrom].rows;
          source.forEach((row, i) => {
            const c = own ? base : { row, rowTable: line.rowsFrom, fields, tables, rownum: i + 1 };
            try {
              if (!isBlank(line.where) && !truthy(evaluate(line.where, c))) return;
              rows.push(line.values.map((v) => (isBlank(v) ? "" : evaluate(v, c))));
            } catch (e) {
              if (!e.ila || own) throw e;
              throw fail(`row ${i + 1} of ${line.rowsFrom}: ${e.message}`);
            }
          });
        }
        pairs = (items) => list(items).map((d) => ({ label: str(d.label), value: isBlank(d.value) ? "" : cellText(evaluate(d.value, base)) }));
        pairs = { details: pairs(o.details), footer: pairs(o.footer) };
        title = fillTemplate(o.title || "", base);
        filename = safeFilename(fillTemplate(o.filename, base), o.format);
      } catch (e) {
        if (!e.ila) throw e;
        throw fail(`${at}: ${e.message}`);
      }
      if (used[low(filename)]) filename = filename.replace(/(\.[^.]+)$/, ` (${++used[low(filename)]})$1`); else used[low(filename)] = 1;

      const parts = { title, details: pairs.details, footer: pairs.footer, template: null, append: [] };
      if (o.format === "pdf") {
        if (!isBlank(o.template)) { const t = controlFile(ctx, o.template); parts.template = { name: t.name, bytes: t.bytes || (await t.getBytes()) }; }
        if (!isBlank(o.append)) {
          const input = recipe.inputs.find((i) => i.name === o.append);
          let files = pickAttachments(email, Object.assign({}, input, { ext: "pdf" }));
          if (o.splitBy === o.append && groups[g] && groups[g].Name) files = files.filter((f) => f.name === groups[g].Name);
          for (const f of files) parts.append.push({ name: f.name, bytes: await f.getBytes() });
        }
      } else if (!rows.length) warnings.push(`${filename} has no lines.`);
      outputs.push({
        filename, format: o.format, mime: MIME[o.format], title, details: pairs.details, footer: pairs.footer,
        appended: parts.append.map((f) => f.name),
        headers: list(o.headers).slice(), rows: rows.map((r) => r.map(cellText)), bytes: await buildFile(o, rows, parts, ctx),
      });
    }
  }
  const replyBody = fillTemplate((recipe.reply && recipe.reply.body) || "", { fields, tables });
  // reply.to: who the draft is addressed to. Empty means the sender of the email.
  const replyTo = fillTemplate((recipe.reply && recipe.reply.to) || "", { fields, tables }).split(/[;,]/).map((a) => a.trim()).filter(Boolean);
  replyTo.forEach((a) => { if (!/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(a)) throw fail(`The draft cannot be addressed to "${a}": it is not an email address.`); });
  return { outputs, replyBody, replyTo, fields, warnings };
}

/* ---------- Describing a process in plain words ---------- */

function describe(recipe) {
  const c = recipe.criteria || {}, crit = [], steps = [];
  const q = (a) => list(a).filter((x) => !isBlank(x)).map((x) => `"${x}"`).join(", ");
  if (list(c.senders).length) crit.push(`From ${list(c.senders).join(" or ")}`);
  if (list(c.subjectKeywords).length) crit.push(`Subject contains ${q(c.subjectKeywords)}`);
  if (list(c.bodyKeywords).length) crit.push(`Body contains ${q(c.bodyKeywords)}`);
  list(c.attachments).forEach((a) => crit.push(`Has ${a.ext ? "a ." + low(a.ext).replace(/^\./, "") : "an"} attachment${list(a.nameKeywords).length ? " named like " + q(a.nameKeywords) : ""}`));

  list(recipe.inputs).forEach((i) => {
    const what = i.source === "body" ? "the email body"
      : i.source === "control" ? `control file ${i.nameContains}`
      : `the ${[i.nameContains, i.ext ? "." + i.ext : ""].join("").trim() || ""} attachment`.replace("the  ", "the ");
    if (i.kind === "table") steps.push(`Read the rows of ${what}${i.sheet ? `, sheet "${i.sheet}"` : ""}.`);
    else if (i.kind === "lines") steps.push(`Pick out the matching lines of ${what}.`);
    else if (i.kind === "files") steps.push(`List ${what.replace(/^the /, "every ").replace(/attachment$/, "attachment")}.`);
    else steps.push(`Read the text of ${what}.`);
  });
  if (list(recipe.fields).length) steps.push(`Pick out: ${recipe.fields.map((f) => f.name).join(", ")}.`);
  list(recipe.outputs).forEach((o) => {
    const per = list(o.lines).map((l) => (isBlank(l.rowsFrom) ? "one fixed line" : `one line per row of ${l.rowsFrom}${isBlank(l.where) ? "" : " (filtered)"}`));
    let what = `Build ${o.filename} (${o.format})`;
    if (!isBlank(o.splitBy)) what += `, one for each row of ${o.splitBy}`;
    if (o.format === "pdf" && !isBlank(o.template)) what += `, by filling in ${o.template}`;
    if (per.length) what += `: ${per.join(", plus ")}`;
    if (o.format === "pdf" && !isBlank(o.append)) what += `. Add the PDF from the email after it`;
    steps.push(what + ".");
  });
  const to = recipe.reply && recipe.reply.to;
  steps.push(`Save a draft ${isBlank(to) ? "reply" : "addressed to " + to} with the file attached in iLA > Draft. It is not sent.`);
  steps.push("Move the email to iLA > Filed.");
  return { criteria: crit, steps };
}

/* ---------- What the teaching step is shown ----------
   A cut-down view of the email and files: enough to work out the steps, no more. */
async function digestFile(name, bytes, ctx) {
  const ext = extOf(name), out = { name, ext, size: bytes.length };
  try {
    if (["xlsx", "xls", "xlsm", "csv", "tsv"].includes(ext)) {
      out.sheets = readWorkbook(bytes, name, ctx).map((s) => ({
        name: s.name, rowCount: s.grid.length, firstRows: toCsv(s.grid.slice(0, 30)).slice(0, 6000),
      }));
    } else if (ext === "pdf") {
      const r = await readPdfText(bytes, ctx);
      out.pages = r.pages;
      out.text = r.text.slice(0, 8000);
      out.hasText = r.text.length > 0;
      const { PDFLib } = libs(ctx);
      if (PDFLib) {
        try {
          const names = (await PDFLib.PDFDocument.load(bytes, { ignoreEncryption: true })).getForm().getFields().map((f) => f.getName());
          if (names.length) out.formFields = names.slice(0, 200);
        } catch { /* not a form */ }
      }
    } else if (["txt", "json", "xml", "htm", "html"].includes(ext)) out.text = fromUtf8(bytes).slice(0, 8000);
  } catch (e) { out.error = e.message; }
  return out;
}

return {
  SCHEMA, WEIGHTS, MATCH_THRESHOLD,
  score, rank, validate, run, describe, digestFile,
  evaluate, fillTemplate, parseDate, formatDate, parseCsv, toCsv, readWorkbook, gridToTable, readPdfText, extOf,
};
});
