/*
 * RefJump – Formel-Parser
 *
 * Extrahiert alle Referenzen einer Excel-Formel (A1-Notation, wie sie
 * Range.formulas liefert) in der Reihenfolge ihres Auftretens.
 *
 * Erkannt werden:
 *   A1, $A$1, A1:B5, A:A, 1:3, A1# (Spill)
 *   Blatt!A1, 'Mein Blatt'!A1:B2, 'O''Brien'!A1
 *   Blatt1:Blatt3!A1 (3D – Sprung geht aufs erste Blatt)
 *   Namen (MeinName, Blatt!MeinName)  -> werden später gegen die Mappe geprüft
 *   Tabellen (Tabelle1[Spalte], Tabelle1[@Spalte], [@Spalte], Tabelle1[[#Kopfzeilen],[A]:[C]])
 *   Externe Bezüge ([Mappe.xlsx]Blatt!A1) -> werden gelistet, aber nicht angesprungen
 *
 * Läuft im Browser (window.RefParser) und in Node (module.exports) für Tests.
 */
(function (root) {
  "use strict";

  const MAX_COL = 16384; // XFD
  const MAX_ROW = 1048576;

  const IDENT_CHAR = /[\p{L}\p{N}_.\\$?]/u;
  const CELL_RE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/;
  const COL_RE = /^\$?([A-Za-z]{1,3})$/;
  const ROW_RE = /^\$?(\d{1,7})$/;

  function colToNum(letters) {
    let n = 0;
    for (const c of letters.toUpperCase()) n = n * 26 + (c.charCodeAt(0) - 64);
    return n;
  }
  function isCell(tok) {
    const m = CELL_RE.exec(tok);
    if (!m) return false;
    const r = parseInt(m[2], 10);
    return colToNum(m[1]) <= MAX_COL && r >= 1 && r <= MAX_ROW;
  }
  function isCol(tok) {
    const m = COL_RE.exec(tok);
    return !!m && colToNum(m[1]) <= MAX_COL;
  }
  function isRow(tok) {
    const m = ROW_RE.exec(tok);
    if (!m) return false;
    const r = parseInt(m[1], 10);
    return r >= 1 && r <= MAX_ROW;
  }
  function isRange(a, b) {
    return (isCell(a) && isCell(b)) || (isCol(a) && isCol(b)) || (isRow(a) && isRow(b));
  }
  function isNameStart(ch) {
    return /[\p{L}_\\]/u.test(ch);
  }

  // ---------- low-level scanners ----------

  function readIdent(s, i) {
    const start = i;
    while (i < s.length && IDENT_CHAR.test(s[i])) i++;
    return { text: s.slice(start, i), end: i };
  }

  // '...' with '' as escaped quote. i points at the opening quote.
  function readQuoted(s, i) {
    let out = "";
    i++;
    while (i < s.length) {
      if (s[i] === "'") {
        if (s[i + 1] === "'") { out += "'"; i += 2; continue; }
        return { text: out, end: i + 1 };
      }
      out += s[i++];
    }
    return { text: out, end: i };
  }

  // "..." with "" as escaped quote. Returns index after the closing quote.
  function skipString(s, i) {
    i++;
    while (i < s.length) {
      if (s[i] === '"') {
        if (s[i + 1] === '"') { i += 2; continue; }
        return i + 1;
      }
      i++;
    }
    return i;
  }

  // Balanced [...] (structured refs may nest one level). ' escapes the next char.
  function readBrackets(s, i) {
    const start = i;
    let depth = 0;
    while (i < s.length) {
      const ch = s[i];
      if (ch === "'") { i += 2; continue; }
      if (ch === "[") depth++;
      else if (ch === "]") {
        depth--;
        if (depth === 0) return { text: s.slice(start, i + 1), end: i + 1 };
      }
      i++;
    }
    return { text: s.slice(start), end: i };
  }

  // After "Sheet!" – read a cell, range, column/row range or name.
  function readArea(s, i) {
    if (s[i] === "#") return null; // #REF!
    const a = readIdent(s, i);
    if (!a.text) return null;
    let end = a.end;
    if (s[end] === ":") {
      const b = readIdent(s, end + 1);
      if (b.text && isRange(a.text, b.text)) {
        return { kind: "cell", address: a.text + ":" + b.text, end: b.end + (s[b.end] === "#" ? 1 : 0) };
      }
    }
    if (isCell(a.text)) {
      const spill = s[end] === "#";
      return { kind: "cell", address: a.text, end: end + (spill ? 1 : 0) };
    }
    if (isNameStart(a.text[0])) return { kind: "name", name: a.text, end };
    return null;
  }

  // ---------- structured references ----------

  function parseTableSpec(bracketText) {
    // bracketText includes the outer brackets: "[...]"
    let inner = bracketText.slice(1, -1).trim();
    const spec = { thisRow: false, areas: [], columns: [] };
    if (inner.startsWith("@")) {
      spec.thisRow = true;
      inner = inner.slice(1).trim();
    }
    const unescape = (t) => t.replace(/'(.)/g, "$1").trim();
    let items = [];
    if (inner.includes("[")) {
      // [[#Headers],[Col1]:[Col2]]  -> collect items and remember ':' spans
      const re = /\[((?:'.|[^\]])*)\]\s*(:)?/g;
      let m;
      let span = false;
      while ((m = re.exec(inner))) {
        items.push({ text: unescape(m[1]), spanFromPrev: span });
        span = !!m[2];
      }
    } else if (inner.length) {
      items = [{ text: unescape(inner), spanFromPrev: false }];
    }
    for (const it of items) {
      if (it.text.startsWith("#")) {
        const k = it.text.toLowerCase().replace(/\s+/g, "");
        const map = {
          "#all": "all", "#alle": "all",
          "#data": "data", "#daten": "data",
          "#headers": "headers", "#kopfzeilen": "headers",
          "#totals": "totals", "#ergebnisse": "totals",
          "#thisrow": "thisrow", "#diesezeile": "thisrow",
        };
        const area = map[k];
        if (area === "thisrow") spec.thisRow = true;
        else if (area) spec.areas.push(area);
      } else if (it.spanFromPrev && spec.columns.length) {
        spec.columns[spec.columns.length - 1].push(it.text);
      } else {
        spec.columns.push([it.text]);
      }
    }
    // only a single (possibly spanned) column block is supported for navigation
    const cols = spec.columns[0] || [];
    return {
      thisRow: spec.thisRow,
      areas: spec.areas,
      firstColumn: cols[0] || null,
      lastColumn: cols[cols.length - 1] || null,
    };
  }

  // ---------- main ----------

  function makeSheetRef(sheetText, area, text) {
    const ref = { text };
    if (sheetText.includes("[")) {
      ref.type = "external";
      return ref;
    }
    let sheet = sheetText;
    let sheetEnd = null;
    const colon = sheetText.indexOf(":");
    if (colon > 0) {
      sheet = sheetText.slice(0, colon);
      sheetEnd = sheetText.slice(colon + 1);
    }
    ref.sheet = sheet;
    if (sheetEnd) ref.sheetEnd = sheetEnd;
    if (area.kind === "cell") {
      ref.type = "cell";
      ref.address = area.address.replace(/\$/g, "").toUpperCase();
    } else {
      ref.type = "name";
      ref.name = area.name;
    }
    return ref;
  }

  function extractReferences(formula, options) {
    const opts = Object.assign({ dedupe: true }, options);
    const s = String(formula || "");
    const n = s.length;
    let i = s[0] === "=" ? 1 : 0;
    const refs = [];

    while (i < n) {
      const ch = s[i];

      if (ch === '"') { i = skipString(s, i); continue; }
      if (ch === "{") { // array constant – only literals inside
        while (i < n && s[i] !== "}") i = s[i] === '"' ? skipString(s, i) : i + 1;
        i++;
        continue;
      }
      if (ch === "#") { // error literal such as #REF! or #N/A
        i++;
        while (i < n && /[A-Za-z0-9\/!?]/.test(s[i])) i++;
        continue;
      }

      if (ch === "'") {
        const start = i;
        const q = readQuoted(s, i);
        i = q.end;
        if (s[i] === "!") {
          const area = readArea(s, i + 1);
          if (area) {
            refs.push(makeSheetRef(q.text, area, s.slice(start, area.end)));
            i = area.end;
          } else i++;
        }
        continue;
      }

      if (ch === "[") {
        const start = i;
        const b = readBrackets(s, i);
        i = b.end;
        // [Book.xlsx]Sheet!A1  or  [1]Sheet!A1  -> external
        const sh = readIdent(s, i);
        if (sh.text && s[sh.end] === "!") {
          const area = readArea(s, sh.end + 1);
          const end = area ? area.end : sh.end + 1;
          refs.push({ type: "external", text: s.slice(start, end) });
          i = end;
          continue;
        }
        // unqualified structured reference, e.g. [@Umsatz]
        refs.push({ type: "table", table: null, spec: parseTableSpec(b.text), text: b.text });
        continue;
      }

      if (IDENT_CHAR.test(ch)) {
        const start = i;
        const tok = readIdent(s, i);
        i = tok.end;
        const t = tok.text;
        const next = s[i];

        if (next === "(") continue; // function call

        if (next === "!") { // Sheet!...
          const area = readArea(s, i + 1);
          if (area) {
            refs.push(makeSheetRef(t, area, s.slice(start, area.end)));
            i = area.end;
          } else i++;
          continue;
        }

        if (next === "[" && isNameStart(t[0])) { // Table[...]
          const b = readBrackets(s, i);
          refs.push({ type: "table", table: t, spec: parseTableSpec(b.text), text: s.slice(start, b.end) });
          i = b.end;
          continue;
        }

        if (next === ":") {
          const t2 = readIdent(s, i + 1);
          if (t2.text && s[t2.end] === "!") { // Sheet1:Sheet3!A1
            const area = readArea(s, t2.end + 1);
            if (area) {
              refs.push(makeSheetRef(t + ":" + t2.text, area, s.slice(start, area.end)));
              i = area.end;
            } else i = t2.end + 1;
            continue;
          }
          if (t2.text && isRange(t, t2.text)) {
            let end = t2.end;
            if (s[end] === "#") end++;
            refs.push({ type: "cell", sheet: null, address: (t + ":" + t2.text).replace(/\$/g, "").toUpperCase(), text: s.slice(start, end) });
            i = end;
            continue;
          }
          // e.g. A1:INDEX(...) – fall through and treat A1 on its own
        }

        if (isCell(t)) {
          let end = i;
          if (s[end] === "#") end++;
          refs.push({ type: "cell", sheet: null, address: t.replace(/\$/g, "").toUpperCase(), text: s.slice(start, end) });
          i = end;
          continue;
        }

        const up = t.toUpperCase();
        if (up === "TRUE" || up === "FALSE" || up === "WAHR" || up === "FALSCH") continue;
        if (isNameStart(t[0]) && !/^_xl(fn|ws|udf|pm)\./i.test(t)) {
          refs.push({ type: "name", sheet: null, name: t, text: t });
        }
        continue;
      }

      i++; // operators, separators, whitespace, ...
    }

    if (!opts.dedupe) return refs;
    const seen = new Set();
    return refs.filter((r) => {
      const k = refKey(r);
      if (seen.has(k)) return false;
      seen.add(k);
      return true;
    });
  }

  function refKey(r) {
    const sh = (r.sheet || "").toLowerCase();
    switch (r.type) {
      case "cell": return "c|" + sh + "|" + r.address;
      case "name": return "n|" + sh + "|" + r.name.toLowerCase();
      case "table": return "t|" + (r.table || "").toLowerCase() + "|" + r.text.toLowerCase();
      default: return "x|" + r.text.toLowerCase();
    }
  }

  const api = { extractReferences, parseTableSpec, isCell };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  root.RefParser = api;
})(typeof globalThis !== "undefined" ? globalThis : this);
