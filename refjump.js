/*
 * RefJump – Laufzeitlogik (Shared Runtime)
 *
 *  Ctrl+Option+1..9  -> zur n-ten Referenz der Formel in der aktiven Zelle springen
 *  Ctrl+Option+0     -> zurück zur letzten Ursprungszelle (Stack, LIFO)
 */
(function (root) {
  "use strict";

  const MAX_STACK = 100;
  const stack = []; // [{ sheetId, sheetName, address }]
  let queue = Promise.resolve();
  let paneVisible = typeof document !== "undefined" && document.visibilityState === "visible";
  let refreshTimer = null;

  const Parser = root.RefParser || (typeof require === "function" ? require("./parser.js") : null);

  // ---------------------------------------------------------------- helpers

  const localAddress = (addr) => {
    const i = addr.lastIndexOf("!");
    return i >= 0 ? addr.slice(i + 1) : addr;
  };
  const RANGE_PROPS = ["address", "worksheet/id", "worksheet/name", "worksheet/visibility"];

  // Serialise all Excel work so fast key repeats can't interleave stack pushes.
  function enqueue(fn) {
    const run = queue.then(fn).catch((e) => status("Fehler: " + (e && e.message ? e.message : e), true));
    queue = run;
    return run;
  }

  function status(msg, isError) {
    if (typeof console !== "undefined") (isError ? console.warn : console.log)("[RefJump] " + msg);
    if (typeof document === "undefined") return;
    const el = document.getElementById("status");
    if (el) {
      el.textContent = msg;
      el.className = isError ? "status error" : "status";
    }
  }

  // ---------------------------------------------------------------- analysis

  /**
   * Liest die aktive Zelle, parst ihre Formel und löst jede Referenz zu
   * einem konkreten Blatt + Adresse auf. Höchstens 4 context.sync()-Runden.
   */
  async function analyze(ctx) {
    const wb = ctx.workbook;

    // Pass 1 – active cell, its sheet and the current selection
    const cell = wb.getActiveCell();
    cell.load("formulas,address");
    const ws = cell.worksheet;
    ws.load("id,name,visibility");
    const sel = wb.getSelectedRange();
    sel.load("address");
    await ctx.sync();

    const selLocal = localAddress(sel.address);
    const origin = {
      sheetId: ws.id,
      sheetName: ws.name,
      address: selLocal.includes(",") ? localAddress(cell.address) : selLocal,
    };
    const formula = cell.formulas[0][0];
    const result = { origin, cellAddress: cell.address, formula: null, refs: [] };
    if (typeof formula !== "string" || formula[0] !== "=") return result;
    result.formula = formula;

    const parsed = Parser.extractReferences(formula);
    if (!parsed.length) return result;

    // Pass 2 – sheets, names, tables (existence checks)
    const sheetCache = new Map();
    const sheetItem = (name) => {
      const key = name.toLowerCase();
      if (!sheetCache.has(key)) {
        const s = wb.worksheets.getItemOrNullObject(name);
        s.load("id,name,visibility");
        sheetCache.set(key, s);
      }
      return sheetCache.get(key);
    };

    const states = parsed.map((p) => ({ p, drop: false, reason: null, range: null }));
    for (const st of states) {
      const p = st.p;
      if (p.type === "cell") {
        st.sheet = p.sheet ? sheetItem(p.sheet) : ws;
      } else if (p.type === "name") {
        if (p.sheet) {
          st.sheet = sheetItem(p.sheet);
        } else {
          st.localName = ws.names.getItemOrNullObject(p.name);
          st.globalName = wb.names.getItemOrNullObject(p.name);
          st.localName.load("name");
          st.globalName.load("name");
        }
      } else if (p.type === "table") {
        st.table = p.table
          ? wb.tables.getItemOrNullObject(p.table)
          : cell.getTables(false).getFirstOrNullObject();
        st.table.load("name,showTotals");
      } else {
        st.reason = "Externe Arbeitsmappe – wird nicht unterstützt";
      }
    }
    await ctx.sync();

    // Pass 3 – ranges for cells and workbook-level names; table columns
    for (const st of states) {
      const p = st.p;
      if (st.reason) continue;
      if (p.type === "cell") {
        if (st.sheet.isNullObject) { st.reason = `Blatt „${p.sheet}“ nicht gefunden`; continue; }
        st.range = st.sheet.getRange(p.address);
        st.range.load(RANGE_PROPS);
      } else if (p.type === "name") {
        if (p.sheet) {
          if (st.sheet.isNullObject) { st.reason = `Blatt „${p.sheet}“ nicht gefunden`; continue; }
          st.localName = st.sheet.names.getItemOrNullObject(p.name);
          st.localName.load("name");
        } else {
          const item = !st.localName.isNullObject ? st.localName : !st.globalName.isNullObject ? st.globalName : null;
          if (!item) { st.drop = true; continue; } // LET/LAMBDA-Variable o. ä.
          st.range = item.getRangeOrNullObject();
          st.range.load(RANGE_PROPS);
        }
      } else if (p.type === "table") {
        if (st.table.isNullObject) { st.reason = p.table ? `Tabelle „${p.table}“ nicht gefunden` : "Zelle liegt in keiner Tabelle"; continue; }
        st.table.columns.load("items/name");
      }
    }
    await ctx.sync();

    // Pass 4 – sheet-qualified names, structured references
    let needSync = false;
    for (const st of states) {
      const p = st.p;
      if (st.reason || st.drop) continue;
      if (p.type === "name" && p.sheet) {
        if (st.localName.isNullObject) { st.drop = true; continue; }
        st.range = st.localName.getRangeOrNullObject();
        st.range.load(RANGE_PROPS);
        needSync = true;
      } else if (p.type === "table") {
        const r = tableRange(st.table, p.spec, cell);
        if (r.error) { st.reason = r.error; continue; }
        st.range = r.range;
        st.range.load(RANGE_PROPS);
        needSync = true;
      }
    }
    if (needSync) await ctx.sync();

    // Build result list
    for (const st of states) {
      if (st.drop) continue;
      const p = st.p;
      const entry = { label: p.text, target: null, reason: st.reason };
      if (!entry.reason) {
        if (!st.range || st.range.isNullObject) {
          entry.reason = p.type === "name" ? "Name verweist auf keinen Zellbereich"
            : p.type === "table" ? "Zeile liegt außerhalb der Tabelle" : "Nicht auflösbar";
        } else {
          entry.target = {
            sheetId: st.range.worksheet.id,
            sheetName: st.range.worksheet.name,
            visibility: st.range.worksheet.visibility,
            address: localAddress(st.range.address),
          };
          if (p.sheetEnd) entry.note = `3D-Bezug – springt auf „${p.sheet}“`;
        }
      }
      result.refs.push(entry);
    }
    return result;
  }

  function tableRange(table, spec, activeCell) {
    const areas = spec.areas;
    let area;
    if (areas.includes("all")) {
      area = table.getRange();
    } else {
      const parts = [];
      if (areas.includes("headers")) parts.push(table.getHeaderRowRange());
      if (!areas.length || areas.includes("data")) parts.push(table.getDataBodyRange());
      if (areas.includes("totals")) {
        if (!table.showTotals) return { error: "Tabelle hat keine Ergebniszeile" };
        parts.push(table.getTotalRowRange());
      }
      area = parts.reduce((a, b) => a.getBoundingRect(b));
    }
    if (spec.firstColumn) {
      const names = table.columns.items.map((c) => c.name.toLowerCase());
      const i1 = names.indexOf(spec.firstColumn.toLowerCase());
      const i2 = names.indexOf(spec.lastColumn.toLowerCase());
      if (i1 < 0 || i2 < 0) return { error: `Spalte „${i1 < 0 ? spec.firstColumn : spec.lastColumn}“ nicht gefunden` };
      area = area.getColumn(Math.min(i1, i2)).getBoundingRect(area.getColumn(Math.max(i1, i2)));
    }
    if (spec.thisRow) area = area.getIntersectionOrNullObject(activeCell.getEntireRow());
    return { range: area };
  }

  // ---------------------------------------------------------------- actions

  function jumpTo(n) {
    return enqueue(() =>
      Excel.run(async (ctx) => {
        const a = await analyze(ctx);
        if (a.formula === null) return status(`${a.cellAddress} enthält keine Formel.`, true);
        const ref = a.refs[n - 1];
        if (!ref) return status(`Die Formel hat nur ${a.refs.length} Referenz(en).`, true);
        if (!ref.target) return status(`#${n} ${ref.label}: ${ref.reason}`, true);
        if (ref.target.visibility !== "Visible") return status(`#${n}: Blatt „${ref.target.sheetName}“ ist ausgeblendet.`, true);

        const sheet = ctx.workbook.worksheets.getItem(ref.target.sheetId);
        sheet.activate();
        sheet.getRange(ref.target.address).select();
        await ctx.sync();

        stack.push(a.origin);
        if (stack.length > MAX_STACK) stack.shift();
        status(`→ #${n} ${ref.target.sheetName}!${ref.target.address}`);
        scheduleRefresh(0);
      })
    );
  }

  function goBack() {
    return enqueue(() =>
      Excel.run(async (ctx) => {
        const o = stack.pop();
        if (!o) return status("Stack ist leer – nichts zum Zurückspringen.", true);
        let sheet = ctx.workbook.worksheets.getItemOrNullObject(o.sheetId);
        sheet.load("name,visibility");
        await ctx.sync();
        if (sheet.isNullObject) {
          renderStack();
          return status(`Ursprungsblatt „${o.sheetName}“ existiert nicht mehr.`, true);
        }
        sheet.activate();
        sheet.getRange(o.address).select();
        await ctx.sync();
        status(`← ${sheet.name}!${o.address}`);
        scheduleRefresh(0);
      })
    );
  }

  function clearStack() {
    stack.length = 0;
    renderStack();
    status("Stack geleert.");
  }

  // ---------------------------------------------------------------- task pane

  function esc(t) {
    return String(t).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  }

  function renderStack() {
    if (typeof document === "undefined") return;
    const el = document.getElementById("stack");
    if (!el) return;
    el.innerHTML = stack.length
      ? stack.slice().reverse().map((o, i) => `<li${i === 0 ? ' class="top"' : ""}>${esc(o.sheetName)}!${esc(o.address)}</li>`).join("")
      : '<li class="muted">leer</li>';
  }

  function renderAnalysis(a) {
    if (typeof document === "undefined") return;
    const cellEl = document.getElementById("cell");
    const fEl = document.getElementById("formula");
    const list = document.getElementById("refs");
    if (!cellEl || !list) return;
    cellEl.textContent = a.cellAddress;
    fEl.textContent = a.formula || "(keine Formel)";
    if (!a.formula || !a.refs.length) {
      list.innerHTML = '<li class="muted">keine Referenzen</li>';
    } else {
      list.innerHTML = a.refs
        .map((r, i) => {
          const n = i + 1;
          const key = n <= 9 ? `<kbd>⌃⌥${n}</kbd>` : "<kbd>–</kbd>";
          const tgt = r.target ? `${esc(r.target.sheetName)}!${esc(r.target.address)}` : esc(r.reason);
          const cls = r.target ? "ref" : "ref bad";
          const note = r.note ? `<span class="note">${esc(r.note)}</span>` : "";
          return `<li class="${cls}" data-n="${n}">${key}<code>${esc(r.label)}</code><span class="tgt">${tgt}</span>${note}</li>`;
        })
        .join("");
    }
    renderStack();
  }

  function refreshPane() {
    return enqueue(() => Excel.run(async (ctx) => renderAnalysis(await analyze(ctx))));
  }

  function scheduleRefresh(delay) {
    if (!paneVisible) return renderStack();
    clearTimeout(refreshTimer);
    refreshTimer = setTimeout(refreshPane, delay == null ? 150 : delay);
  }

  // ---------------------------------------------------------------- boot

  function boot() {
    for (let n = 1; n <= 9; n++) Office.actions.associate("REFJUMP_" + n, () => jumpTo(n));
    Office.actions.associate("REFJUMP_BACK", () => goBack());

    // Beim nächsten Öffnen dieser Mappe automatisch (ohne Taskpane) laden.
    Office.addin.setStartupBehavior(Office.StartupBehavior.load).catch(() => {});

    Office.addin.onVisibilityModeChanged((args) => {
      paneVisible = args.visibilityMode === Office.VisibilityMode.taskpane;
      if (paneVisible) scheduleRefresh(0);
    });

    Excel.run(async (ctx) => {
      ctx.workbook.onSelectionChanged.add(() => scheduleRefresh());
      await ctx.sync();
    }).catch((e) => status("Selection-Handler: " + e.message, true));

    if (typeof document !== "undefined") {
      const list = document.getElementById("refs");
      if (list) list.addEventListener("click", (e) => {
        const li = e.target.closest("li[data-n]");
        if (li) jumpTo(parseInt(li.dataset.n, 10));
      });
      const bind = (id, fn) => { const b = document.getElementById(id); if (b) b.addEventListener("click", fn); };
      bind("btn-back", () => goBack());
      bind("btn-refresh", () => refreshPane());
      bind("btn-clear", () => clearStack());
    }
    renderStack();
    if (paneVisible) refreshPane();
    status("Bereit.");
  }

  if (typeof Office !== "undefined" && Office.onReady) Office.onReady(boot);

  const api = { analyze, jumpTo, goBack, clearStack, _stack: stack, _boot: boot, _setPaneVisible: (v) => (paneVisible = v) };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  root.RefJump = api;
})(typeof globalThis !== "undefined" ? globalThis : this);
