// Ablauf-Test mit einem minimalen Excel-Mock (eager, kein echtes Proxy-Verhalten).
// Run: node test/flow.test.js
const assert = require("assert");
global.RefParser = require("../parser.js");

// ---------- tiny A1 helpers ----------
const colNum = (s) => [...s.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const colStr = (n) => { let s = ""; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
function parseA1(a) {
  const [p, q] = a.split(":");
  const one = (t) => { const m = /^([A-Z]*)(\d*)$/.exec(t); return { c: m[1] ? colNum(m[1]) : null, r: m[2] ? +m[2] : null }; };
  const A = one(p), B = one(q || p);
  return { r1: A.r ?? 1, c1: A.c ?? 1, r2: B.r ?? 1048576, c2: B.c ?? 16384 };
}
const fmt = ({ r1, c1, r2, c2 }) => {
  const a = colStr(c1) + r1, b = colStr(c2) + r2;
  return a === b ? a : a + ":" + b;
};
const NULL = { isNullObject: true, load() {}, getRangeOrNullObject: () => NULL };

class Range {
  constructor(ws, box) { this.ws = ws; this.box = box; this.isNullObject = false; }
  load() {}
  get worksheet() { return this.ws; }
  get address() { return this.ws.name + "!" + fmt(this.box); }
  get formulas() { return [[this.ws.formulas[fmt(this.box)] ?? ""]]; }
  getColumn(i) { const b = this.box; return new Range(this.ws, { ...b, c1: b.c1 + i, c2: b.c1 + i }); }
  getBoundingRect(o) { const a = this.box, b = o.box; return new Range(this.ws, { r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2) }); }
  getEntireRow() { return new Range(this.ws, { r1: this.box.r1, r2: this.box.r2, c1: 1, c2: 16384 }); }
  getIntersectionOrNullObject(o) {
    const a = this.box, b = o.box;
    const r = { r1: Math.max(a.r1, b.r1), c1: Math.max(a.c1, b.c1), r2: Math.min(a.r2, b.r2), c2: Math.min(a.c2, b.c2) };
    return r.r1 > r.r2 || r.c1 > r.c2 ? NULL : new Range(this.ws, r);
  }
  getTables() { return { getFirstOrNullObject: () => this.ws.wb.tablesList.find((t) => t.contains(this)) || NULL }; }
  select() { this.ws.wb.selected = this; this.ws.wb.active = this.ws.getRange(fmt({ ...this.box, r2: this.box.r1, c2: this.box.c1 })); }
}
class Named {
  constructor(name, target) { this.name = name; this.target = target; this.isNullObject = false; }
  load() {}
  getRangeOrNullObject() { return this.target ? this.target() : NULL; }
}
class Sheet {
  constructor(wb, id, name, visibility = "Visible") {
    Object.assign(this, { wb, id, name, visibility, formulas: {}, isNullObject: false, nameMap: {} });
    this.names = { getItemOrNullObject: (n) => this.nameMap[n.toLowerCase()] || NULL };
  }
  load() {}
  getRange(a) { return new Range(this, parseA1(a.replace(/\$/g, ""))); }
  activate() { this.wb.activeSheet = this; }
}
class Table {
  constructor(name, ws, box, cols, showTotals = false) { Object.assign(this, { name, ws, box, showTotals, isNullObject: false }); this.columns = { load() {}, items: cols.map((n) => ({ name: n })) }; }
  load() {}
  contains(r) { return !!new Range(this.ws, this.box).getIntersectionOrNullObject(r).box; }
  getRange() { return new Range(this.ws, this.box); }
  getHeaderRowRange() { return new Range(this.ws, { ...this.box, r2: this.box.r1 }); }
  getDataBodyRange() { return new Range(this.ws, { ...this.box, r1: this.box.r1 + 1, r2: this.box.r2 - (this.showTotals ? 1 : 0) }); }
  getTotalRowRange() { return new Range(this.ws, { ...this.box, r1: this.box.r2 }); }
}

// ---------- workbook fixture ----------
const wb = { sheets: [], tablesList: [], globalNames: {} };
const calc = new Sheet(wb, "id-calc", "Calc");
const inputs = new Sheet(wb, "id-in", "Inputs");
const my = new Sheet(wb, "id-my", "My Sheet");
const hidden = new Sheet(wb, "id-h", "Hidden", "Hidden");
wb.sheets.push(calc, inputs, my, hidden);
const byKey = (k) => wb.sheets.find((s) => s.id === k || s.name.toLowerCase() === String(k).toLowerCase());
wb.worksheets = {
  getItemOrNullObject: (k) => byKey(k) || NULL,
  getItem: (k) => { const s = byKey(k); if (!s) throw new Error("ItemNotFound"); return s; },
};
wb.globalNames.taxrate = new Named("TaxRate", () => inputs.getRange("C5"));
wb.globalNames.wacc = new Named("WACC", null); // constant
wb.names = { getItemOrNullObject: (n) => wb.globalNames[n.toLowerCase()] || NULL };
inputs.nameMap.capex = new Named("Capex", () => inputs.getRange("D2:D10"));
const sales = new Table("Sales", calc, parseA1("H1:J6"), ["Region", "Menge", "Preis"], true);
wb.tablesList.push(sales);
wb.tables = { getItemOrNullObject: (n) => wb.tablesList.find((t) => t.name.toLowerCase() === n.toLowerCase()) || NULL };
wb.getActiveCell = () => wb.active;
wb.getSelectedRange = () => wb.selected;

calc.formulas = {
  A1: "=A12+Inputs!B13",
  A2: "=TaxRate*'My Sheet'!$C$3+WACC+LET(x,B1,x)+Hidden!A1+Missing!A1",
  A3: "=Sales[Preis]+Inputs!Capex+[Book.xlsx]S!A1",
  I3: "=[@Menge]*Sales[[#Totals],[Preis]]",
  B5: "42",
};
inputs.formulas = { B13: "=Calc!B5*2" };

let syncs = 0;
global.Excel = { run: async (fn) => fn({ workbook: wb, sync: async () => { syncs++; } }) };
const RJ = require("../refjump.js");

function place(sheet, addr) { const r = sheet.getRange(addr); wb.active = r; wb.selected = r; wb.activeSheet = sheet; }
const where = () => wb.selected.address;

(async () => {
  // analyze
  place(calc, "A2");
  const a = await Excel.run((ctx) => RJ.analyze(ctx));
  const view = a.refs.map((r) => r.label + " -> " + (r.target ? r.target.sheetName + "!" + r.target.address : "ERR " + r.reason));
  assert.deepStrictEqual(view, [
    "TaxRate -> Inputs!C5",
    "'My Sheet'!$C$3 -> My Sheet!C3",
    "WACC -> ERR Name verweist auf keinen Zellbereich",
    "B1 -> Calc!B1", // LET-Variable x wurde verworfen
    "Hidden!A1 -> Hidden!A1",
    "Missing!A1 -> ERR Blatt „Missing“ nicht gefunden",
  ]);

  place(calc, "A3");
  const b = await Excel.run((ctx) => RJ.analyze(ctx));
  assert.deepStrictEqual(b.refs.map((r) => r.target ? r.target.sheetName + "!" + r.target.address : r.reason), [
    "Calc!J2:J5", "Inputs!D2:D10", "Externe Arbeitsmappe – wird nicht unterstützt",
  ]);

  place(calc, "I3");
  const c = await Excel.run((ctx) => RJ.analyze(ctx));
  assert.deepStrictEqual(c.refs.map((r) => r.target && r.target.address), ["I3", "J6"]);

  // jump + stack
  place(calc, "A1");
  await RJ.jumpTo(2);
  assert.strictEqual(where(), "Inputs!B13");
  await RJ.jumpTo(1); // B13 -> Calc!B5
  assert.strictEqual(where(), "Calc!B5");
  assert.strictEqual(RJ._stack.length, 2);
  await RJ.jumpTo(1); // B5 hat keine Formel -> kein Sprung, kein Push
  assert.strictEqual(where(), "Calc!B5");
  assert.strictEqual(RJ._stack.length, 2);
  await RJ.goBack();
  assert.strictEqual(where(), "Inputs!B13");
  await RJ.goBack();
  assert.strictEqual(where(), "Calc!A1");
  await RJ.goBack(); // leer
  assert.strictEqual(where(), "Calc!A1");

  // hidden sheet / out of range -> no jump
  place(calc, "A2");
  await RJ.jumpTo(5);
  await RJ.jumpTo(9);
  assert.strictEqual(where(), "Calc!A2");
  assert.strictEqual(RJ._stack.length, 0);

  // rapid key presses are serialised
  place(calc, "A1");
  await Promise.all([RJ.jumpTo(2), RJ.jumpTo(1), RJ.goBack()]);
  assert.strictEqual(where(), "Inputs!B13");
  assert.strictEqual(RJ._stack.length, 1);

  console.log(`OK – Ablauf-Tests bestanden (${syncs} sync-Aufrufe insgesamt)`);
})().catch((e) => { console.error(e); process.exit(1); });
