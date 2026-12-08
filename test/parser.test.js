// Run: node test/parser.test.js
const assert = require("assert");
const { extractReferences } = require("../parser.js");

const brief = (f, o) =>
  extractReferences(f, o).map((r) => {
    if (r.type === "cell") return (r.sheet ? r.sheet + (r.sheetEnd ? ":" + r.sheetEnd : "") + "!" : "") + r.address;
    if (r.type === "name") return "N:" + (r.sheet ? r.sheet + "!" : "") + r.name;
    if (r.type === "table") return "T:" + (r.table || "") + JSON.stringify(r.spec);
    return "X:" + r.text;
  });

const cases = [
  ["=A12+Inputs!B13", ["A12", "Inputs!B13"]],
  ["=$A$1*'My Sheet'!$C$3", ["A1", "My Sheet!C3"]],
  ["=SUM(A1:B10)+SUM(Data!C:C)+Data!2:4", ["A1:B10", "Data!C:C", "Data!2:4"]],
  ["=IF(A1>0,\"B2 text 'X'!A1\",C3)", ["A1", "C3"]],
  ["='O''Brien'!A1", ["O'Brien!A1"]],
  ["=SUM(Jan:Dez!B5)", ["Jan:Dez!B5"]],
  ["='Jan 25:Dez 25'!B5", ["Jan 25:Dez 25!B5"]],
  ["=TaxRate*Revenue+Inputs!Capex", ["N:TaxRate", "N:Revenue", "N:Inputs!Capex"]],
  ["=A1+A1+B1", ["A1", "B1"]],
  ["=XFD1048576+XFE1+TAX2023", ["XFD1048576", "N:XFE1", "TAX2023"]],
  ["=_xlfn.XLOOKUP(A1,B:B,C:C)", ["A1", "B:B", "C:C"]],
  ["=_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)", ["A1"]],
  ["=LET(x,A1,x*2)", ["N:x", "A1"]], // x is filtered later (no defined name)
  ["=[Book2.xlsx]Sheet1!A1+B2", ["X:[Book2.xlsx]Sheet1!A1", "B2"]],
  ["='C:\\tmp\\[Book2.xlsx]Sheet 1'!A1+B2", ["X:'C:\\tmp\\[Book2.xlsx]Sheet 1'!A1", "B2"]],
  ["=A1#+SUM(B2:C3#)", ["A1", "B2:C3"]],
  ["=1.5E+10*A2+TRUE", ["A2"]],
  ["={1,2;3,4}*A1", ["A1"]],
  ["=#REF!+Sheet1!#REF!+B1", ["B1"]],
  ["=Übersicht!A1+Kosten_2026!B2", ["Übersicht!A1", "Kosten_2026!B2"]],
  ["=SUM(A1:INDEX(B:B,5))", ["A1", "B:B"]],
  ["=A1 B1:C5", ["A1", "B1:C5"]],
];

for (const [f, expected] of cases) {
  assert.deepStrictEqual(brief(f), expected, f);
}

// structured references
const t = extractReferences("=Sales[Umsatz]+Sales[@Menge]+[@[Preis netto]]+Sales[[#Headers],[A]:[C]]+Sales[#All]");
assert.strictEqual(t.length, 5);
assert.deepStrictEqual(t[0].spec, { thisRow: false, areas: [], firstColumn: "Umsatz", lastColumn: "Umsatz" });
assert.deepStrictEqual(t[1].spec, { thisRow: true, areas: [], firstColumn: "Menge", lastColumn: "Menge" });
assert.strictEqual(t[2].table, null);
assert.deepStrictEqual(t[2].spec, { thisRow: true, areas: [], firstColumn: "Preis netto", lastColumn: "Preis netto" });
assert.deepStrictEqual(t[3].spec, { thisRow: false, areas: ["headers"], firstColumn: "A", lastColumn: "C" });
assert.deepStrictEqual(t[4].spec, { thisRow: false, areas: ["all"], firstColumn: null, lastColumn: null });
const t2 = extractReferences("=Sales[[#This Row],[Col'#]]");
assert.deepStrictEqual(t2[0].spec, { thisRow: true, areas: [], firstColumn: "Col#", lastColumn: "Col#" });

// no dedupe option
assert.strictEqual(extractReferences("=A1+A1", { dedupe: false }).length, 2);
// labels keep original text
assert.strictEqual(extractReferences("='My Sheet'!$C$3")[0].text, "'My Sheet'!$C$3");

console.log(`OK – ${cases.length + 4} Parser-Tests bestanden`);
