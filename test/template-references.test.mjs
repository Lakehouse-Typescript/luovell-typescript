import { test } from "node:test";
import assert from "node:assert/strict";
import {
  fillTemplate,
  writeXlsx,
  queryCellsWithMetadata,
  readRows,
  parseCsv,
  writeCsv,
} from "luovell-typescript";
import { all, zip, unzip } from "./helpers.mjs";

async function copies(formulas) {
  const book = await writeXlsx([
    ["name"],
    ["{{items}}", ...formulas.map((formula) => ({ formula, value: "cached" }))],
  ]);
  const filled = await fillTemplate(book, { items: ["first", "second"] });
  return all(queryCellsWithMetadata(filled, { startCell: "B3" }));
}

test("row copies shift local cells, mixed ranges and whole rows", async () => {
  const formulas = [
    "a2+$b2+c$2+$d$2",
    "SUM(a2 : $B2,1:2,$1:2,2:$5,A:B)",
    'SUM(A2:B3)+LOG10(100)+N("A2""B3")',
    "A2+XFD2+XFE2+ZZZ2+tax.A2+tax_A2+ΔA2",
  ];
  assert.deepEqual(
    (await copies(formulas)).map((cell) => cell.formula),
    [
      "a3+$b3+c$2+$d$2",
      "SUM(a3 : $B3,2:3,$1:3,3:$5,A:B)",
      'SUM(A3:B4)+LOG10(100)+N("A2""B3")',
      "A3+XFD3+XFE2+ZZZ2+tax.A2+tax_A2+ΔA2",
    ],
  );
});

test("row copies retain sheet names, complete remote ranges and table columns", async () => {
  const expressions = [
    "Q1!A1:B2+'Q1 costs'!C3:D4",
    "SUM('Q1''s results'!$A1:B2,Q1:Q2!1:2)",
    "SUM([1]Q1!A1:B2,Table1[[#This Row],[B2]],Data[A2])",
    "SUM('[Shipments.xlsx]Q1'!A1 : B2)",
  ];
  const cells = await copies(expressions.map((expr) => expr + "+A2"));
  assert.deepEqual(
    cells.map((cell) => cell.formula),
    expressions.map((expr) => expr + "+A3"),
  );
});

test("references beyond the first or last worksheet row produce a reference error", async () => {
  assert.equal((await copies(["A1048576+A$1048576"]))[0].formula, "#REF!+A$1048576");
  const book = await writeXlsx([["{{empty}}"], [{ formula: "A1+$A1+A$1+A2" }]]);
  const filled = await fillTemplate(book, { empty: [] });
  assert.equal((await all(queryCellsWithMetadata(filled)))[0].formula, "#REF!+#REF!+A$1+A1");
});

test("absent formula caches and explicitly cached empty strings stay distinct", async () => {
  assert.equal((await copies(['A2&"!"']))[0].value, null);
  const data = await writeXlsx([
    [
      { formula: '""', value: "" },
      { formula: '""', value: "old" },
    ],
  ]);
  const parts = await unzip(data);
  const path = "xl/worksheets/sheet1.xml";
  parts[path] = String(parts[path]).replace("<v>old</v>", "");
  assert.deepEqual(await all(readRows(await zip(parts))), [["", null]]);
});

test("template values preserve carriage returns, line feeds and literal escape sequences", async () => {
  const label = "a\rb\r\nc\nd_x000D_";
  const book = await writeXlsx([["{{label}}", "prefix {{label}}", label]]);
  const result = await fillTemplate(book, { label });
  assert.deepEqual(await all(readRows(result)), [[label, "prefix " + label, label]]);
});

test("CSV quotes a leading data character that also serves as a byte order mark", async () => {
  const rows = [
    ["\uFEFFalpha", "value"],
    ["\uFEFF", "another"],
  ];
  for (const bom of [true, false]) {
    const data = await writeCsv(rows, { bom });
    for (let i = 0; i <= data.length; i++)
      assert.deepEqual(await all(parseCsv([data.subarray(0, i), data.subarray(i)])), rows);
  }
});

test("implicit addresses follow the preceding explicit column in a sparse row", async () => {
  const parts = await unzip(await writeXlsx([["unused", "unused", "{{items}}", "end"]]));
  const path = "xl/worksheets/sheet1.xml";
  parts[path] = String(parts[path])
    .replace(/<c r="[AB]1".*?<\/c>/g, "")
    .replace(' r="D1"', "");
  const source = await zip(parts);
  assert.deepEqual(await all(readRows(source)), [[null, null, "{{items}}", "end"]]);
  const filled = await fillTemplate(source, { items: [1, 2] });
  assert.deepEqual(await all(readRows(filled)), [
    [null, null, 1, "end"],
    [null, null, 2, "end"],
  ]);
});
