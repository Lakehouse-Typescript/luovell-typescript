import { test } from "node:test";
import assert from "node:assert/strict";
import {
  fillTemplate,
  writeXlsx,
  writeWorkbook,
  readRows,
  queryCellsWithMetadata,
} from "luovell-typescript";
import { all, unzip, zip } from "./helpers.mjs";
import { wordFixture } from "./fixtures.mjs";
import { parse, elements } from "../dist/xml.js";

test("bigint parameters fill whole and embedded template cells exactly", async () => {
  const source = await writeXlsx([["{{id}}", "ID {{id}}"]]);
  const data = await fillTemplate(source, { id: 9007199254740993n });
  assert.deepEqual(await all(readRows(data)), [["9007199254740993", "ID 9007199254740993"]]);
});

test("repeat Excel rows, preserve scalar types and styles, expand horizontal merges and formulas", async () => {
  const source = await writeXlsx(
    [
      ["Report for {{person.name}}", null, null],
      [
        "{{items.name}}",
        null,
        { value: "{{items.price}}", format: "0.00", bold: true },
        { formula: "C2*2", value: 40 },
      ],
      ["Total", null, "$=SUM(C{{$enumrowstart}}:C{{$enumrowend}})"],
    ],
    { merges: ["A2:B2"], autoFilter: true },
  );
  const result = await fillTemplate(
    source,
    {
      person: { name: "R & D" },
      items: [
        { name: "=4+5", price: 20 },
        { name: "Lamp", price: 9.75 },
      ],
    },
    { strict: true },
  );
  const rows = await all(readRows(result));
  assert.equal(rows[0][0], "Report for R & D");
  assert.deepEqual(rows[1], ["=4+5", null, 20, 40]);
  assert.deepEqual(rows[2], ["Lamp", null, 9.75, null]);
  const cells = await all(queryCellsWithMetadata(result));
  const cell = (ref) => cells.find((c) => c.address === ref);
  assert.equal(cell("D3").formula, "C3*2");
  assert.equal(cell("C4").formula, "SUM(C2:C3)");
  assert.equal(cell("C3").format, "0.00");
  assert.equal(cell("C3").bold, true);
  assert.equal(cell("A2").formula, undefined);
  const xml = String((await unzip(result))["xl/worksheets/sheet1.xml"]);
  assert.match(xml, /autoFilter ref="A1:D4"/);
  assert.match(xml, /mergeCell ref="A3:B3"/);
});
test("empty collections, missing keys, values across sheets and independent nested data", async () => {
  const source = await writeWorkbook([
    { rows: [["{{missing}}"], ["{{orders.items.id}}"], ["{{active}}", "{{date}}", "{{zero}}"]] },
    { rows: [["{{orders.id}}"]] },
  ]);
  const date = new Date("2025-04-01T22:05:00Z");
  const data = { orders: { items: [], id: 2 }, active: false, date, zero: 0 };
  const result = await fillTemplate(source, data);
  assert.deepEqual(await all(readRows(result)), [[null], [false, date, 0]]);
  assert.deepEqual(await all(readRows(result, { sheetName: "Sheet2" })), [[2]]);
  await assert.rejects(
    fillTemplate(source, data, { strict: true }),
    /Missing template parameter missing/,
  );
  const two = await writeXlsx([["{{first.x}}", "{{second.y}}"]]);
  await assert.rejects(fillTemplate(two, { first: [], second: [] }), /one collection/);
});
test("Word resolves split runs, newlines, repeated table rows and headers while preserving resources", async () => {
  const template = await wordFixture();
  const data = {
    person: { name: "A & B <team>\nline 2" },
    items: [
      { title: "One", n: 0 },
      { title: "Two", n: 42 },
    ],
    day: "Friday",
  };
  const parts = await unzip(await fillTemplate(template, data, { strict: true }));
  const xml = String(parts["word/document.xml"]);
  const doc = parse(xml);
  assert.deepEqual(
    elements(doc, "tr").map((tr) => tr.textContent),
    ["One0", "Two42"],
  );
  assert.equal(elements(doc, "p")[0].textContent, "Hello A & B <team>line 2! Friday");
  assert.equal(elements(doc, "br").length, 1);
  assert.equal(elements(doc, "b").length, 1);
  assert.match(xml, /A &amp; B &lt;team&gt;/);
  assert.match(String(parts["word/header1.xml"]), /Friday/);
  assert.equal(String(parts["word/media/extra.bin"]), "unchanged");
  assert.doesNotMatch(xml, /\{\{/);
});
test("Word foreach in a nested table binding, no inherited property lookup or recursive evaluation", async () => {
  const src = await wordFixture(
    "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>{{teams.name}} {{foreach{{teams.members.name}}endforeach}}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
  );
  const data = {
    day: "Monday",
    teams: [
      { name: "A", members: [{ name: "1" }, { name: "2" }] },
      { name: "B", members: [{ name: "{{day}}" }] },
    ],
  };
  const doc = parse(String((await unzip(await fillTemplate(src, data)))["word/document.xml"]));
  assert.deepEqual(
    elements(doc, "tr").map((tr) => tr.textContent),
    ["A 12", "B {{day}}"],
  );
  const template = await writeXlsx([["{{constructor.name}}"]]);
  await assert.rejects(fillTemplate(template, {}, { strict: true }), /Missing template/);
});
test("bad XML and unrelated ZIP files reject", async () => {
  const file = await zip({ "word/document.xml": "<!DOCTYPE doc><doc/>" });
  await assert.rejects(fillTemplate(file, {}), /DOCTYPE/);
  await assert.rejects(
    fillTemplate(await zip({ "other.xml": "<other/>" }), {}),
    /Missing Office part/,
  );
});
