import { test } from "node:test";
import { once } from "node:events";
import assert from "node:assert/strict";
import { Readable, Writable } from "node:stream";
import { readFile, readdir, writeFile } from "node:fs/promises";
import { dirname } from "node:path";
import {
  columnName,
  columnNumber,
  position,
  query,
  queryCellsWithMetadata,
  readRows,
  getColumnNames,
  getSheetNames,
  getSheets,
  writeXlsx,
  writeWorkbook,
  saveAs,
  saveWorkbook,
  workbookStream,
} from "luovell-typescript";
import { all, temp, unzip, zip } from "./helpers.mjs";

test("A1 bounds and absolute addresses", () => {
  for (const n of [1, 26, 27, 52, 702, 703, 16384])
    assert.equal(columnNumber(columnName(n).toLowerCase()), n);
  assert.deepEqual(position("$XFD$1048576"), { column: 16384, row: 1048576 });
  for (const invalid of ["A0", "$1", "A1048577", "XFE1", "a1:b2"])
    assert.throws(() => position(invalid), RangeError);
  for (const invalid of [0, -1, 1.5, 16385]) assert.throws(() => columnName(invalid), RangeError);
});

test("round trips multi-sheet values, metadata and visibility", async () => {
  const date = new Date("2025-05-17T04:05:06.789Z");
  const special = '  A & B <tag>\\ " € 🍐\r\n_x005F_\u0001';
  const data = await writeWorkbook([
    { sheetName: "Hidden", hidden: true, rows: [["hidden"]] },
    {
      sheetName: "R & D",
      rows: [
        [special, null, false, 0, -2.5, date, "=1+1", null],
        [
          { formula: "=E1*2", value: -5, format: "0.00", bold: true, color: "#09af3c" },
          { formula: "COUNT(A1:B1)" },
          { formula: '"yes"', value: "yes" },
        ],
      ],
      freezeRows: 1,
      freezeColumns: 2,
      autoFilter: true,
    },
  ]);
  assert.deepEqual(await getSheetNames(data), ["Hidden", "R & D"]);
  assert.deepEqual(await getSheets(data), [
    { name: "Hidden", state: "hidden", active: false },
    { name: "R & D", state: "visible", active: true },
  ]);
  const opts = { sheetName: "r & d" };
  assert.deepEqual(await all(readRows(data, opts)), [
    [special, null, false, 0, -2.5, date, "=1+1", null],
    [-5, null, "yes"],
  ]);
  const cells = await all(
    queryCellsWithMetadata(data, { ...opts, startCell: "A2", endCell: "B2" }),
  );
  assert.deepEqual(cells[0], {
    row: 2,
    column: 1,
    address: "A2",
    value: -5,
    formula: "E1*2",
    format: "0.00",
    bold: true,
    color: "#09AF3C",
  });
  assert.equal(cells[1].formula, "COUNT(A1:B1)");
  const parts = await unzip(data);
  const xml = String(parts["xl/worksheets/sheet2.xml"]);
  assert.match(xml, /topLeftCell="C2"/);
  assert.match(xml, /autoFilter ref="A1:H2"/);
  await assert.rejects(all(readRows(data, { sheetName: "No such sheet" })), /Unknown worksheet/);
});

test("SQL bigint identifiers stay exact as text in workbook cells", async () => {
  async function* rows() {
    yield { id: 9007199254740993n, parent: null };
    yield { id: 0n, parent: { value: -9223372036854775808n, bold: true } };
  }
  const data = await writeXlsx(rows());
  assert.deepEqual(await all(query(data, { hasHeaderRow: true })), [
    { id: "9007199254740993", parent: null },
    { id: "0", parent: "-9223372036854775808" },
  ]);
  const cell = (await all(queryCellsWithMetadata(data))).find((c) => c.address === "B3");
  assert.equal(cell.bold, true);
});

test("both spreadsheet epochs round trip the 1900 boundary and milliseconds", async () => {
  for (const date1904 of [true, false]) {
    const row = [
      "1900-01-01",
      "1900-02-28",
      "1900-03-01",
      "1904-01-01",
      "2025-10-02T15:00:01.012Z",
    ].map((d) => new Date(d));
    const data = await writeXlsx([row], { date1904 });
    assert.deepEqual(await all(readRows(data)), [row]);
    const xml = String((await unzip(data))["xl/worksheets/sheet1.xml"]);
    assert.match(xml, date1904 ? /<v>0<\/v>/ : /<v>61<\/v>/);
  }
});

test("query keys, header collisions, paging, conversion, empty rows and offsets", async () => {
  const data = await writeXlsx([
    ["notes"],
    ["-", "Id", "Id", "__proto__"],
    [null, 1, "a", "x"],
    [],
    [null, 2, "b", "y"],
    [null, 3, "c", "z"],
  ]);
  const opts = { startCell: "B2", endCell: "D5", hasHeaderRow: true, ignoreEmptyRows: true };
  assert.deepEqual(await getColumnNames(data, opts), ["Id", "Id_2", "__proto__"]);
  const rows = await all(query(data, opts));
  assert.equal(Object.getPrototypeOf(rows[0]), Object.prototype);
  assert.equal(rows[1].__proto__, "y");
  assert.deepEqual(
    await all(query(data, { ...opts, skip: 1, limit: 1, map: (r, i) => [r.Id, r.Id_2, i] })),
    [[2, "b", 0]],
  );
  assert.deepEqual(await all(query(data, { startCell: "B3", endCell: "C3" })), [{ B: 1, C: "a" }]);
  assert.deepEqual(await all(readRows(data, { limit: 0 })), []);
  await assert.rejects(all(query(data, { startCell: "D4", endCell: "C4" })), RangeError);
  await assert.rejects(all(query(data, { skip: -1 })), RangeError);
});
test("object columns select and rename fields, including on an empty export", async () => {
  const columns = [
    { key: "id", header: "Code", width: 18 },
    { key: "flag", hidden: true },
  ];
  assert.deepEqual(await all(readRows(await writeXlsx([], { columns }))), [["Code", "flag"]]);
  const result = await writeXlsx([{ flag: false, id: 5, skip: 9 }, { id: 6 }], { columns });
  assert.deepEqual(await all(readRows(result)), [
    ["Code", "flag"],
    [5, false],
    [6, null],
  ]);
  assert.match(String((await unzip(result))["xl/worksheets/sheet1.xml"]), /width="18".*hidden="1"/);
});
test("named queries preserve later cells beyond a short header", async () => {
  const data = await writeXlsx([["B"], [1, 2, 3], [4]]);
  const rows = await all(query(data, { hasHeaderRow: true }));
  assert.deepEqual(rows, [
    { B: 1, B_2: 2, C: 3 },
    { B: 4, B_2: null, C: null },
  ]);
});
test("fill merged values across sparse and trailing rows", async () => {
  const data = await writeXlsx([["group", null, 2], [], ["next"]], { merges: ["A1:B2", "C1:C4"] });
  assert.deepEqual(await all(readRows(data, { fillMergedCells: true })), [
    ["group", "group", 2],
    ["group", "group", 2],
    ["next", null, 2],
    [null, null, 2],
  ]);
  assert.deepEqual(
    await all(readRows(data, { startCell: "B2", endCell: "C2", fillMergedCells: true })),
    [["group", 2]],
  );
});
test("reads rich shared strings with a disk or memory cache, prefixed XML and BOM", async () => {
  const parts = await unzip(await writeXlsx([["placeholder"]]));
  const dir = "xl/_rels/workbook.xml.rels";
  parts[dir] = String(parts[dir]).replace(
    "</Relationships>",
    '<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="/xl/strings.xml"/></Relationships>',
  );
  parts["xl/workbook.xml"] = "\uFEFF" + parts["xl/workbook.xml"];
  parts["xl/strings.xml"] =
    "<sst><si><r><t>α &amp; </t></r><rPh><t>skip</t></rPh><r><t>β</t></r></si><si><t/></si><si><t>pear 🍐</t></si></sst>";
  parts["xl/worksheets/sheet1.xml"] =
    '<x:worksheet xmlns:x="urn:x"><x:sheetData><x:row r="4"><x:c r="C4" t="s"><x:v>2</x:v></x:c><x:c t="s"><x:v>0</x:v></x:c><x:c t="s"><x:v>1</x:v></x:c></x:row></x:sheetData></x:worksheet>';
  const data = await zip(parts);
  for (const sharedStringCacheSize of [Infinity, 0]) {
    const input = Readable.from([data.subarray(0, 32), data.subarray(32)]);
    assert.deepEqual(await all(readRows(input, { sharedStringCacheSize })), [
      [null, null, "pear 🍐", "α & β", ""],
    ]);
  }
});

test("readable workbooks stay lazy, stream in order and honor cancellation", async () => {
  let count = 0,
    closed = false;
  async function* records() {
    try {
      while (count < 100000) yield [++count, "row ".repeat(60)];
    } finally {
      closed = true;
    }
  }
  const stream = workbookStream([{ rows: records() }], { compressionLevel: 0 });
  assert.equal(count, 0);
  const ended = once(stream, "close");
  for await (const chunk of stream) {
    assert.ok(chunk.length);
    break;
  }
  await ended.catch((error) => assert.equal(error.name, "AbortError"));
  await new Promise((resolve) => setImmediate(resolve));
  assert.ok(count < 100000);
  assert.ok(closed || count === 0);
});
test("paths and streams commit complete files and propagate producer or sink errors", async (t) => {
  const path = await temp(t);
  const file = path("report.xlsx");
  await writeFile(file, "keep");
  async function* broken() {
    yield ["ok"];
    throw new Error("source failed");
  }
  await assert.rejects(saveAs(file, broken()), /source failed/);
  await assert.rejects(saveAs(file, [[NaN]]), /finite/);
  assert.equal(await readFile(file, "utf8"), "keep");
  assert.deepEqual(await readdir(dirname(file)), ["report.xlsx"]);
  const sink = new Writable({
    write(_data, _encoding, cb) {
      cb(new Error("sink failed"));
    },
  });
  await assert.rejects(saveAs(sink, [[1]]), /sink failed/);
  await saveWorkbook(file, [{ rows: [[5, "hi"]] }]);
  assert.deepEqual(await all(readRows(file)), [[5, "hi"]]);
});
test("malformed files and invalid workbook definitions fail clearly", async () => {
  await assert.rejects(getSheets(Buffer.from("oops")), /zip|end of central|file size/i);
  assert.throws(() => writeWorkbook([]), /visible/);
  assert.throws(
    () =>
      writeWorkbook([
        { sheetName: "X", rows: [] },
        { sheetName: "x", rows: [] },
      ]),
    /duplicate/,
  );
  assert.throws(() => writeXlsx([], { sheetName: "a/b" }), /Invalid/);
  await assert.rejects(writeXlsx([["a".repeat(32768)]]), /32767/);
  await assert.rejects(writeXlsx([[new Date(NaN)]]), /date/);
  await assert.rejects(writeXlsx([[{ formula: " = ".trim() }]]), /formula/);
});
