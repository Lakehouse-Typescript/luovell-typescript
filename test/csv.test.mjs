import assert from "node:assert/strict";
import { test } from "node:test";
import { PassThrough } from "node:stream";
import { buffer } from "node:stream/consumers";
import { parseCsv, writeCsv, saveAs, readRows, query, csvStream } from "luovell-typescript";
import { all, temp } from "./helpers.mjs";

test("UTF-8 BOM, CRLF, quoted line breaks, commas, quotes and empty fields across every split", async () => {
  const rows = [
    ["name", "text", "end"],
    ["", "a,\r\nb", ""],
    ['x"y', '""', "🌙"],
    ["  spaced  ", "\r", "\n"],
  ];
  const csv = await writeCsv(rows, { bom: true });
  assert.equal(csv.subarray(0, 3).toString("hex"), "efbbbf");
  for (let i = 0; i < csv.length; i++)
    assert.deepEqual(await all(parseCsv([csv.subarray(0, i), csv.subarray(i)])), rows);
  assert.deepEqual(await all(parseCsv(Array.from(csv, (v) => Uint8Array.of(v)))), rows);
  assert.deepEqual(await all(parseCsv('a,b\r\n\r\nc,d\r""\nlast,')), [
    ["a", "b"],
    [""],
    ["c", "d"],
    [""],
    ["last", ""],
  ]);
  assert.deepEqual(await all(parseCsv("")), []);
});
test("separator, encoding, optional nulls and literal text protection", async () => {
  const rows = [["=SUM(X)", "-1", 42, -7, "a;b", '"q"', null, true]];
  const opts = { separator: ";", newline: "\n", escapeFormulas: true };
  const csv = await buffer(csvStream(rows, opts));
  assert.equal(csv.toString(), `'=SUM(X);'-1;42;-7;"a;b";"""q""";;true\n`);
  assert.deepEqual(
    await all(
      parseCsv(Buffer.from("ä;ü;", "utf16le"), {
        separator: ";",
        encoding: "utf-16le",
        emptyAsNull: true,
      }),
    ),
    [["ä", "ü", null]],
  );
});
test("bigints retain all digits with formula escaping enabled", async () => {
  const data = await writeCsv([[0n, -9007199254740993n, "-123"]], { escapeFormulas: true });
  assert.deepEqual(await all(parseCsv(data)), [["0", "-9007199254740993", "'-123"]]);
});
test("stream outputs, lazy CSV files and typed mapping", async (t) => {
  const path = await temp(t);
  const file = path("data.csv");
  const rows = [
    { id: "001", day: new Date("2024-05-01"), amount: 42.5 },
    { id: "002", day: null, amount: 5 },
  ];
  await saveAs(file, rows);
  assert.deepEqual(
    await all(query(file, { hasHeaderRow: true, limit: 1, map: (r) => [r.id, Number(r.amount)] })),
    [["001", 42.5]],
  );
  const sink = new PassThrough();
  const result = buffer(sink);
  await saveAs(sink, readRows(file), { format: "csv" });
  assert.deepEqual(await result, await writeCsv(rows));
  let closed = false;
  async function* input() {
    try {
      yield "a,b\n";
      throw new Error("read too far");
    } finally {
      closed = true;
    }
  }
  assert.deepEqual(await all(readRows(input(), { format: "csv", limit: 1 })), [["a", "b"]]);
  assert.equal(closed, true);
});
test("malformed CSV throws with a record number", async () => {
  for (const s of ['one,two\n"open', 'ok\n"a"x', 'ok\na"b'])
    await assert.rejects(all(parseCsv(s)), /record 2/);
  for (const separator of ["", "::", '"', "\r", "\n"])
    await assert.rejects(all(parseCsv("test", { separator })), RangeError);
  await assert.rejects(all(parseCsv(Uint8Array.of(255))), TypeError);
});
