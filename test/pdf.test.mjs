import assert from "node:assert/strict";
import { test } from "node:test";
import { Writable } from "node:stream";
import { readFile, writeFile } from "node:fs/promises";
import { createPdf, convertToPdf, toPdf, writeWorkbook } from "luovell-typescript";
import { wordFixture, slidesFixture } from "./fixtures.mjs";
import { temp } from "./helpers.mjs";

function pages(data) {
  assert.equal(data.subarray(0, 5).toString(), "%PDF-");
  assert.match(data.toString("latin1"), /%%EOF\s*$/);
  return data.toString("latin1").match(/\/Type \/Page\b/g)?.length;
}
test("generate PDF paragraphs, wrapped tables and explicit page breaks", async () => {
  const data = await createPdf([
    { heading: "Inventory" },
    "June",
    {
      table: [
        ["Name", "Units"],
        ["Lamp", 3],
      ],
    },
    { pageBreak: true },
    "Notes",
  ]);
  assert.equal(pages(data), 2);
  const long = await createPdf([{ table: [["Name"], ["very long text ".repeat(800)]] }]);
  assert.ok(pages(long) > 1);
});
test("sheet selection and page layout", async () => {
  const book = await writeWorkbook([
    { rows: [["Title"], ["one"]] },
    { sheetName: "Data", rows: [[2]] },
    { hidden: true, rows: [[3]] },
  ]);
  assert.equal(pages(await toPdf(book)), 2);
  assert.equal(pages(await toPdf(book, { includeHidden: true })), 3);
  const data = await toPdf(book, { sheetName: "Data", landscape: true, pageSize: "LETTER" });
  assert.equal(pages(data), 1);
  assert.match(data.toString("latin1"), /\/MediaBox \[0 0 792 612\]/);
  await assert.rejects(toPdf(book, { sheetName: "Missing" }), /Unknown worksheet/);
});
test("converts DOCX page breaks, PPTX slide order and CSV streams", async () => {
  const doc = await wordFixture(
    '<w:p><w:r><w:t>First</w:t><w:br w:type="page"/><w:t>Second</w:t></w:r></w:p>',
  );
  assert.equal(pages(await toPdf(doc)), 2);
  const slide = await toPdf(await slidesFixture());
  assert.equal(pages(slide), 1);
  assert.match(slide.toString("latin1"), /\/MediaBox \[0 0 720 540\]/);
  const rows = "Name,Units\n" + "Book,5\n".repeat(150);
  assert.ok(pages(await toPdf(Buffer.from(rows), { format: "csv" })) >= 5);
});
test("failures reach callers and leave existing PDFs in place", async (t) => {
  const path = await temp(t),
    output = path("report.pdf");
  await writeFile(output, "original");
  await assert.rejects(convertToPdf(Buffer.from("bad"), output));
  assert.equal(await readFile(output, "utf8"), "original");
  const sink = new Writable({
    write(_data, _encoding, cb) {
      cb(new Error("disk full"));
    },
  });
  await assert.rejects(convertToPdf(await slidesFixture(), sink), /disk full/);
  await assert.rejects(createPdf(["Hello"], { margin: -1 }), /margin/);
});
