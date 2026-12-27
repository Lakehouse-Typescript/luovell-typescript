import { test } from "node:test";
import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { readFile, writeFile } from "node:fs/promises";
import { temp } from "./helpers.mjs";
import { saveAs } from "luovell-typescript";

const run = async (...args) =>
  (await promisify(execFile)(process.execPath, ["dist/cli.js", ...args])).stdout;
test("CLI streams CSV through Excel and back, queries, fills and exports PDF", async (t) => {
  const path = await temp(t);
  await writeFile(path("names.csv"), 'id;name\r\n001;Dog\r\n002;"Cat; Kitten"\r\n');
  await run(
    "convert",
    path("names.csv"),
    path("names.xlsx"),
    "--separator",
    ";",
    "--sheet",
    "Names",
  );
  assert.deepEqual(JSON.parse(await run("sheets", path("names.xlsx"))), [
    { name: "Names", state: "visible", active: true },
  ]);
  assert.deepEqual(
    JSON.parse(await run("query", path("names.xlsx"), "--header", "--skip", "1", "--limit", "1")),
    { id: "002", name: "Cat; Kitten" },
  );
  await run("convert", path("names.xlsx"), path("copy.csv"), "--separator", ";");
  assert.deepEqual(await readFile(path("names.csv")), await readFile(path("copy.csv")));
  await saveAs(path("template.xlsx"), [["{{title}}"]]);
  await writeFile(path("data.json"), '{"title":"Hello"}');
  await run("fill", path("template.xlsx"), path("data.json"), path("output.xlsx"), "--strict");
  assert.deepEqual(JSON.parse(await run("query", path("output.xlsx"))), { A: "Hello" });
  await run("pdf", path("output.xlsx"), path("output.pdf"));
  assert.match((await readFile(path("output.pdf"))).toString("latin1"), /^%PDF-/);
});
test("CLI validates commands and file types", async () => {
  assert.match(await run("--help"), /luovell query/);
  await assert.rejects(run("fill", "a.docx", "b.json", "c.xlsx"), /matching DOCX/);
  await assert.rejects(run("pdf", "a.xlsx", "a.xlsx"), /output path/);
  await assert.rejects(run("convert", "a.csv", "a.csv"), /Convert between/);
  await assert.rejects(run("query"), /expects 1 path/);
});
