import { strict as assert } from "node:assert";
import { execFileSync } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, basename } from "node:path";
import { query, readRows, saveWorkbook, saveAsByTemplate, convertToPdf } from "luovell-typescript";

const root = await mkdtemp(join(tmpdir(), "luovell-interop-"));
const path = (name) => join(root, name);
const excel = "apache/luovell/ae5cfeb441b1b70ccfeecf7d29315ea0608555f2/tests/data/xlsx/";
const word = "mini-software/MiniWord/fd6f7c5b188727ef3c8b814dd57401e17733a3b3/samples/docx/";
const slides =
  "scanny/python-pptx/278b47b1dedd5b46ee84c286e77cdfb0bf4594be/features/steps/test_files/";
const fixtures = [
  excel + "NotDuplicateSharedStrings_10x100.xlsx",
  excel + "TestTemplateBasicIEnumerableFillWithFormulas.xlsx",
  excel + "TestTemplateComplexWithNamespacePrefix.xlsx",
  word + "TestBasicFill.docx",
  word + "TestForeachInTablesDemo.docx",
  slides + "font-color.pptx",
];
async function get(file) {
  if (process.env.LUOVELL_FIXTURES)
    return readFile(join(process.env.LUOVELL_FIXTURES, basename(file)));
  const response = await fetch("https://raw.githubusercontent.com/" + file, {
    signal: AbortSignal.timeout(30000),
  });
  if (!response.ok) throw new Error(file + " returned " + response.status);
  return new Uint8Array(await response.arrayBuffer());
}

try {
  for (const file of fixtures) await writeFile(path(basename(file)), await get(file));
  for (const sharedStringCacheSize of [0, Infinity]) {
    let count = 0;
    for await (const row of query(path("NotDuplicateSharedStrings_10x100.xlsx"), {
      hasHeaderRow: true,
      sharedStringCacheSize,
    })) {
      count++;
      for (let i = 1; i <= 10; i++) assert.equal(row["Key" + i], "Key" + i + "Value" + count);
    }
    assert.equal(count, 100);
  }
  const employees = [
    { name: "R&D <one>", department: "City", salary: 4200 },
    { name: "Jack", department: "Library", salary: 6000 },
  ];
  await saveAsByTemplate(
    path("filled.xlsx"),
    path("TestTemplateBasicIEnumerableFillWithFormulas.xlsx"),
    { employees },
    { strict: true },
  );
  await saveAsByTemplate(
    path("groups.xlsx"),
    path("TestTemplateComplexWithNamespacePrefix.xlsx"),
    { title: "Groups", employees, managers: employees },
    { strict: true },
  );
  await saveAsByTemplate(
    path("filled.docx"),
    path("TestBasicFill.docx"),
    {
      Company_Name: "A & B",
      APP: "Readings",
      Name: "Smith",
      CreateDate: "Jan",
      VIP: false,
      Points: 12,
    },
    { strict: true },
  );
  await saveAsByTemplate(
    path("trips.docx"),
    path("TestForeachInTablesDemo.docx"),
    {
      TripHs: [
        {
          sDate: "January",
          eDate: "February",
          How: "Car",
          Details: [
            { Text: "Short", Value: "lake" },
            { Text: "Long", Value: "forest" },
          ],
        },
      ],
    },
    { strict: true },
  );
  await saveWorkbook(path("book.xlsx"), [
    {
      sheetName: "Events",
      freezeRows: 1,
      autoFilter: true,
      rows: [{ id: "001", date: new Date("2025-01-01"), approved: true, cost: 9.5 }],
    },
    {
      sheetName: "Total",
      rows: [["Amount"], [{ formula: "Events!D2*2", value: 19, format: "0.00" }]],
    },
  ]);
  for (const file of [
    "book.xlsx",
    "filled.docx",
    "font-color.pptx",
    "NotDuplicateSharedStrings_10x100.xlsx",
  ]) {
    await convertToPdf(path(file), path(file + ".pdf"));
  }
  execFileSync(process.env.PYTHON ?? "python3", ["reference/verify.py", root], {
    stdio: "inherit",
  });
  const actual = [];
  for await (const row of readRows(path("resaved.xlsx"), { sharedStringCacheSize: 0 }))
    actual.push(row);
  assert.deepEqual(actual, [
    ["id", "date", "approved", "cost"],
    ["001", new Date("2025-01-01"), true, 9.5],
  ]);
  console.log(
    "Upstream templates, 2,000 shared-string lookups, Excel round trip and PDF contents passed.",
  );
} finally {
  await rm(root, { recursive: true, force: true });
}
