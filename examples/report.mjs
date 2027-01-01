// Run `npm run demo` from the repository root.

import { mkdir } from "node:fs/promises";
import { join } from "node:path";
import { convertToPdf, query, saveAs, saveWorkbook } from "luovell-typescript";

const out = process.argv[2] ?? "artifacts";
await mkdir(out, { recursive: true });
const file = join(out, "inventory.xlsx");
const items = [
  { item: "Maple desk", count: 8, price: 195 },
  { item: "Reading lamp", count: 12, price: 45 },
  { item: "Desk tray", count: 20, price: 18.5 },
];
const rows = items.map((item, i) => ({
  ...item,
  total: { formula: `B${i + 2}*C${i + 2}`, value: item.count * item.price },
}));
await saveWorkbook(file, [
  {
    sheetName: "Inventory",
    rows,
    autoFilter: true,
    freezeRows: 1,
    columns: [
      { key: "item", header: "Product", width: 26 },
      { key: "count", header: "Units", width: 12 },
      { key: "price", header: "Price (EUR)", width: 17, format: "0.00" },
      { key: "total", header: "Total (EUR)", width: 17, format: "0.00" },
    ],
  },
]);
await saveAs(join(out, "inventory.csv"), query(file, { hasHeaderRow: true }));
await convertToPdf(file, join(out, "inventory.pdf"));
for await (const row of query(file, { hasHeaderRow: true })) console.log(row);
