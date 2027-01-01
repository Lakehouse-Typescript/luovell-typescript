# Luovell workbooks, templates and commands

[Project overview](README.md) · [Quick start](README.md#quick-start) · [CLI](README.md#command-line) · [Features](FEATURES.md)

[Spreadsheet rows](#spreadsheet-rows) · [Fill a template](#fill-a-template) · [Command line](#command-line)

## Spreadsheet rows

Use an async generator when rows arrive from a database cursor or a file.
Yield one object per row and keep the column names consistent across batches.
Pass SQL identifiers as `bigint` to keep every digit. Excel workbooks, CSV
exports and template fields write these integers as decimal text. Read the
text with `BigInt(row.id)` when you need to do arithmetic with it.

[Stream a workbook](README.md#stream-a-workbook) shows a complete round trip.

`query` uses column letters by default. Set `hasHeaderRow` to read records by name, or use `readRows` for arrays. The input can be a path, bytes or an async stream. A path selects its format from its extension. Pass `{ format: "csv" }` for CSV bytes or streams.

## Fill a template

In a Word document or Excel cell, write `{{customer.name}}`. Place `{{items.title}}` and `{{items.quantity}}` in the same table row or worksheet row. The row repeats once per item.

```ts
import { saveAsByTemplate, convertToPdf } from "luovell-typescript";

await saveAsByTemplate("order.docx", "template.docx", {
  customer: { name: "River Library" },
  items: [
    { title: "Rivers", quantity: 5 },
    { title: "Roads", quantity: 2 },
  ],
}, { strict: true });

await convertToPdf("order.docx", "order.pdf");
```

The in-process PDF renderer lays out spreadsheet tables, Word text and tables, and basic PowerPoint slides. The [format guide](FEATURES.md#pdf) describes page layout, font selection and rendering scope.

## Command line

```sh
luovell sheets inventory.xlsx
luovell query inventory.xlsx --sheet Inventory --header --start A1 --limit 5
luovell convert inventory.xlsx inventory.csv
luovell convert inventory.csv report.xlsx --header
luovell fill template.docx order.json order.docx --strict
luovell pdf inventory.xlsx inventory.pdf --landscape
```

In a checkout, use `node dist/cli.js` in place of `luovell`. Query output is newline-delimited JSON. Run `luovell --help` for the available flags.

## Development

| Command | Local check |
| --- | --- |
| `npm test` | Compile, check declarations and examples, exercise the library and CLI |
| `npm run test:package` | Pack, install in a temporary consumer, compile and run the typed example |
| `npm run test:interop` | Check upstream fixtures with independent readers using the [reference setup](reference/README.md) |
| `npm run bench -- 100000` | Write, read and verify ten unique strings per row in both XLSX and CSV |
