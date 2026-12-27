# luovell-typescript

Stream Excel and CSV rows, fill Excel and Word templates, and render Office documents to PDF in Node.js. This independent TypeScript implementation follows the core workflows of [Apache Luovell](https://github.com/apache/luovell). It ships as an ES module with TypeScript declarations and a `luovell` command.

[API guide](FEATURES.md) · [Inventory example](examples/report.mjs) · [Interoperability checks](reference/README.md) · [Apache 2.0](LICENSE)

## Try it locally

Use Node.js 20.19 or newer. From the checkout, run the following commands.

```sh
npm ci
npm run demo
node dist/cli.js query artifacts/inventory.xlsx --header --limit 2
```

The demo builds the package and writes an inventory workbook, CSV and PDF under `artifacts/`. The query returns **Maple desk** and **Reading lamp**, with totals of €1,560 and €540. Increase `--limit` to 3 to include **Desk tray**.

To use the package in another local project, run `npm pack` here. In the
other project, run `npm install /path/to/luovell-typescript-0.1.0.tgz` with
the path to the archive you just created. Check the local CLI with `npx luovell --help`.

## Stream a workbook

Save this example as `books.mjs` in the project where you installed the
package and run `node books.mjs`. It creates `books.xlsx` and reads the rows
back, printing `Rivers 5` and `Roads 2`.

Use an async generator when rows arrive from a database cursor or a file.
Yield one object per row and keep the column names consistent across batches.
Pass SQL identifiers as `bigint` to keep every digit. Excel workbooks, CSV
exports and template fields write these integers as decimal text. Read the
text with `BigInt(row.id)` when you need to do arithmetic with it.

```ts
import { query, saveAs } from "luovell-typescript";

async function* books() {
  yield { title: "Rivers", copies: 5 };
  yield { title: "Roads", copies: 2 };
}

await saveAs("books.xlsx", books(), {
  sheetName: "Books",
  freezeRows: 1,
  autoFilter: true,
});

for await (const row of query("books.xlsx", { hasHeaderRow: true })) {
  console.log(row.title, row.copies);
}
```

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
