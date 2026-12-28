# Luovell TypeScript — Excel, CSV and PDF reports in Node.js

Stream XLSX and CSV rows, fill Excel and Word templates, and export Office documents to PDF. This independent implementation of [Apache Luovell](https://github.com/apache/luovell) includes an ES module and the `luovell` CLI.

Node.js 20.19+ · [Quick start](#quick-start) · [Features](https://github.com/Lakehouse-Typescript/luovell-typescript/blob/main/FEATURES.md) · [Guide](https://github.com/Lakehouse-Typescript/luovell-typescript/blob/main/GUIDE.md) · [Ecosystem](https://github.com/Lakehouse-Typescript/lakehouse-ecosystem-docs) · [Apache 2.0](LICENSE)

<a id="try-it-locally"></a>

## Quick start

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

Save this as `books.mjs` in the built checkout and run `node books.mjs`. The generator writes two rows to `books.xlsx`. Reading them back prints `Rivers 5` and `Roads 2`.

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

[Workbook options](GUIDE.md#spreadsheet-rows) · [Templates](GUIDE.md#fill-a-template) · [CLI](GUIDE.md#command-line) · [Interoperability checks](reference/README.md)
