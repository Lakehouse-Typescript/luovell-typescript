# Luovell TypeScript

Turn an Excel workbook into a CSV file or a PDF from Node.js. The `luovell` CLI and JavaScript module also let you stream spreadsheet rows and fill Excel and Word templates. This is an independent implementation of [Apache Luovell](https://github.com/apache/luovell).

Node.js 20.19+ · [Quick start](#quick-start) · [CLI](#command-line) · [Features](https://github.com/Lakehouse-Typescript/luovell-typescript/blob/main/FEATURES.md) · [Guide](https://github.com/Lakehouse-Typescript/luovell-typescript/blob/main/GUIDE.md) · [Ecosystem](https://github.com/Lakehouse-Typescript/lakehouse-ecosystem-docs) · [Apache 2.0](LICENSE)

<a id="try-it-locally"></a>

## Quick start

Build an inventory report, then read the first two products from the workbook. Start in the repository root.

```sh
npm ci
npm run demo
node dist/cli.js query artifacts/inventory.xlsx --header --limit 2
```

Look in `artifacts/` for `inventory.xlsx`, `inventory.csv` and `inventory.pdf`. The query returns **Maple desk** (€1,560) and **Reading lamp** (€540). Try `--limit 3` to include **Desk tray** (€370).

## Install the local build

Run `npm pack` in the repository root. In your app, install the resulting archive with `npm install /path/to/luovell-typescript-0.1.0.tgz` and check the CLI with `npx luovell --help`.

## Stream a workbook

Save this as `books.mjs` in the repository root and run `node books.mjs`. The generator writes two rows to `books.xlsx`. Reading them back prints `Rivers 5` and `Roads 2`.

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

## Command line

After `npm run build`, use `node dist/cli.js --help` for options or `node dist/cli.js --version` to check the version. The installed command is `luovell`.

After the demo, run `node dist/cli.js sheets artifacts/inventory.xlsx` to see the available sheet names. The [CSV example](https://github.com/Lakehouse-Typescript/lakehouse-ecosystem-docs/blob/main/docs/guides/independent-packages.md#check-csv-data) follows large IDs and multiline text from a spreadsheet export into a data quality check.

[Workbook options](GUIDE.md#spreadsheet-rows) · [Templates](GUIDE.md#fill-a-template) · [CLI](GUIDE.md#command-line) · [Interoperability checks](reference/README.md)
