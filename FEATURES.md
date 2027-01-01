# API guide

[Project overview](README.md) · [Quick start](README.md#quick-start) · [CLI](README.md#command-line) · [Guide](GUIDE.md)

[Spreadsheet input](#spreadsheet-input) · [Spreadsheet output](#spreadsheet-output) · [Templates](#templates) · [PDF](#pdf) · [Resource handling](#resource-handling)

[Working example](examples/report.mjs) · [Reference checks](reference/README.md)

All imports come from `luovell-typescript`. The module exposes named functions and the grouped `MiniExcel`, `MiniWord` and `MiniPdf` APIs.

## Spreadsheet input

| Function | Result |
| --- | --- |
| `readRows(input, options)` | Async iterator of arrays with `null` in gaps between cells |
| `query(input, options)` | Async iterator of records keyed by letters or header names |
| `queryCellsWithMetadata(input, options)` | Async iterator with address, one-based row and column, value, formula and available style attributes |
| `getSheets(input)` | Worksheet names, visibility and active state in workbook order |
| `getSheetNames(input)` | Worksheet names in workbook order |
| `getColumnNames(input, options)` | Names from the first selected row |
| `parseCsv(content, options)` | Async iterator over UTF-8 text, bytes or a sequence of chunks |
| `position("AA3")`, `columnName(27)`, `columnNumber("AA")` | One-based address conversion |

Use `sheetName` to select a worksheet. The first worksheet is the default. `startCell` and `endCell` define an inclusive A1 range. `ignoreEmptyRows` skips rows of nulls and empty strings. `skip` and `limit` apply to data rows, after header selection. `fillMergedCells` copies the top-left value through each merged range with an extra pass over worksheet XML.

`hasHeaderRow: true` uses the first selected row for names. Empty headers use column letters and duplicates get suffixes such as `_2`. The `map` callback receives a record and a zero-based result index.

```ts
import { query } from "luovell-typescript";

const rows = query("books.csv", {
  hasHeaderRow: true,
  separator: ";",
  map: (row, index) => ({
    index,
    title: String(row.title),
    copies: Number(row.copies),
  }),
});
for await (const book of rows) console.log(book.copies);
```

CSV fields are strings. `emptyAsNull` maps empty fields to `null`. `encoding` takes a TextDecoder label. Quotes, escaped quotes, embedded newlines, CRLF, LF, CR and an initial byte-order mark work across chunk boundaries. Use `parseCsv` for string content and `readRows` for string paths.

XLSX cells support inline and shared strings, numbers, booleans, error text, cached formula results and UTC dates in both the 1900 and 1904 systems. Excel serial 60 maps to 28 February 1900. A formula awaiting its first calculation has a `null` cached value. Use `queryCellsWithMetadata` to access the expression.

## Spreadsheet output

`saveAs(output, rows, options)` accepts an iterable or async iterable of arrays or records. The first record determines column order. Supply `columns` for a stable schema, including for an empty export. Arrays use their existing order. Records and explicitly named columns include headers by default. `header` sets this explicitly.

```ts
import { saveWorkbook } from "luovell-typescript";

await saveWorkbook("report.xlsx", [
  {
    sheetName: "Books",
    columns: [
      { key: "title", header: "Book", width: 25 },
      { key: "copies", header: "Copies", width: 12 },
      { key: "price", header: "Price", format: "0.00" },
    ],
    rows: [{ title: "Rivers", copies: 5, price: 12.5 }],
    autoFilter: true,
    freezeRows: 1,
  },
  {
    sheetName: "Summary",
    rows: [["Value", { formula: "Books!B2*Books!C2", value: 62.5, bold: true }]],
  },
]);
```

Cells accept strings, finite numbers, booleans, JavaScript dates, nulls or objects with `value`, `formula`, `format`, `bold` and `color`. Use six hexadecimal digits for RGB colors. Text starting with `=` stays text. Formula objects may include a cached result. Excel recalculates formulas when opening an exported workbook.

Sheet options include `sheetName`, `hidden`, `merges` (A1 ranges), `freezeRows`, `freezeColumns`, `autoFilter` and optional column widths, number formats or visibility. Workbook options include `date1904` and `compressionLevel` from 0 to 9. A workbook needs at least one visible sheet.

CSV uses a comma and CRLF by default. Set `separator`, `newline`, `bom` or `escapeFormulas` to customize the output. The last option adds a leading apostrophe to formula-like text for spreadsheet applications.

| Destination | XLSX | CSV |
| --- | --- | --- |
| Path or Node writable | `saveAs`, `saveWorkbook` | `saveAs` |
| Node readable | `workbookStream(sheets)` | `csvStream(rows)` |
| In-memory Buffer | `writeXlsx(rows)`, `writeWorkbook(sheets)` | `writeCsv(rows)` |

## Templates

`fillTemplate(input, data, options)` returns bytes. `saveAsByTemplate(output, input, data, options)` writes a file or writable stream. Both recognize DOCX and XLSX packages and retain other package parts such as media.

- `{{name}}` and `{{customer.name}}` resolve own properties. An absent key renders as a blank by default. Set `strict: true` to identify the key in an error message.
- An array path such as `{{items.price}}` repeats the worksheet row, Word table row or standalone Word paragraph. Use one collection per repeating row. `{{$index}}` starts at one. Empty collections produce zero rows.
- In Excel, a whole-cell placeholder retains the value type. Mixed content produces text. Row expansion adjusts worksheet dimensions, filters and merged ranges. The formula template `$=SUM(C{{$enumrowstart}}:C{{$enumrowend}})` uses the latest collection's first and last output rows. Use this syntax for totals over repeated data.
- In Word, placeholders may span runs. The replacement uses the first run's formatting. Newlines become Word line breaks. Headers, footers, footnotes and endnotes use the same syntax. A nested collection inside a table can use `{{foreach{{teams.members.name}}endforeach}}`.

Use ordinary worksheet ranges and direct cell references for row expansion. A copied formula adjusts local relative rows, including whole-row ranges. Absolute rows, quoted text, table columns and cross-sheet ranges keep their original references. A relative reference outside rows 1 through 1,048,576 becomes `#REF!`. Excel calculates copied formulas when it opens the workbook. Charts and named ranges retain their original package references. Template processing builds the edited XML parts in memory.

## PDF

`convertToPdf(input, output, options)` writes a PDF. `toPdf(input, options)` returns a Buffer. `createPdf(blocks, options)` builds a PDF directly from strings, `{ heading }`, `{ table }` and `{ pageBreak: true }` blocks.

The renderer uses PDFKit in process. It prioritizes readable text, values and tables. Use the original Office document for exact pagination, theme inheritance, charts and advanced drawing effects.

| Input | Rendering |
| --- | --- |
| XLSX | Visible worksheets in order, cached results or formula text, repeated headers and horizontal groups for wide tables. Use `sheetName` or `includeHidden` for selection. |
| CSV | Paginated tables. Set `format: "csv"` for bytes or streams. |
| DOCX | Paragraphs, headings, alignment, page breaks, tables and embedded PNG or JPEG images |
| PPTX | One page per slide in presentation order, using slide size, basic text boxes, direct RGB colors, simple table text and embedded PNG or JPEG pictures |

For paginated documents, `pageSize` accepts `A4`, `A3` and `LETTER`. `landscape` rotates the layout, `margin` is in points and `headerRow: false` treats the first table row as data. The default Helvetica fonts cover Western European text. Pass `font` and `boldFont` as font paths or bytes for additional scripts, with glyph coverage for the input language.

## Resource handling

File output goes to a temporary sibling and replaces the destination after a successful write. A provided writable is ended on completion. XLSX queries read worksheet XML incrementally. ZIP input from a non-seekable stream is staged in the system temporary directory. Shared-string XML above 5 MiB uses a disk cache with an in-memory offset index. `sharedStringCacheSize` sets the threshold in bytes. Use `0` for disk or `Infinity` for memory. Exiting a query loop releases its input and temporary files.

Buffered Office parts such as template XML, styles and images have a 64 MiB limit per part. Workbook and CSV stream exports work incrementally. The `write*` helpers collect the full result in memory. For large conversions, use `saveAs("out.csv", readRows("input.xlsx"))`.
