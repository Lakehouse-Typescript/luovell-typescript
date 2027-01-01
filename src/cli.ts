#!/usr/bin/env node
import { createRequire } from "node:module";
import { once } from "node:events";
import { readFile } from "node:fs/promises";
import { extname } from "node:path";
import { parseArgs } from "node:util";
import {
  convertToPdf,
  getSheets,
  query,
  readRows,
  saveAs,
  saveAsByTemplate,
  type QueryOptions,
  type PdfOptions,
} from "./index.js";

const usage = `Usage: luovell <command> [options]

Stream spreadsheets and fill Office templates.

  -h, --help  Show this help
  --version   Print the installed version

Examples:

  luovell sheets book.xlsx
  luovell query input.xlsx [--header] [--sheet NAME] [--start B2] [--end F80]
  luovell convert input.csv output.xlsx [--separator ';']
  luovell convert input.xlsx output.csv [--sheet NAME]
  luovell fill template.docx data.json output.docx [--strict]
  luovell fill template.xlsx data.json output.xlsx [--strict]
  luovell pdf input.xlsx output.pdf [--sheet NAME] [--landscape] [--font FILE]

Query prints one JSON object per line. Use --skip N, --limit N and --ignore-empty
to page through results. Use --merged to expand merged cells. PDF accepts XLSX,
CSV, DOCX and PPTX. Use --no-header for tables whose first row is data.`;

async function main() {
  const {
    values: v,
    positionals: [command, ...args],
  } = parseArgs({
    allowPositionals: true,
    options: {
      help: { type: "boolean", short: "h" },
      version: { type: "boolean" },
      header: { type: "boolean" },
      "no-header": { type: "boolean" },
      sheet: { type: "string" },
      separator: { type: "string" },
      start: { type: "string" },
      end: { type: "string" },
      skip: { type: "string" },
      limit: { type: "string" },
      "ignore-empty": { type: "boolean" },
      merged: { type: "boolean" },
      strict: { type: "boolean" },
      landscape: { type: "boolean" },
      font: { type: "string" },
      bom: { type: "boolean" },
    },
  });
  if (v.version) return console.log(createRequire(import.meta.url)("../package.json").version);
  if (v.help || !command || command === "help") {
    console.log(usage);
    return;
  }
  const [input, target, output] = args;
  function requireArgs(n: number) {
    if (args.length !== n)
      throw new Error(`${command} expects ${n} path${n === 1 ? "" : "s"}. See luovell --help.`);
  }
  const opts: QueryOptions = {};
  if (v.header) opts.hasHeaderRow = true;
  if (v.sheet) opts.sheetName = v.sheet;
  if (v.start) opts.startCell = v.start;
  if (v.end) opts.endCell = v.end;
  if (v.separator !== undefined) opts.separator = v.separator === "\\t" ? "\t" : v.separator;
  if (v.skip !== undefined) opts.skip = Number(v.skip);
  if (v.limit !== undefined) opts.limit = Number(v.limit);
  if (v.merged) opts.fillMergedCells = true;
  if (v["ignore-empty"]) opts.ignoreEmptyRows = true;

  switch (command) {
    case "sheets":
      requireArgs(1);
      console.log(JSON.stringify(await getSheets(input), null, 2));
      break;
    case "query":
      requireArgs(1);
      for await (const row of query(input, opts)) {
        if (!process.stdout.write(JSON.stringify(row) + "\n")) await once(process.stdout, "drain");
      }
      break;
    case "convert": {
      requireArgs(2);
      const from = extname(input).toLowerCase(),
        to = extname(target).toLowerCase();
      if (!((from === ".csv" && to === ".xlsx") || (from === ".xlsx" && to === ".csv")))
        throw new Error("Convert between .csv and .xlsx. Use luovell pdf for PDF export.");
      await saveAs(target, v.header ? query(input, opts) : readRows(input, opts), {
        separator: opts.separator ?? ",",
        bom: !!v.bom,
        ...(to === ".xlsx" && v.sheet ? { sheetName: v.sheet } : {}),
      });
      break;
    }
    case "fill": {
      requireArgs(3);
      const ext = extname(input).toLowerCase();
      if (![".docx", ".xlsx"].includes(ext) || extname(output).toLowerCase() !== ext)
        throw new Error("Use matching DOCX or XLSX template and output extensions");
      const data = JSON.parse(await readFile(target, "utf8"));
      if (!data || typeof data !== "object" || Array.isArray(data))
        throw new Error("Template data must be a JSON object");
      await saveAsByTemplate(output, input, data, { strict: !!v.strict });
      break;
    }
    case "pdf": {
      requireArgs(2);
      if (extname(target).toLowerCase() !== ".pdf") throw new Error("Expected a .pdf output path");
      const options: PdfOptions = { landscape: !!v.landscape, headerRow: !v["no-header"] };
      if (v.sheet) options.sheetName = v.sheet;
      if (v.font) options.font = v.font;
      if (opts.separator) options.separator = opts.separator;
      await convertToPdf(input, target, options);
      break;
    }
    default:
      throw new Error("Unknown command " + command + ". See luovell --help.");
  }
}
main().catch((error: unknown) => {
  if (error instanceof Error && "code" in error && error.code === "ERR_PARSE_ARGS_UNKNOWN_OPTION") {
    const message = error.message.split(". To specify a positional argument")[0];
    console.error(`luovell: ${message}\nRun luovell --help for usage.`);
  } else {
    console.error("luovell: " + (error instanceof Error ? error.message : String(error)));
  }
  process.exitCode = 1;
});
