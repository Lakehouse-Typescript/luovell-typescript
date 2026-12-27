import { Archive } from "./archive.js";
import { display, type Scalar } from "./cells.js";
import { readRows, worksheetRows, rowValues } from "./import.js";
import { bytes, save, type Input, type Output } from "./io.js";
import { renderSlides, renderWord } from "./office-pdf.js";
import { Layout, type PageOptions } from "./pdf-layout.js";
import { selectSheet, workbookInfo } from "./workbook.js";

export interface PdfOptions extends PageOptions {
  sheetName?: string;
  includeHidden?: boolean;
  format?: "csv" | "xlsx" | "docx" | "pptx";
  separator?: string;
}
export type PdfBlock =
  string | { heading: string } | { table: readonly (readonly Scalar[])[] } | { pageBreak: true };

async function produce(
  options: PageOptions,
  draw: (layout: Layout) => Promise<void>,
  output?: Output,
) {
  const { default: PDFDocument } = await import("pdfkit");
  const doc = new PDFDocument({
    autoFirstPage: false,
    margin: options.margin ?? 40,
    size: options.pageSize ?? "A4",
    layout: options.landscape ? "landscape" : "portrait",
  });
  const target = output === undefined ? bytes(doc) : save(output, doc);
  async function generate() {
    try {
      await draw(new Layout(doc, options));
      doc.end();
    } catch (error) {
      doc.destroy(error as Error);
    }
  }
  const [result] = await Promise.all([target, generate()]);
  return result;
}

export async function createPdf(
  blocks: readonly PdfBlock[],
  options: PageOptions = {},
): Promise<Buffer> {
  return (await produce(options, async (layout) => {
    layout.page();
    for (const block of blocks) {
      if (typeof block === "string") layout.paragraph(block);
      else if ("heading" in block) layout.paragraph(block.heading, 20, true);
      else if ("table" in block) await layout.table(block.table.map((row) => [...row]));
      else layout.page();
    }
  }))!;
}

async function office(input: Input, layout: Layout, options: PdfOptions) {
  if (
    options.format === "csv" ||
    (!options.format && typeof input === "string" && /\.csv$/i.test(input))
  ) {
    layout.page();
    await layout.table(readRows(input, { format: "csv", separator: options.separator ?? "," }));
    return;
  }
  const archive = await Archive.open(input);
  try {
    const part = await archive.mainPart("xl/workbook.xml");
    if (part.endsWith("/document.xml")) return await renderWord(archive, part, layout);
    if (part.endsWith("/presentation.xml")) return await renderSlides(archive, part, layout);
    const book = await workbookInfo(archive);
    const sheets =
      options.sheetName !== undefined
        ? [selectSheet(book, options.sheetName)]
        : book.sheets.filter((s) => s.state === "visible" || options.includeHidden);
    if (!sheets.length) throw new Error("No visible worksheets");
    for (const sheet of sheets) {
      layout.page();
      layout.paragraph(sheet.name, 18, true);
      async function* rows() {
        for await (const { cells } of worksheetRows(archive, book, { sheetName: sheet.name })) {
          const values = rowValues(cells);
          for (const { column, formula, value, format } of cells) {
            if (value === null && formula) values[column - 1] = "=" + formula;
            if (typeof value === "number" && format) {
              const match = /^(#,##)?0(?:\.(0{1,20}))?(%)?$/.exec(format);
              if (match) {
                const digits = match[2]?.length ?? 0;
                values[column - 1] = value.toLocaleString("en-US", {
                  style: match[3] ? "percent" : "decimal",
                  useGrouping: !!match[1],
                  minimumFractionDigits: digits,
                  maximumFractionDigits: digits,
                });
              }
            }
            if (value instanceof Date) values[column - 1] = display(value);
          }
          yield values;
        }
      }
      await layout.table(rows());
    }
  } finally {
    await archive.close();
  }
}

export async function toPdf(input: Input, options: PdfOptions = {}): Promise<Buffer> {
  return (await produce(options, (layout) => office(input, layout, options)))!;
}
export async function convertToPdf(
  input: Input,
  output: Output,
  options: PdfOptions = {},
): Promise<void> {
  await produce(options, (layout) => office(input, layout, options), output);
}
