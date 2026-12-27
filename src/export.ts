import { Readable } from "node:stream";
import { zipStream, type Part } from "./archive.js";
import {
  asCell,
  columnName,
  maxColumn,
  maxRow,
  range,
  tabulate,
  type CellValue,
  type Layout,
  type Rows,
} from "./cells.js";
import { csvStream, type CsvExportOptions } from "./csv.js";
import { batch, bytes, formatOf, save, type Output, type SpreadsheetFormat } from "./io.js";
import { cellData, Styles } from "./styles.js";
import { declaration, escape, ns, relNS } from "./xml.js";

export interface SheetOptions extends Layout {
  sheetName?: string;
  freezeRows?: number;
  freezeColumns?: number;
  autoFilter?: boolean;
  merges?: readonly string[];
  hidden?: boolean;
}
export interface Sheet extends SheetOptions {
  rows: Rows;
}
export interface WorkbookOptions {
  compressionLevel?: number;
  date1904?: boolean;
}
export interface ExportOptions extends CsvExportOptions, SheetOptions, WorkbookOptions {
  format?: SpreadsheetFormat;
}

const packageNS = "http://schemas.openxmlformats.org/package/2006";
function relationships(parts: [string, string][]) {
  return (
    declaration +
    `<Relationships xmlns="${packageNS}/relationships">` +
    parts
      .map(
        ([type, path], i) =>
          `<Relationship Id="rId${i + 1}" Type="${relNS}/${type}" Target="${path}"/>`,
      )
      .join("") +
    "</Relationships>"
  );
}
function worksheetStart(sheet: Sheet) {
  const x = sheet.freezeColumns ?? 0,
    y = sheet.freezeRows ?? 0;
  if (
    !Number.isInteger(x) ||
    x < 0 ||
    x >= maxColumn ||
    !Number.isInteger(y) ||
    y < 0 ||
    y >= maxRow
  )
    throw new RangeError("Invalid frozen pane");
  let xml = declaration + `<worksheet xmlns="${ns}">`;
  if (x || y)
    xml += `<sheetViews><sheetView workbookViewId="0"><pane xSplit="${x}" ySplit="${y}" topLeftCell="${columnName(x + 1)}${y + 1}" activePane="${x && y ? "bottomRight" : x ? "topRight" : "bottomLeft"}" state="frozen"/></sheetView></sheetViews>`;
  const cols = sheet.columns
    ?.map((col, i) => {
      if (typeof col === "string" || (!col.hidden && col.width == null)) return "";
      if (col.width != null && !(col.width > 0 && col.width <= 255))
        throw new RangeError("Invalid column width");
      return `<col min="${i + 1}" max="${i + 1}" width="${col.width ?? 12}" customWidth="1" hidden="${col.hidden ? 1 : 0}"/>`;
    })
    .join("");
  if (cols) xml += "<cols>" + cols + "</cols>";
  return xml + "<sheetData>";
}
function writeCell(
  input: CellValue,
  ref: string,
  styles: Styles,
  header: boolean,
  date1904: boolean,
  format?: string,
) {
  const cell = asCell(input);
  const basic =
    !header &&
    !format &&
    !cell.format &&
    !cell.bold &&
    !cell.color &&
    !(cell.value instanceof Date);
  const style = basic
    ? 0
    : styles.index(format && !cell.format ? { ...cell, format } : cell, header);
  const { type, text, formula } = cellData(cell, date1904);
  const content =
    type === "inlineStr"
      ? `<is><t xml:space="preserve">${escape(text)}</t></is>`
      : (formula ? `<f>${escape(formula)}</f>` : "") +
        (cell.value != null ? `<v>${escape(text)}</v>` : "");
  return `<c r="${ref}"${style ? ` s="${style}"` : ""} t="${type}">${content}</c>`;
}
async function* worksheet(sheet: Sheet, styles: Styles, date1904: boolean) {
  yield worksheetStart(sheet);
  let row = 0,
    width = 0;
  for await (const { values, header, columns } of tabulate(sheet.rows, sheet)) {
    if (++row > maxRow || values.length > maxColumn)
      throw new RangeError("Worksheet exceeds Excel dimensions");
    width = Math.max(width, values.length);
    let xml = `<row r="${row}">`;
    for (let i = 0; i < values.length; i++) {
      xml += writeCell(
        values[i],
        columnName(i + 1) + row,
        styles,
        header,
        date1904,
        header ? undefined : columns[i]?.format,
      );
    }
    yield xml + "</row>";
  }
  yield "</sheetData>";
  if (sheet.autoFilter && width && row) yield `<autoFilter ref="A1:${columnName(width)}${row}"/>`;
  if (sheet.merges?.length) {
    yield `<mergeCells count="${sheet.merges.length}">`;
    for (const ref of sheet.merges) {
      range(ref);
      yield `<mergeCell ref="${ref}"/>`;
    }
    yield "</mergeCells>";
  }
  yield "</worksheet>";
}

export function workbookStream(sheets: readonly Sheet[], options: WorkbookOptions = {}): Readable {
  const active = sheets.findIndex((sheet) => !sheet.hidden);
  if (active === -1) throw new RangeError("Provide at least one visible worksheet");
  const names = new Set<string>(),
    styles = new Styles();
  const parts = new Map<string, Part>();
  const rels: [string, string][] = [];
  let workbook =
    declaration +
    `<workbook xmlns="${ns}" xmlns:r="${relNS}"><workbookPr date1904="${options.date1904 ? 1 : 0}"/><bookViews><workbookView activeTab="${active}"/></bookViews><sheets>`;
  let types =
    declaration +
    `<Types xmlns="${packageNS}/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>`;
  const override = (file: string, kind: string) =>
    `<Override PartName="/xl/${file}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${kind}+xml"/>`;
  types += override("workbook.xml", "sheet.main") + override("styles.xml", "styles");
  for (const [index, sheet] of sheets.entries()) {
    const id = index + 1,
      name = sheet.sheetName ?? "Sheet" + id;
    if (
      !name.trim() ||
      name.length > 31 ||
      /[\u0000-\u001f\\/?*:[\]]|^'|'$/.test(name) ||
      names.has(name.toLowerCase())
    )
      throw new RangeError("Invalid or duplicate worksheet name " + name);
    if ((sheet.columns?.length ?? 0) > maxColumn) throw new RangeError("Too many Excel columns");
    names.add(name.toLowerCase());
    workbook += `<sheet name="${escape(name)}" sheetId="${id}" state="${sheet.hidden ? "hidden" : "visible"}" r:id="rId${id}"/>`;
    const file = `worksheets/sheet${id}.xml`;
    types += override(file, "worksheet");
    rels.push(["worksheet", file]);
    parts.set("xl/" + file, () =>
      Readable.from(batch(worksheet(sheet, styles, !!options.date1904)), { objectMode: false }),
    );
  }
  rels.push(["styles", "styles.xml"]);
  parts.set("xl/styles.xml", () => styles.xml());
  parts.set("xl/workbook.xml", workbook + '</sheets><calcPr fullCalcOnLoad="1"/></workbook>');
  parts.set("xl/_rels/workbook.xml.rels", relationships(rels));
  parts.set("_rels/.rels", relationships([["officeDocument", "xl/workbook.xml"]]));
  parts.set("[Content_Types].xml", types + "</Types>");
  return zipStream(parts, options.compressionLevel);
}
export function writeWorkbook(sheets: readonly Sheet[], options?: WorkbookOptions) {
  return bytes(workbookStream(sheets, options));
}
export function saveWorkbook(output: Output, sheets: readonly Sheet[], options?: WorkbookOptions) {
  return save(output, workbookStream(sheets, options));
}
export function writeXlsx(rows: Rows, options: SheetOptions & WorkbookOptions = {}) {
  return writeWorkbook([{ ...options, rows }], options);
}
export function saveAs(output: Output, rows: Rows, options: ExportOptions = {}) {
  return formatOf(output, options.format) === "csv"
    ? save(output, csvStream(rows, options))
    : saveWorkbook(output, [{ ...options, rows }], options);
}
