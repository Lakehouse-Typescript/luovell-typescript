export type { Input, Output, SpreadsheetFormat } from "./io.js";
export {
  columnName,
  columnNumber,
  position,
  type Position,
  type Cell,
  type CellValue,
  type Scalar,
  type Row,
  type Rows,
  type Column,
} from "./cells.js";
export { parseCsv, csvStream, writeCsv, type CsvOptions, type CsvExportOptions, type CsvChunk } from "./csv.js";
export { type SheetInfo } from "./workbook.js";
export type { ReadOptions, QueryOptions, RecordRow, CellInfo } from "./import.js";
export {
  workbookStream,
  writeWorkbook,
  writeXlsx,
  type ExportOptions,
  type WorkbookOptions,
  type Sheet,
  type SheetOptions,
} from "./export.js";
export type { TemplateData, TemplateOptions } from "./placeholders.js";
export type { PdfOptions, PdfBlock } from "./pdf.js";
export type { PageOptions } from "./pdf-layout.js";

import { getSheetNames, getSheets } from "./workbook.js";
import { getColumnNames, query, queryCellsWithMetadata, readRows } from "./import.js";
import { saveAs, saveWorkbook } from "./export.js";
import { fillTemplate, saveAsByTemplate } from "./template.js";
import { convertToPdf, toPdf, createPdf } from "./pdf.js";

export {
  getSheetNames,
  getSheets,
  getColumnNames,
  query,
  queryCellsWithMetadata,
  readRows,
  saveAs,
  saveWorkbook,
  fillTemplate,
  saveAsByTemplate,
  convertToPdf,
  toPdf,
  createPdf,
};

export const MiniExcel = {
  getSheetNames,
  getSheets,
  getColumnNames,
  query,
  queryCellsWithMetadata,
  readRows,
  saveAs,
  saveWorkbook,
  fillTemplate,
  saveAsByTemplate,
};
export const MiniWord = { fillTemplate, saveAsByTemplate };
export const MiniPdf = { createPdf, convertToPdf, toPdf };
