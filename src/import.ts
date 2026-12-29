import { Archive } from "./archive.js";
import {
  columnName,
  maxColumn,
  maxRow,
  position,
  range,
  type Position,
  type Scalar,
  fromSerial,
} from "./cells.js";
import { parseCsv, type CsvOptions } from "./csv.js";
import { type Input, source, formatOf, type SpreadsheetFormat } from "./io.js";
import { decodeString, readStyles, type Style } from "./styles.js";
import { workbookInfo, selectSheet, SharedStrings, type Workbook } from "./workbook.js";
import { scan, local } from "./xml.js";

export interface ReadOptions extends CsvOptions {
  format?: SpreadsheetFormat;
  sheetName?: string;
  startCell?: string;
  endCell?: string;
  ignoreEmptyRows?: boolean;
  fillMergedCells?: boolean;
  sharedStringCacheSize?: number;
  skip?: number;
  limit?: number;
}
export interface QueryOptions extends ReadOptions {
  hasHeaderRow?: boolean;
}
export type RecordRow = Record<string, Scalar>;
export interface CellInfo extends Position {
  address: string;
  value: Scalar;
  formula?: string;
  format?: string;
  bold?: boolean;
  color?: string;
}
interface RawCell {
  column: number;
  type: string;
  style: number;
  text: string;
  hasValue?: boolean;
  formula?: string;
}
interface RawRow {
  row: number;
  cells: RawCell[];
}
interface DataRow {
  row: number;
  cells: CellInfo[];
}

async function* xmlRows(archive: Archive, path: string) {
  yield* scan<RawRow>(await archive.stream(path), (parser, emit) => {
    let row = 0,
      column = 0,
      cells: RawCell[] = [],
      cell: RawCell | undefined;
    let capture = "",
      phonetic = false;
    parser.on("opentag", (tag) => {
      const name = local(tag.name);
      const a = tag.attributes;
      if (name === "row") {
        const n = a.r ? Number(a.r) : row + 1;
        if (!Number.isInteger(n) || n <= row || n > maxRow)
          throw new RangeError("Invalid worksheet row " + n);
        row = n;
        column = 0;
        cells = [];
      } else if (name === "c") {
        if (a.r) {
          const pos = position(a.r);
          if (pos.row !== row) throw new Error("Mismatched cell and row " + a.r);
          column = pos.column;
        } else column++;
        if (column > maxColumn) throw new RangeError("Too many cells in worksheet row");
        cell = { column, type: a.t ?? "n", style: Number(a.s ?? 0), text: "" };
      } else if (name === "rPh") phonetic = true;
      else if (cell && !phonetic && (name === "v" || name === "t" || name === "f")) {
        capture = name;
        if (name === "f") cell.formula = "";
        if (name === "v") cell.hasValue = true;
      }
    });
    const append = (value: string) => {
      if (!cell || !capture) return;
      if (capture === "f") cell.formula += value;
      else cell.text += value;
    };
    parser.on("text", append);
    parser.on("cdata", append);
    parser.on("closetag", (tag) => {
      const name = local(tag.name);
      if (name === capture) capture = "";
      else if (name === "rPh") phonetic = false;
      else if (name === "c" && cell) {
        cells.push(cell);
        cell = undefined;
      } else if (name === "row") emit({ row, cells });
    });
  });
}
function decode(
  cell: RawCell,
  style: Style | undefined,
  strings: SharedStrings,
  date1904: boolean,
): Scalar | Promise<string> {
  const s = cell.text;
  if (cell.formula !== undefined && !cell.hasValue) return null;
  switch (cell.type) {
    case "str":
    case "inlineStr":
      return decodeString(s);
    case "s":
      return s === "" ? null : strings.get(Number(s));
    case "e":
      return s;
    case "b":
      return s === "" ? null : s === "1" || s === "true";
    case "d": {
      if (!s) return null;
      const date = new Date(/T/.test(s) && !/(Z|[+-]\d{2}:\d{2})$/i.test(s) ? s + "Z" : s);
      if (Number.isNaN(+date)) throw new TypeError("Invalid ISO date " + s);
      return date;
    }
    default: {
      if (!s.trim()) return null;
      const number = Number(s);
      if (!Number.isFinite(number)) throw new TypeError("Invalid numeric cell " + s);
      return style?.date ? fromSerial(number, date1904) : number;
    }
  }
}
async function* decodedRows(
  archive: Archive,
  path: string,
  styles: Style[],
  strings: SharedStrings,
  date1904: boolean,
) {
  for await (const { row, cells } of xmlRows(archive, path)) {
    const data: CellInfo[] = [];
    for (const cell of cells) {
      const style = styles[cell.style];
      const value = decode(cell, style, strings, date1904);
      data.push({
        row,
        column: cell.column,
        address: columnName(cell.column) + row,
        value: value instanceof Promise ? await value : value,
        ...(cell.formula !== undefined ? { formula: cell.formula } : {}),
        ...(style ? { format: style.format, bold: style.bold } : {}),
        ...(style?.color ? { color: style.color } : {}),
      });
    }
    yield { row, cells: data };
  }
}

type Merge = ReturnType<typeof range> & { value?: Scalar };
async function* mergedRows(archive: Archive, path: string, rows: AsyncIterable<DataRow>) {
  const merges: Merge[] = [];
  for await (const ref of scan<string>(await archive.stream(path), (parser, emit) => {
    parser.on("opentag", (t) => {
      if (local(t.name) === "mergeCell") emit(t.attributes.ref);
    });
  }))
    merges.push(range(ref));
  if (!merges.length) {
    yield* rows;
    return;
  }
  merges.sort((a, b) => a.start.row - b.start.row);
  let i = 0,
    previous = 0,
    active: Merge[] = [];
  function fill(row: number, cells: CellInfo[]) {
    active = active.filter((m) => m.end.row >= row);
    while (i < merges.length && merges[i].start.row <= row) active.push(merges[i++]);
    if (!active.length) return cells;
    const map = new Map(cells.map((c) => [c.column, c]));
    for (const m of active) {
      if (row === m.start.row) m.value = map.get(m.start.column)?.value ?? null;
      for (let column = m.start.column; column <= m.end.column; column++) {
        if (column === m.start.column && row === m.start.row) continue;
        map.set(column, { row, column, address: columnName(column) + row, value: m.value ?? null });
      }
    }
    return [...map.values()].sort((a, b) => a.column - b.column);
  }
  function* gap(end: number) {
    while (previous + 1 < end) {
      if (!active.length) previous = Math.min(end, merges[i]?.start.row ?? end) - 1;
      if (previous + 1 >= end) break;
      const cells = fill(++previous, []);
      if (cells.length) yield { row: previous, cells };
    }
  }
  for await (const { row, cells } of rows) {
    yield* gap(row);
    yield { row, cells: fill(row, cells) };
    previous = row;
  }
  yield* gap(maxRow + 1);
}

/** @internal */
export async function* worksheetRows(archive: Archive, book: Workbook, options: ReadOptions = {}) {
  const path = selectSheet(book, options.sheetName).path;
  const styles = book.styles ? readStyles(await archive.xml(book.styles)) : [];
  const strings = new SharedStrings();
  try {
    await strings.load(archive, book.strings, options.sharedStringCacheSize);
    const rows = decodedRows(archive, path, styles, strings, book.date1904);
    if (options.fillMergedCells) yield* mergedRows(archive, path, rows);
    else yield* rows;
  } finally {
    await strings.close();
  }
}

async function* dataRows(input: Input, options: ReadOptions): AsyncGenerator<DataRow> {
  if (formatOf(input, options.format) === "csv") {
    let row = 0;
    for await (const values of parseCsv(source(input), options)) {
      row++;
      yield {
        row,
        cells: values.map((value, i) => ({
          value,
          row,
          column: i + 1,
          address: columnName(i + 1) + row,
        })),
      };
    }
    return;
  }
  const archive = await Archive.open(input);
  try {
    yield* worksheetRows(archive, await workbookInfo(archive), options);
  } finally {
    await archive.close();
  }
}

function bounds(options: ReadOptions) {
  const start = position(options.startCell ?? "A1");
  const end = options.endCell ? position(options.endCell) : { column: maxColumn, row: Infinity };
  if (end.row < start.row || end.column < start.column)
    throw new RangeError("endCell precedes startCell");
  for (const v of [options.skip, options.limit])
    if (v !== undefined && (!Number.isSafeInteger(v) || v < 0))
      throw new RangeError("skip and limit must be nonnegative integers");
  return { start, end };
}

export async function* queryCellsWithMetadata(
  input: Input,
  options: ReadOptions = {},
): AsyncGenerator<CellInfo> {
  const { start, end } = bounds(options);
  let skip = options.skip ?? 0,
    remaining = options.limit ?? Infinity;
  if (!remaining) return;
  for await (const { row, cells } of dataRows(input, options)) {
    if (row < start.row) continue;
    if (row > end.row) return;
    const selected = cells.filter((c) => c.column >= start.column && c.column <= end.column);
    if (options.ignoreEmptyRows && selected.every((c) => c.value == null || c.value === ""))
      continue;
    if (skip) {
      skip--;
      continue;
    }
    yield* selected;
    if (--remaining === 0 || row === end.row) return;
  }
}
export function rowValues(cells: CellInfo[], start = 1, end = maxColumn) {
  const values: Scalar[] = [];
  for (const { value, column } of cells) {
    if (column < start || column > end) continue;
    while (values.length < column - start) values.push(null);
    values[column - start] = value;
  }
  return values;
}
async function* arrays(input: Input, options: ReadOptions) {
  const { start, end } = bounds(options);
  for await (const { row, cells } of dataRows(input, options)) {
    if (row < start.row) continue;
    if (row > end.row) return;
    const values = rowValues(cells, start.column, end.column);
    if (!options.ignoreEmptyRows || values.some((v) => v != null && v !== "")) yield values;
    if (row === end.row) return;
  }
}
export async function* readRows(input: Input, options: ReadOptions = {}): AsyncGenerator<Scalar[]> {
  let skip = options.skip ?? 0,
    remaining = options.limit ?? Infinity;
  if (remaining === 0) return;
  for await (const values of arrays(input, options)) {
    if (skip) {
      skip--;
      continue;
    }
    yield values;
    if (--remaining === 0) return;
  }
}
function headers(values: Scalar[], start: number, header: boolean) {
  const keys: string[] = [],
    seen = new Set<string>(),
    next = new Map<string, number>();
  for (const [i, value] of values.entries()) {
    const name = header && value != null && value !== "" ? String(value) : columnName(i + start);
    let key = name,
      n = next.get(name) ?? 2;
    while (seen.has(key)) key = name + "_" + n++;
    next.set(name, n);
    seen.add(key);
    keys.push(key);
  }
  return keys;
}
export async function getColumnNames(input: Input, options: QueryOptions = {}) {
  const { start } = bounds(options);
  for await (const values of arrays(input, options))
    return headers(values, start.column, !!options.hasHeaderRow);
  return [];
}
export function query<T>(
  input: Input,
  options: QueryOptions & { map: (row: RecordRow, index: number) => T },
): AsyncGenerator<Awaited<T>>;
export function query(input: Input, options?: QueryOptions): AsyncGenerator<RecordRow>;
export async function* query(
  input: Input,
  options: QueryOptions & { map?: (row: RecordRow, index: number) => unknown } = {},
): AsyncGenerator<unknown> {
  const { start } = bounds(options);
  let keys: string[] | undefined,
    index = 0,
    skip = options.skip ?? 0;
  if (options.limit === 0) return;
  for await (const values of arrays(input, options)) {
    if (options.hasHeaderRow && !keys) {
      keys = headers(values, start.column, true);
      continue;
    }
    if (skip) {
      skip--;
      continue;
    }
    if (keys && values.length > keys.length) {
      const extended: Scalar[] = [...keys];
      while (extended.length < values.length) extended.push(null);
      keys = headers(extended, start.column, true);
    }
    const names = keys ?? headers(values, start.column, false);
    const row: RecordRow = Object.fromEntries(names.map((k, i) => [k, values[i] ?? null]));
    yield options.map ? options.map(row, index) : row;
    if (++index === options.limit) return;
  }
}
