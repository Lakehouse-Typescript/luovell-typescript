export const maxColumn = 16384;
export const maxRow = 1048576;

export type Scalar = string | number | boolean | Date | null;
export interface Cell {
  /** Big integers are written as decimal text to preserve every digit. */
  value?: Scalar | bigint;
  formula?: string;
  format?: string;
  bold?: boolean;
  color?: string;
}
export type CellValue = Scalar | bigint | Cell | undefined;
export type Row = ReadonlyArray<CellValue> | Readonly<Record<string, CellValue>>;
export type Rows = Iterable<Row> | AsyncIterable<Row>;
export interface Column {
  key: string;
  header?: string;
  width?: number;
  hidden?: boolean;
  format?: string;
}
export interface Layout {
  columns?: readonly (string | Column)[];
  header?: boolean;
}
export interface Position {
  row: number;
  column: number;
}

export function columnName(column: number): string {
  if (!Number.isInteger(column) || column < 1 || column > maxColumn)
    throw new RangeError("Column outside A through XFD");
  let name = "";
  while (column > 0) {
    column--;
    name = String.fromCharCode(65 + (column % 26)) + name;
    column = Math.floor(column / 26);
  }
  return name;
}
export function columnNumber(name: string): number {
  if (!/^[A-Za-z]{1,3}$/.test(name)) throw new RangeError("Invalid column " + name);
  let value = 0;
  for (const c of name.toUpperCase()) value = value * 26 + c.charCodeAt(0) - 64;
  if (value > maxColumn) throw new RangeError("Column outside A through XFD");
  return value;
}
export function position(ref: string): Position {
  const m = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})$/.exec(ref);
  if (!m || +m[2] > maxRow) throw new RangeError("Invalid cell address " + ref);
  return { row: +m[2], column: columnNumber(m[1]) };
}
export function range(ref: string) {
  const [a, b, ...rest] = ref.split(":");
  const start = position(a),
    end = b === undefined ? start : position(b);
  if (rest.length || end.column < start.column || end.row < start.row)
    throw new RangeError("Invalid range " + ref);
  return { start, end };
}
export function asCell(input: CellValue): Cell {
  return input && typeof input === "object" && !(input instanceof Date)
    ? input
    : { value: input ?? null };
}
export function display(value: Scalar | bigint | undefined) {
  if (value instanceof Date) return value.toISOString().replace(/T00:00:00.000Z$/, "");
  return value == null ? "" : String(value);
}

export interface ExportRow {
  values: readonly CellValue[];
  header: boolean;
  columns: Column[];
}
export async function* tabulate(rows: Rows, layout: Layout): AsyncGenerator<ExportRow> {
  let columns = layout.columns?.map((c) => (typeof c === "string" ? { key: c } : c));
  let first = true;
  for await (const row of rows) {
    if (!row || typeof row !== "object") throw new TypeError("A row must be an array or record");
    const array = Array.isArray(row);
    if (first) {
      if (!columns) columns = array ? [] : Object.keys(row).map((key) => ({ key }));
      if (layout.header ?? (!array || !!layout.columns)) {
        if (!columns.length && array)
          columns = Array.from({ length: row.length }, (_, i) => ({ key: columnName(i + 1) }));
        yield { values: columns.map((c) => c.header ?? c.key), header: true, columns };
      }
      first = false;
    }
    const values = array
      ? row
      : columns!.map(({ key }) =>
          Object.hasOwn(row, key) ? (row as Record<string, CellValue>)[key] : null,
        );
    yield { values, header: false, columns: columns! };
  }
  if (first && columns?.length && layout.header !== false)
    yield { values: columns.map((c) => c.header ?? c.key), header: true, columns };
}

const day = 86400000;
export function serial(date: Date, date1904 = false) {
  if (!Number.isFinite(date.getTime())) throw new TypeError("Invalid cell date");
  if (date1904) return (date.getTime() - Date.UTC(1904, 0, 1)) / day;
  const n = (date.getTime() - Date.UTC(1899, 11, 31)) / day;
  return n < 60 ? n : n + 1;
}
export function fromSerial(n: number, date1904: boolean) {
  // Excel reserves serial 60 for the fictitious 29 February 1900.
  return new Date(
    date1904
      ? Date.UTC(1904, 0, 1) + Math.round(n * day)
      : Date.UTC(1899, 11, 31) + Math.round((n >= 60 ? n - 1 : n) * day),
  );
}
