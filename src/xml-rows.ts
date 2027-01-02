import { Archive } from "./archive.js";
import { maxColumn, maxRow, position } from "./cells.js";
import { scan, local } from "./xml.js";

export interface RawCell {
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

export async function* xmlRows(archive: Archive, path: string) {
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
