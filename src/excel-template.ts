import type { Document, Element } from "@xmldom/xmldom";
import { columnName, maxRow, position, range, type Scalar } from "./cells.js";
import { interpolate, repetitions, resolve, type Context } from "./placeholders.js";
import { cellData, decodeString } from "./styles.js";
import type { SharedStrings } from "./workbook.js";
import { children, create, elements } from "./xml.js";

function shiftRows(formula: string, delta: number) {
  // Keep a sheet name and both ends of a qualified range together. Brackets
  // can nest in structured references, whose labels can also look like cells.
  const tokens =
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[|\]|[\p{L}\p{M}\p{N}_.$\\]+(?:\s*:\s*[\p{L}\p{M}\p{N}_.$\\]+)?/gu;
  let depth = 0;
  return formula.replace(tokens, (token, offset: number) => {
    if (token === "[") depth++;
    if (token === "]") depth = Math.max(0, depth - 1);
    const next = formula[offset + token.length];
    if (
      depth ||
      token.startsWith('"') ||
      token.startsWith("'") ||
      formula[offset - 1] === "!" ||
      next === "!" ||
      next === "(" ||
      next === "["
    )
      return token;
    const rowsOnly = /^\$?\d+\s*:\s*\$?\d+$/.test(token);
    return token.replace(/[^\s:]+/g, (ref) => {
      const match = /^(\$?[A-Za-z]{1,3})?([1-9]\d{0,6})$/.exec(ref);
      if (!match || (!match[1] && !rowsOnly) || Number(match[2]) > maxRow) return ref;
      const column = match[1] ?? "";
      const name = column.replace(/^\$/, "").toUpperCase();
      if (name.length === 3 && name > "XFD") return ref;
      const row = Number(match[2]) + delta;
      return row < 1 || row > maxRow ? "#REF!" : column + row;
    });
  });
}

function cellText(cell: Element, strings: SharedStrings) {
  const t = cell.getAttribute("t");
  if (t === "inlineStr")
    return decodeString(
      elements(cell, "t")
        .map((t) => t.textContent)
        .join(""),
    );
  const raw = children(cell, "v")[0]?.textContent;
  if (raw && t === "s") return strings.get(+raw);
  return t === "str" && raw ? decodeString(raw) : "";
}
function replace(cell: Element, text: string, ctx: Context) {
  const match = /^\{\{\s*([^{}]+?)\s*\}\}$/.exec(text);
  const value: Scalar = match ? resolve(ctx, match[1]) : interpolate(text, ctx);
  const isFormula = text.startsWith("$=");
  const data = cellData(isFormula ? { formula: String(value).slice(1) } : { value });
  for (const child of children(cell))
    if (["f", "v", "is"].includes(child.localName!)) cell.removeChild(child);
  cell.setAttribute("t", value instanceof Date ? "d" : data.type);
  if (value == null) return;
  const content = create(cell, isFormula ? "f" : data.type === "inlineStr" ? "is" : "v");
  cell.insertBefore(content, cell.firstChild);
  if (data.type === "inlineStr") {
    const node = create(cell, "t");
    node.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
    node.textContent = data.text;
    content.appendChild(node);
  } else
    content.textContent = data.formula ?? (value instanceof Date ? value.toISOString() : data.text);
}

class Expansion {
  private changes: { row: number; delta: number; count: number }[] = [];
  delta = 0;
  add(row: number, count: number) {
    this.delta += count - 1;
    this.changes.push({ row, delta: this.delta, count });
  }
  map(row: number, last = false) {
    const change = this.changes.findLast((c) => c.row < row || (last && c.row === row));
    return Math.max(1, row + (change?.delta ?? 0));
  }
  count(row: number) {
    return this.changes.find((c) => c.row === row)?.count ?? 1;
  }
  ref(ref: string) {
    const { start, end } = range(ref);
    const a = columnName(start.column) + this.map(start.row);
    const b = columnName(end.column) + Math.max(this.map(start.row), this.map(end.row, true));
    return a === b ? a : a + ":" + b;
  }
  update(doc: Document) {
    if (!this.changes.length) return;
    for (const name of ["dimension", "autoFilter", "hyperlink"]) {
      for (const node of elements(doc, name)) {
        const ref = node.getAttribute("ref");
        if (ref) node.setAttribute("ref", this.ref(ref));
      }
    }
    for (const node of elements(doc, "mergeCell")) {
      const ref = node.getAttribute("ref")!;
      const { start, end } = range(ref);
      if (start.row !== end.row) {
        node.setAttribute("ref", this.ref(ref));
        continue;
      }
      for (let i = 0; i < this.count(start.row); i++) {
        const n = this.map(start.row) + i;
        const copy = node.cloneNode(false) as Element;
        copy.setAttribute("ref", columnName(start.column) + n + ":" + columnName(end.column) + n);
        node.parentNode!.insertBefore(copy, node);
      }
      node.parentNode!.removeChild(node);
    }
    for (const group of elements(doc, "mergeCells")) {
      const count = children(group, "mergeCell").length;
      if (count) group.setAttribute("count", String(count));
      else group.parentNode!.removeChild(group);
    }
  }
}

export async function fillWorksheet(doc: Document, strings: SharedStrings, ctx: Context) {
  const sheetData = elements(doc, "sheetData")[0];
  if (!sheetData) throw new Error("Missing worksheet data");
  const expansion = new Expansion();
  let previous = 0,
    current = ctx;
  for (const row of children(sheetData, "row")) {
    const original = Number(row.getAttribute("r") ?? previous + 1);
    previous = original;
    const start = original + expansion.delta;
    const texts: string[] = [];
    for (const cell of children(row, "c")) texts.push(await cellText(cell, strings));
    const repeated = repetitions(texts, ctx, start);
    if (repeated) {
      expansion.add(original, repeated.length);
      current = { ...ctx, start, end: start + repeated.length - 1 };
    }
    const instances = repeated ?? [current];
    for (const [i, binding] of instances.entries()) {
      const output = repeated ? (row.cloneNode(true) as Element) : row;
      const n = start + i;
      if (n > maxRow) throw new RangeError("Template exceeds Excel row limit");
      output.setAttribute("r", String(n));
      let col = 0;
      for (const [j, cell] of children(output, "c").entries()) {
        const ref = cell.getAttribute("r");
        col = ref ? position(ref).column : col + 1;
        cell.setAttribute("r", columnName(col) + n);
        if (texts[j].includes("{{") || texts[j].startsWith("$=")) replace(cell, texts[j], binding);
        else {
          const formula = children(cell, "f")[0];
          if (formula && formula.textContent && original !== n) {
            formula.textContent = shiftRows(formula.textContent, n - original);
            for (const v of children(cell, "v")) cell.removeChild(v);
          }
        }
      }
      if (repeated) sheetData.insertBefore(output, row);
    }
    if (repeated) sheetData.removeChild(row);
  }
  expansion.update(doc);
}
