import type { Document, Element } from "@xmldom/xmldom";
import { columnName, maxRow, position, range, type Scalar } from "./cells.js";
import { interpolate, repetitions, resolve, type Context } from "./placeholders.js";
import { cellData, decodeString } from "./styles.js";
import type { SharedStrings } from "./workbook.js";
import { children, create, elements } from "./xml.js";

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
      for (const [j, cell] of children(output, "c").entries()) {
        const ref = cell.getAttribute("r");
        const col = ref ? position(ref).column : j + 1;
        cell.setAttribute("r", columnName(col) + n);
        if (texts[j].includes("{{") || texts[j].startsWith("$=")) replace(cell, texts[j], binding);
        else {
          const formula = children(cell, "f")[0];
          if (formula && formula.textContent && original !== n) {
            formula.textContent = formula.textContent.replace(
              /"(?:[^"]|"")*"|(?<![\w.!])(\$?[A-Z]{1,3})(\d+)\b(?!\()/g,
              (token, col, row) => (col ? col + Math.max(1, Number(row) + n - original) : token),
            );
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
