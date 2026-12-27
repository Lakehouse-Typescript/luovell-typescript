import type { Document } from "@xmldom/xmldom";
import { type Cell, serial } from "./cells.js";
import { children, declaration, elements, escape, ns } from "./xml.js";

const builtin = new Map<number, string>([
  [0, "General"],
  [1, "0"],
  [2, "0.00"],
  [3, "#,##0"],
  [4, "#,##0.00"],
  [9, "0%"],
  [10, "0.00%"],
  [11, "0.00E+00"],
  [14, "mm-dd-yy"],
  [15, "d-mmm-yy"],
  [16, "d-mmm"],
  [17, "mmm-yy"],
  [18, "h:mm AM/PM"],
  [19, "h:mm:ss AM/PM"],
  [20, "h:mm"],
  [21, "h:mm:ss"],
  [22, "m/d/yy h:mm"],
  [45, "mm:ss"],
  [46, "[h]:mm:ss"],
  [47, "mmss.0"],
  [49, "@"],
]);
export interface Style {
  format: string;
  date: boolean;
  bold: boolean;
  color?: string;
}
export function readStyles(doc: Document): Style[] {
  const formats = new Map(builtin);
  for (const n of elements(doc, "numFmt"))
    formats.set(Number(n.getAttribute("numFmtId")), n.getAttribute("formatCode") ?? "");
  const fonts = elements(doc, "font").map((font) => {
    const color = elements(font, "color")[0]?.getAttribute("rgb");
    const bold = elements(font, "b")[0];
    return {
      bold: !!bold && !/^(0|false)$/.test(bold.getAttribute("val") ?? ""),
      ...(color ? { color: "#" + color.slice(-6) } : {}),
    };
  });
  const list = elements(doc, "cellXfs")[0];
  return list
    ? children(list, "xf").map((xf) => {
        const id = Number(xf.getAttribute("numFmtId"));
        const format = formats.get(id) ?? "General";
        const date =
          (id >= 27 && id <= 36) ||
          (id >= 50 && id <= 58) ||
          /[ymdhs]/i.test(format.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]|[_*]./gi, ""));
        return { format, date, ...(fonts[Number(xf.getAttribute("fontId"))] ?? { bold: false }) };
      })
    : [];
}

export class Styles {
  private fonts = new Map<string, number>();
  private formats = new Map<string, number>();
  private xfs = new Map<string, number>();
  constructor() {
    this.index({});
  }
  index(cell: Cell, header = false) {
    const color = cell.color?.replace(/^#/, "") ?? (header ? "FFFFFF" : "");
    if (color && !/^[a-fA-F0-9]{6}$/.test(color))
      throw new RangeError("Expected six hex digits for font color");
    const font = `<font>${cell.bold || header ? "<b/>" : ""}<sz val="11"/>${color ? `<color rgb="FF${color.toUpperCase()}"/>` : ""}<name val="Calibri"/></font>`;
    if (!this.fonts.has(font)) this.fonts.set(font, this.fonts.size);
    const format = cell.format ?? (cell.value instanceof Date ? "yyyy-mm-dd hh:mm:ss" : undefined);
    if (format && !this.formats.has(format)) this.formats.set(format, 164 + this.formats.size);
    const xf = `<xf numFmtId="${format ? this.formats.get(format) : 0}" fontId="${this.fonts.get(font)}" fillId="${header ? 2 : 0}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyNumberFormat="1"/>`;
    if (!this.xfs.has(xf)) {
      if (this.xfs.size >= 64000) throw new RangeError("Too many cell styles");
      this.xfs.set(xf, this.xfs.size);
    }
    return this.xfs.get(xf)!;
  }
  xml() {
    return (
      declaration +
      `<styleSheet xmlns="${ns}">
    <numFmts count="${this.formats.size}">${[...this.formats].map(([fmt, id]) => `<numFmt numFmtId="${id}" formatCode="${escape(fmt)}"/>`).join("")}</numFmts>
    <fonts count="${this.fonts.size}">${[...this.fonts.keys()].join("")}</fonts>
    <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF174C58"/><bgColor indexed="64"/></patternFill></fill></fills>
    <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
    <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
    <cellXfs count="${this.xfs.size}">${[...this.xfs.keys()].join("")}</cellXfs>
    <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
    </styleSheet>`
    );
  }
}

export function decodeString(s: string) {
  return s.replace(/_x([0-9a-f]{4})_/gi, (_, code) => String.fromCharCode(parseInt(code, 16)));
}
export function encodeString(s: string) {
  if (s.length > 32767) throw new RangeError("Excel cells hold at most 32767 characters");
  return s.replace(
    /_(?=x[0-9a-f]{4}_)|[\u0000-\u0008\u000b\u000c\u000e-\u001f]/gi,
    (c) => "_x" + c.charCodeAt(0).toString(16).padStart(4, "0") + "_",
  );
}
export function cellData({ formula, value }: Cell, date1904 = false) {
  let type = "n",
    text = "";
  if (typeof value === "string" || typeof value === "bigint") {
    type = formula ? "str" : "inlineStr";
    text = encodeString(String(value));
  } else if (typeof value === "boolean") {
    type = "b";
    text = value ? "1" : "0";
  } else if (value instanceof Date) text = String(serial(value, date1904));
  else if (value != null) {
    if (!Number.isFinite(value))
      throw new TypeError("Expected a finite number, bigint, string, boolean, Date or null");
    text = String(value);
  }
  if (formula !== undefined && !formula.replace(/^=/, "").trim())
    throw new TypeError("Expected a nonempty formula");
  return { type, text, formula: formula?.replace(/^=/, "") };
}
