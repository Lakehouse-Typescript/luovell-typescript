import type {} from "pdfkit";
import { display, type Scalar } from "./cells.js";

export interface PageOptions {
  pageSize?: "A4" | "LETTER" | "A3";
  landscape?: boolean;
  margin?: number;
  font?: string | Uint8Array;
  boldFont?: string | Uint8Array;
  title?: string;
  headerRow?: boolean;
}

const ink = "#142E37",
  teal = "#174C58";
/** @internal */
export class Layout {
  readonly margin: number;
  constructor(
    readonly doc: PDFKit.PDFDocument,
    readonly options: PageOptions,
  ) {
    this.margin = options.margin ?? 40;
    if (!Number.isFinite(this.margin) || this.margin < 0 || this.margin > 200)
      throw new Error("Expected a margin from 0 to 200 points");
    doc.registerFont("Body", options.font ?? "Helvetica");
    doc.registerFont("Bold", options.boldFont ?? options.font ?? "Helvetica-Bold");
    if (options.title) doc.info.Title = options.title;
  }
  get width() {
    return this.doc.page.width - this.margin * 2;
  }
  get bottom() {
    return this.doc.page.height - this.margin;
  }
  page() {
    this.doc.addPage({
      size: this.options.pageSize ?? "A4",
      layout: this.options.landscape ? "landscape" : "portrait",
      margin: this.margin,
    });
  }
  paragraph(
    text: string,
    size = 11,
    bold = false,
    align: "left" | "center" | "right" | "justify" = "left",
  ) {
    const doc = this.doc;
    if (doc.y + size * 1.25 > this.bottom) this.page();
    doc
      .fillColor(ink)
      .font(bold ? "Bold" : "Body")
      .fontSize(size);
    if (text) doc.text(text, this.margin, doc.y, { width: this.width, lineGap: 2, align });
    else doc.moveDown(0.65);
    doc.moveDown(0.4);
  }

  private wrap(text: string, width: number) {
    const lines: string[] = [];
    for (const paragraph of text.replace(/\r\n?/g, "\n").split("\n")) {
      let line = "";
      for (const word of paragraph.split(/(\s+)/)) {
        if (this.doc.widthOfString(line + word) <= width) {
          line += word;
          continue;
        }
        if (line) lines.push(line.trimEnd());
        line = word.trimStart();
        if (this.doc.widthOfString(line) > width) {
          let segment = "";
          for (const c of line) {
            if (segment && this.doc.widthOfString(segment + c) > width) {
              lines.push(segment);
              segment = "";
            }
            segment += c;
          }
          line = segment;
        }
      }
      lines.push(line);
    }
    return lines;
  }

  async table(
    source: AsyncIterable<Scalar[]> | Iterable<Scalar[]>,
    header = this.options.headerRow ?? true,
  ) {
    const doc = this.doc;
    const fontSize = 9.5,
      leading = 13,
      pad = 6;
    let keys: Scalar[] | undefined,
      block: Scalar[][] = [],
      columns = 0,
      offset = 0;
    const maxCols = Math.max(1, Math.floor(this.width / 74));
    let previousColumns = 0;
    const bands = new Map<number, number[]>();
    const draw = (rows: Scalar[][]) => {
      if (!columns) return;
      if (previousColumns !== columns) {
        bands.clear();
        previousColumns = columns;
      }
      const perBand = Math.ceil(columns / Math.ceil(columns / maxCols));
      for (let start = 0; start < columns; start += perBand) {
        if (start > 0 || (offset && columns > maxCols)) this.page();
        const count = Math.min(columns - start, perBand);
        const desired = Array.from({ length: count }, (_, i) => {
          doc.font("Body").fontSize(fontSize);
          return Math.max(
            45,
            ...(keys ? [keys, ...rows] : rows).map((r) =>
              Math.min(240, doc.widthOfString(display(r[start + i])) + 2 * pad + 4),
            ),
          );
        });
        const sum = desired.reduce((a, b) => a + b, 0);
        const widths =
          bands.get(start) ?? desired.map((n) => 36 + ((this.width - 36 * count) * n) / sum);
        bands.set(start, widths);
        const drawRow = (row: Scalar[], isHeader: boolean, ordinal: number) => {
          doc.font(isHeader ? "Bold" : "Body").fontSize(fontSize);
          const cells = widths.map((width, i) =>
            this.wrap(display(row[i + start]), width - 2 * pad),
          );
          const total = Math.max(...cells.map((c) => c.length));
          let from = 0;
          while (from < total) {
            let room = Math.floor((this.bottom - doc.y - 2 * pad) / leading);
            if (
              room < 1 ||
              (from === 0 &&
                room < total &&
                total * leading + 2 * pad < this.bottom - this.margin - 50)
            ) {
              this.page();
              if (!isHeader && keys && total * leading < this.bottom - this.margin - 60)
                drawRow(keys, true, 0);
              doc.font(isHeader ? "Bold" : "Body").fontSize(fontSize);
              room = Math.floor((this.bottom - doc.y - 2 * pad) / leading);
              if (room < 1) {
                this.page();
                room = Math.floor((this.bottom - doc.y - 2 * pad) / leading);
              }
            }
            const take = Math.min(total - from, room);
            const height = take * leading + pad * 2;
            const y = doc.y;
            doc
              .rect(this.margin, y, this.width, height)
              .fill(isHeader ? teal : ordinal % 2 ? "#EFF5F6" : "#FFFFFF");
            doc.fillColor(isHeader ? "#FFFFFF" : ink);
            let x = this.margin;
            cells.forEach((lines, i) => {
              for (const [j, line] of lines.slice(from, from + take).entries()) {
                const right =
                  typeof row[start + i] === "number" ||
                  (!isHeader && /^-?[\d,]+(?:\.\d+)?%?$/.test(line));
                const left = right ? x + widths[i] - pad - doc.widthOfString(line) : x + pad;
                doc.text(line, left, y + pad + leading * j, { lineBreak: false });
              }
              x += widths[i];
            });
            doc.x = this.margin;
            doc.y = y + height;
            from += take;
          }
        };
        if (keys && (!offset || columns > maxCols)) drawRow(keys, true, 0);
        rows.forEach((row, i) => drawRow(row, false, i + offset));
      }
      offset += rows.length;
    };
    for await (const row of source) {
      if (doc.destroyed) throw new Error("PDF output closed");
      columns = Math.max(columns, row.length);
      if (header && !keys) {
        keys = row;
        continue;
      }
      block.push(row);
      if (block.length === 64) {
        draw(block);
        block = [];
      }
    }
    if (block.length || !offset) draw(block);
    doc.y += 12;
  }
}
