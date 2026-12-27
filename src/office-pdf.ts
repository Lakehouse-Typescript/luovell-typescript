import type { Element } from "@xmldom/xmldom";
import type { Archive, Relationship } from "./archive.js";
import type { Layout } from "./pdf-layout.js";
import { attr, children, elements } from "./xml.js";

function value(parent: Element, tag: string, attribute = "val") {
  const el = elements(parent, tag)[0];
  return el ? attr(el, attribute) : "";
}
function paragraphText(p: Element): string {
  return children(p)
    .map((el) => {
      switch (el.localName) {
        case "t":
          return el.textContent ?? "";
        case "tab":
          return "    ";
        case "br":
        case "cr":
          return attr(el, "type") === "page" ? "\f" : "\n";
        default:
          return paragraphText(el);
      }
    })
    .join("");
}
function tableCells(table: Element) {
  return children(table, "tr").map((row) =>
    children(row, "tc").map((cell) => elements(cell, "p").map(paragraphText).join("\n")),
  );
}
async function picture(archive: Archive, rels: Map<string, Relationship>, node: Element) {
  const rel = rels.get(value(node, "blip", "embed"));
  if (rel?.type === "image" && /\.(jpe?g|png)$/i.test(rel.path)) return archive.read(rel.path);
}
const points = (n: string) => Number(n) / 12700;

export async function renderWord(archive: Archive, path: string, layout: Layout) {
  const document = await archive.xml(path);
  const body = elements(document, "body")[0];
  if (!body) throw new Error("Missing Word document body");
  const rels = await archive.relationships(path);
  layout.page();
  const doc = layout.doc;
  for (const node of children(body)) {
    if (node.localName === "tbl") await layout.table(tableCells(node));
    if (node.localName !== "p") continue;
    const style = value(node, "pStyle");
    const heading = /^(Title|Heading[1-9])/i.test(style);
    const size = heading
      ? /^(Title|Heading1)$/i.test(style)
        ? 20
        : 15
      : Math.min(72, Math.max(7, Number(value(node, "sz")) / 2 || 11));
    const align = value(node, "jc");
    const bold = elements(node, "b")[0];
    const parts = paragraphText(node).split("\f");
    for (const [i, part] of parts.entries()) {
      if (i) layout.page();
      if (part || parts.length === 1)
        layout.paragraph(
          part,
          size,
          heading || (!!bold && !/^(false|0)$/.test(attr(bold, "val"))),
          align === "center" || align === "right" ? align : align === "both" ? "justify" : "left",
        );
    }
    for (const drawing of elements(node, "drawing")) {
      const data = await picture(archive, rels, drawing);
      if (!data) continue;
      const width = points(value(drawing, "extent", "cx")) || 200;
      const height = points(value(drawing, "extent", "cy")) || 150;
      const scale = Math.min(1, layout.width / width, (layout.bottom - layout.margin) / height);
      if (doc.y + height * scale > layout.bottom) layout.page();
      const y = doc.y;
      doc.image(data, layout.margin, y, { fit: [width * scale, height * scale] });
      doc.y = y + height * scale + 8;
    }
  }
}

function bounds(node: Element | undefined) {
  if (!node) return;
  const tx = elements(node, "xfrm")[0];
  if (!tx) return;
  const x = points(value(tx, "off", "x")),
    y = points(value(tx, "off", "y"));
  const w = points(value(tx, "ext", "cx")),
    h = points(value(tx, "ext", "cy"));
  if (w > 0 && h > 0) return { x, y, w, h };
}
function placeholder(node: Element) {
  const ph = elements(node, "ph")[0];
  if (ph) return attr(ph, "idx") || attr(ph, "type") || "body";
}
function color(node: Element, fallback: string) {
  const val = value(node, "srgbClr");
  return /^[0-9A-Fa-f]{6}$/.test(val) ? "#" + val : fallback;
}
export async function renderSlides(archive: Archive, path: string, layout: Layout) {
  const presentation = await archive.xml(path);
  const rels = await archive.relationships(path);
  const size = elements(presentation, "sldSz")[0];
  const w = size ? points(attr(size, "cx")) : 720,
    h = size ? points(attr(size, "cy")) : 540;
  if (!(w > 0 && h > 0 && w <= 14400 && h <= 14400)) throw new Error("Invalid slide dimensions");
  const slides = elements(presentation, "sldId");
  if (!slides.length) throw new Error("Presentation has no slides");
  const doc = layout.doc;
  for (const id of slides) {
    const rid = Array.from(id.attributes).find((a) => a.localName === "id" && a.prefix)?.value;
    const part = rels.get(rid ?? "");
    if (!part) throw new Error("Missing slide relationship");
    const slide = await archive.xml(part.path);
    const slideRels = await archive.relationships(part.path);
    const master = [...slideRels.values()].find((r) => r.type === "slideLayout");
    const templates = master ? elements(await archive.xml(master.path), "sp") : [];
    doc.addPage({ size: [w, h], margin: 0 });
    const background = elements(slide, "bg")[0];
    if (background) doc.rect(0, 0, w, h).fill(color(background, "#ffffff"));
    const tree = elements(slide, "spTree")[0];
    if (!tree) continue;
    let cursor = 24;
    for (const shape of children(tree)) {
      const key = placeholder(shape);
      const box =
        bounds(shape) ?? (key ? bounds(templates.find((t) => placeholder(t) === key)) : undefined);
      const area = box ?? { x: 30, y: cursor, w: w - 60, h: Math.max(20, h - cursor - 20) };
      const { x, y, w: width, h: height } = area;
      if (shape.localName === "pic") {
        const image = await picture(archive, slideRels, shape);
        if (image)
          doc.image(image, x, y, { fit: [width, height], align: "center", valign: "center" });
        continue;
      }
      if (shape.localName !== "sp" && shape.localName !== "graphicFrame") continue;
      const props = children(shape, "spPr")[0];
      const fill = props && children(props, "solidFill")[0];
      if (fill) doc.rect(x, y, width, height).fill(color(fill, "#FFFFFF"));
      const table = elements(shape, "tbl")[0];
      const text = table
        ? tableCells(table)
            .map((row) => row.join("    "))
            .join("\n")
        : elements(shape, "p").map(paragraphText).join("\n");
      if (!text) continue;
      const style = elements(shape, "rPr")[0];
      const title = /title/i.test(value(shape, "ph", "type"));
      const bold = title || (!!style && /^(1|true)$/.test(attr(style, "b")));
      const align = value(shape, "pPr", "algn");
      let fontSize = Math.min(200, Number(style && attr(style, "sz")) / 100 || (title ? 28 : 16));
      const opts = {
        width: Math.max(1, width - 8),
        align:
          align === "ctr"
            ? ("center" as const)
            : align === "r"
              ? ("right" as const)
              : ("left" as const),
      };
      doc
        .font(bold ? "Bold" : "Body")
        .fontSize(fontSize)
        .fillColor(style ? color(style, "#171D25") : "#171D25");
      while (fontSize > 5 && doc.heightOfString(text, opts) > height) doc.fontSize(--fontSize);
      doc.text(text, x + 4, y, { ...opts, height, ellipsis: true });
      cursor = y + doc.heightOfString(text, opts) + 8;
    }
  }
}
