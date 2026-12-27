import type { Document, Element } from "@xmldom/xmldom";
import { children, clean, create, elements } from "./xml.js";
import { type Context, interpolate, repetitions, tags } from "./placeholders.js";

function textOf(paragraph: Element) {
  return elements(paragraph, "t")
    .map((t) => t.textContent ?? "")
    .join("");
}
function setText(t: Element, value: string) {
  const lines = clean(value).split(/\r\n?|\n/);
  const parent = t.parentNode!,
    next = t.nextSibling;
  t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
  t.textContent = lines[0];
  for (const line of lines.slice(1)) {
    parent.insertBefore(create(t, "br"), next);
    const segment = t.cloneNode(false);
    segment.textContent = line;
    parent.insertBefore(segment, next);
  }
}

function paragraph(p: Element, ctx: Context) {
  const nodes = elements(p, "t");
  const values = nodes.map((n) => n.textContent ?? "");
  const text = values.join("");
  if (!text.includes("{{")) return;
  const starts: number[] = [];
  let offset = 0;
  for (const s of values) {
    starts.push(offset);
    offset += s.length;
  }
  // Replace from the right so earlier offsets and unrelated run formatting stay intact.
  const pattern = /\{\{foreach([\s\S]*?)endforeach\}\}|\{\{\s*([^{}]+?)\s*\}\}/g;
  for (const match of [...text.matchAll(pattern)].reverse()) {
    const start = match.index!,
      end = start + match[0].length;
    const a = starts.findLastIndex((pos) => pos <= start),
      b = starts.findLastIndex((pos) => pos < end);
    const replacement =
      match[1] === undefined
        ? interpolate(match[0], ctx)
        : (repetitions([match[1]], ctx) ?? [ctx]).map((c) => interpolate(match[1], c)).join("\n");
    values[a] =
      values[a].slice(0, start - starts[a]) +
      replacement +
      (a === b ? values[b].slice(end - starts[b]) : "");
    if (a !== b) {
      for (let i = a + 1; i < b; i++) values[i] = "";
      values[b] = values[b].slice(end - starts[b]);
    }
  }
  nodes.forEach((node, i) => {
    if ((node.textContent ?? "") !== values[i]) setText(node, values[i]);
  });
}
function visit(parent: Element, ctx: Context) {
  for (const child of children(parent)) {
    const name = child.localName;
    if (name !== "tr" && name !== "p") {
      visit(child, ctx);
      continue;
    }
    const texts = name === "p" ? [textOf(child)] : elements(child, "p").map(textOf);
    const repeat = texts.some((text) => text.match(tags))
      ? repetitions(
          texts.map((text) => text.replace(/\{\{foreach[\s\S]*?endforeach\}\}/g, "")),
          ctx,
        )
      : undefined;
    const render = (node: Element, c: Context) =>
      name === "p" ? paragraph(node, c) : visit(node, c);
    if (!repeat) render(child, ctx);
    else {
      for (const c of repeat) {
        const copy = child.cloneNode(true) as Element;
        render(copy, c);
        parent.insertBefore(copy, child);
      }
      parent.removeChild(child);
    }
  }
}
export function fillWord(doc: Document, ctx: Context) {
  visit(doc.documentElement!, ctx);
}
