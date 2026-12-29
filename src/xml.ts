import { DOMParser, XMLSerializer, type Document, type Element } from "@xmldom/xmldom";
import { SaxesParser } from "saxes";
import type { Readable } from "node:stream";

export const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const relNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

export function clean(text: string) {
  return text.replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu, "\uFFFD");
}
export function escape(text: string) {
  return clean(text)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("\r", "&#13;");
}
export function parse(xml: string): Document {
  if (/<!DOCTYPE/i.test(xml)) throw new Error("Unexpected DOCTYPE in Office XML");
  return new DOMParser({
    onError(level, message) {
      if (level !== "warning") throw new Error(message);
    },
  }).parseFromString(xml.replace(/^\uFEFF/, ""), "application/xml");
}
export function serialize(doc: Document) {
  // XML readers normalize literal carriage returns before parsing text.
  return new XMLSerializer().serializeToString(doc).replaceAll("\r", "&#13;");
}
export function elements(node: Document | Element, name: string): Element[] {
  return Array.from(node.getElementsByTagNameNS("*", name));
}
export function children(node: Element, name?: string): Element[] {
  const result: Element[] = [];
  for (let child = node.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === 1 && (!name || (child as Element).localName === name))
      result.push(child as Element);
  }
  return result;
}
export function attr(element: Element, name: string) {
  if (element.hasAttribute(name)) return element.getAttribute(name)!;
  for (const a of Array.from(element.attributes)) if (a.localName === name) return a.value;
  return "";
}
export function create(parent: Element, name: string) {
  return parent.ownerDocument!.createElementNS(
    parent.namespaceURI,
    parent.prefix ? parent.prefix + ":" + name : name,
  );
}

export async function* scan<T>(
  stream: Readable,
  setup: (parser: SaxesParser, emit: (value: T) => void) => void,
) {
  const parser = new SaxesParser();
  parser.on("doctype", () => {
    throw new Error("Unexpected DOCTYPE in Office XML");
  });
  const queue: T[] = [];
  setup(parser, (value) => queue.push(value));
  stream.setEncoding("utf8");
  for await (const data of stream) {
    parser.write(data);
    if (queue.length) {
      yield* queue;
      queue.length = 0;
    }
  }
  parser.close();
  yield* queue;
}
export function local(name: string) {
  return name.slice(name.indexOf(":") + 1);
}
