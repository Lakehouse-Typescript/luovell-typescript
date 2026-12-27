import { open, rm, type FileHandle } from "node:fs/promises";
import { createWriteStream } from "node:fs";
import { join } from "node:path";
import { pipeline } from "node:stream/promises";
import { Archive } from "./archive.js";
import { temporaryDirectory, type Input } from "./io.js";
import { decodeString } from "./styles.js";
import { attr, elements, local, scan } from "./xml.js";

export interface SheetInfo {
  name: string;
  state: "visible" | "hidden" | "veryHidden";
  active: boolean;
}
/** @internal */
export async function workbookInfo(archive: Archive) {
  const part = await archive.mainPart("xl/workbook.xml");
  const workbook = await archive.xml(part);
  const rels = await archive.relationships(part);
  const active = Number(elements(workbook, "workbookView")[0]?.getAttribute("activeTab") ?? 0);
  const date1904 = /^(1|true)$/i.test(
    elements(workbook, "workbookPr")[0]?.getAttribute("date1904") ?? "",
  );
  const sheets = elements(workbook, "sheet").flatMap((node, i) => {
    const ref = rels.get(attr(node, "id"));
    if (!ref) throw new Error("Missing worksheet relationship for " + attr(node, "name"));
    if (ref.type !== "worksheet") return [];
    const state = attr(node, "state");
    const info: SheetInfo = {
      name: attr(node, "name"),
      state: state === "veryHidden" || state === "hidden" ? state : "visible",
      active: i === active,
    };
    return [{ ...info, path: ref.path }];
  });
  if (!sheets.length) throw new Error("Expected an XLSX workbook with worksheets");
  const find = (name: string) => [...rels.values()].find((rel) => rel.type === name)?.path;
  return { part, sheets, date1904, styles: find("styles"), strings: find("sharedStrings") };
}
/** @internal */
export type Workbook = Awaited<ReturnType<typeof workbookInfo>>;
/** @internal */
export function selectSheet(book: Workbook, name?: string) {
  if (name === undefined) return book.sheets[0];
  const sheet = book.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
  if (!sheet) throw new Error("Unknown worksheet " + name);
  return sheet;
}
export async function getSheets(input: Input): Promise<SheetInfo[]> {
  const archive = await Archive.open(input);
  try {
    return (await workbookInfo(archive)).sheets.map(({ name, state, active }) => ({
      name,
      state,
      active,
    }));
  } finally {
    await archive.close();
  }
}
export async function getSheetNames(input: Input) {
  return (await getSheets(input)).map((s) => s.name);
}

async function* strings(archive: Archive, path: string) {
  yield* scan<string>(await archive.stream(path), (parser, emit) => {
    let value = "",
      phonetic = false,
      text = false;
    parser.on("opentag", (tag) => {
      const name = local(tag.name);
      if (name === "rPh") phonetic = true;
      if (name === "t" && !phonetic) text = true;
    });
    const add = (s: string) => {
      if (text) value += s;
    };
    parser.on("text", add);
    parser.on("cdata", add);
    parser.on("closetag", (tag) => {
      const name = local(tag.name);
      if (name === "rPh") phonetic = false;
      if (name === "t") text = false;
      if (name === "si") {
        emit(decodeString(value));
        value = "";
      }
    });
  });
}

/** @internal */
export class SharedStrings {
  private values: string[] = [];
  private offsets = [0];
  private dir?: string;
  private file?: FileHandle;
  private page: Buffer = Buffer.alloc(0);
  private start = 0;

  async load(archive: Archive, path: string | undefined, threshold = 5 * 1024 * 1024) {
    if (!path) return;
    if (!(threshold >= 0))
      throw new RangeError("Expected a nonnegative shared string cache threshold");
    const source = strings(archive, path);
    if (archive.entry(path).uncompressedSize <= threshold) {
      for await (const value of source) this.values.push(value);
      return;
    }
    this.dir = await temporaryDirectory();
    const file = join(this.dir, "strings");
    const offsets = this.offsets;
    async function* blocks() {
      let bytes = 0,
        block = "";
      for await (const s of source) {
        bytes += Buffer.byteLength(s);
        offsets.push(bytes);
        block += s;
        if (block.length >= 65536) {
          yield Buffer.from(block);
          block = "";
        }
      }
      if (block) yield Buffer.from(block);
    }
    await pipeline(blocks(), createWriteStream(file));
    this.file = await open(file, "r");
  }
  get(index: number): string | Promise<string> {
    const count = this.file ? this.offsets.length - 1 : this.values.length;
    if (!Number.isInteger(index) || index < 0 || index >= count)
      throw new Error("Invalid shared string index " + index);
    if (!this.file) return this.values[index];
    const from = this.offsets[index],
      to = this.offsets[index + 1];
    if (from >= this.start && to <= this.start + this.page.length)
      return this.page.toString("utf8", from - this.start, to - this.start);
    return this.readPage(from, to);
  }
  private async readPage(from: number, to: number) {
    const page = Buffer.allocUnsafe(Math.max(65536, to - from));
    let n = 0;
    do {
      const { bytesRead } = await this.file!.read(page, n, page.length - n, from + n);
      if (!bytesRead) throw new Error("Unexpected end of shared string cache");
      n += bytesRead;
    } while (n < to - from);
    this.start = from;
    this.page = page.subarray(0, n);
    return this.page.toString("utf8", 0, to - from);
  }
  async close() {
    try {
      await this.file?.close();
    } finally {
      if (this.dir) await rm(this.dir, { recursive: true, force: true });
    }
  }
}
