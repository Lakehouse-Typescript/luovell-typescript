import { createWriteStream } from "node:fs";
import { rm } from "node:fs/promises";
import { join, posix } from "node:path";
import { Readable } from "node:stream";
import { pipeline } from "node:stream/promises";
import * as yauzl from "yauzl";
import { ZipFile } from "yazl";
import { bytes, temporaryDirectory, type Input } from "./io.js";
import { elements, parse } from "./xml.js";

export interface Relationship {
  path: string;
  type: string;
}

export class Archive {
  readonly entries = new Map<string, yauzl.Entry>();
  private constructor(
    private zip: yauzl.ZipFile,
    private temp?: string,
  ) {}
  static async open(input: Input) {
    let temp: string | undefined;
    let zip: yauzl.ZipFile | undefined;
    try {
      if (typeof input !== "string" && !(input instanceof Uint8Array)) {
        // A ZIP's central directory is at the end. Spool non-seekable inputs to disk.
        temp = await temporaryDirectory();
        const file = join(temp, "input.zip");
        await pipeline(input, createWriteStream(file));
        input = file;
      }
      zip =
        typeof input === "string"
          ? await yauzl.openPromise(input, { autoClose: false })
          : await yauzl.fromBufferPromise(
              Buffer.from(input.buffer, input.byteOffset, input.byteLength),
            );
      const archive = new Archive(zip, temp);
      for await (const entry of zip.eachEntry()) {
        if (entry.fileName.endsWith("/")) continue;
        if (archive.entries.has(entry.fileName))
          throw new Error("Duplicate ZIP part " + entry.fileName);
        if (entry.isEncrypted())
          throw new Error("Encrypted Office parts require decryption before reading");
        archive.entries.set(entry.fileName, entry);
      }
      return archive;
    } catch (error) {
      zip?.close();
      if (temp) await rm(temp, { recursive: true, force: true });
      throw error;
    }
  }
  async close() {
    this.zip.close();
    if (this.temp) await rm(this.temp, { recursive: true, force: true });
  }
  entry(path: string) {
    const entry = this.entries.get(path);
    if (!entry) throw new Error("Missing Office part " + path);
    return entry;
  }
  stream(path: string) {
    return this.zip.openReadStreamPromise(this.entry(path));
  }
  async read(path: string) {
    if (this.entry(path).uncompressedSize > 64 * 1024 * 1024)
      throw new Error("Office part too large to buffer: " + path);
    return bytes(await this.stream(path));
  }
  async xml(path: string) {
    return parse((await this.read(path)).toString("utf8"));
  }
  async relationships(part: string) {
    const file = posix.join(posix.dirname(part), "_rels", posix.basename(part) + ".rels");
    const rels = new Map<string, Relationship>();
    if (!this.entries.has(file)) return rels;
    for (const item of elements(await this.xml(file), "Relationship")) {
      if (item.getAttribute("TargetMode") === "External") continue;
      const target = item.getAttribute("Target")!;
      const path = posix.resolve("/", posix.dirname(part), target).slice(1);
      rels.set(item.getAttribute("Id")!, {
        path: this.entries.has(path) ? path : decodeURIComponent(path),
        type: item.getAttribute("Type")!.split("/").pop()!,
      });
    }
    return rels;
  }
  async mainPart(fallback: string) {
    const rels = await this.relationships("");
    return [...rels.values()].find((r) => r.type === "officeDocument")?.path ?? fallback;
  }
  rewrite(replace: (path: string) => Promise<string | undefined>) {
    const parts = new Map<string, Part>();
    for (const path of this.entries.keys()) {
      parts.set(path, async () => (await replace(path)) ?? this.stream(path));
    }
    return zipStream(parts);
  }
}
export type Part = string | Uint8Array | (() => string | Readable | Promise<string | Readable>);

export function zipStream(parts: Map<string, Part>, level = 6): Readable {
  if (!Number.isInteger(level) || level < 0 || level > 9)
    throw new RangeError("Expected compression level from 0 to 9");
  return Readable.from(generateZip(parts, level), { objectMode: false });
}
async function* generateZip(parts: Map<string, Part>, level: number) {
  const zip = new ZipFile();
  const output = zip.outputStream as Readable;
  const options = { mtime: new Date(2000, 0, 1), compressionLevel: level };
  let active: Readable | undefined;
  const fail = (error: Error) => output.destroy(error);
  zip.on("error", fail);
  output.on("close", () => active?.destroy());
  for (const [path, part] of parts) {
    if (typeof part !== "function") {
      zip.addBuffer(Buffer.from(part), path, options);
      continue;
    }
    zip.addReadStreamLazy(path, options, (callback) => {
      Promise.resolve()
        .then(part)
        .then((data) => {
          const stream = typeof data === "string" ? Readable.from([Buffer.from(data)]) : data;
          if (output.destroyed) {
            stream.destroy();
            return;
          }
          active = stream;
          stream.on("error", fail);
          callback(null, stream);
        })
        .catch(fail);
    });
  }
  zip.end();
  yield* output;
}
