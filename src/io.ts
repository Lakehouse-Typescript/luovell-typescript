import { createReadStream, createWriteStream } from "node:fs";
import { randomUUID } from "node:crypto";
import { mkdtemp, rename, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join, extname } from "node:path";
import { Readable, type Writable } from "node:stream";
import { pipeline } from "node:stream/promises";
import { buffer } from "node:stream/consumers";

export type Input = string | Uint8Array | AsyncIterable<string | Uint8Array>;
export type Output = string | Writable;
export type SpreadsheetFormat = "csv" | "xlsx";

export function formatOf(path: unknown, format?: SpreadsheetFormat): SpreadsheetFormat {
  if (format) return format;
  if (typeof path !== "string") return "xlsx";
  switch (extname(path).toLowerCase()) {
    case ".csv":
      return "csv";
    case ".xlsx":
      return "xlsx";
    default:
      throw new Error("Expected a .csv or .xlsx path, or an explicit format");
  }
}

export function source(input: Input) {
  if (typeof input === "string") return createReadStream(input);
  if (input instanceof Uint8Array) return [input];
  return input;
}

export async function temporaryDirectory() {
  return mkdtemp(join(tmpdir(), "luovell-"));
}

export async function save(output: Output, stream: Readable): Promise<void> {
  if (typeof output !== "string") {
    await pipeline(stream, output);
    return;
  }
  // Commit only after the producer and filesystem have both finished.
  const temp = join(dirname(output), ".luovell-" + randomUUID());
  const file = createWriteStream(temp, { flags: "wx" });
  let created = false;
  file.once("open", () => {
    created = true;
  });
  const closed = new Promise<void>((resolve) => file.once("close", resolve));
  try {
    await pipeline(stream, file);
    await rename(temp, output);
  } catch (error) {
    await closed;
    if (created) await rm(temp, { force: true });
    throw error;
  }
}

export function bytes(stream: Readable): Promise<Buffer> {
  return buffer(stream);
}

export async function* batch(parts: AsyncIterable<string>) {
  let data = "";
  for await (const part of parts) {
    data += part;
    if (data.length >= 32768) {
      yield Buffer.from(data);
      data = "";
    }
  }
  if (data) yield Buffer.from(data);
}
