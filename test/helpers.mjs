import { mkdtemp, rm } from "node:fs/promises";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { buffer } from "node:stream/consumers";
import { Archive, zipStream } from "../dist/archive.js";

export async function all(input) {
  const values = [];
  for await (const value of input) values.push(value);
  return values;
}
export async function temp(t) {
  const dir = await mkdtemp(join(tmpdir(), "luovell-test-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  return (name) => join(dir, name);
}
export function zip(parts) {
  return buffer(zipStream(new Map(Object.entries(parts))));
}
export async function unzip(bytes) {
  const archive = await Archive.open(bytes);
  try {
    const parts = {};
    for (const path of archive.entries.keys()) parts[path] = await archive.read(path);
    return parts;
  } finally {
    await archive.close();
  }
}
