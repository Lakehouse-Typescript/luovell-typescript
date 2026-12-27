import assert from "node:assert/strict";
import { test } from "node:test";
import { parseCsv } from "luovell-typescript";
import { all } from "./helpers.mjs";

test("empty chunks preserve partial UTF-8 characters in long CSV fields", async () => {
  const plain = "é".repeat(8192);
  const quoted = 'a,"b"\r\n'.repeat(1024);
  const bytes = Buffer.from(`${plain},"${quoted.replaceAll('"', '""')}"\r\n`);
  const chunks = [bytes.subarray(0, 1), "", bytes.subarray(1, 16392), "", bytes.subarray(16392)];
  assert.deepEqual(await all(parseCsv(chunks)), [[plain, quoted]]);
});
