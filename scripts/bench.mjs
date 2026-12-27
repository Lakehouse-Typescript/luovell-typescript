import assert from "node:assert/strict";
import { mkdtemp, rm, stat } from "node:fs/promises";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { saveAs, readRows } from "luovell-typescript";

const count = Number(process.argv[2] ?? 100000);
if (!Number.isSafeInteger(count) || count < 1 || count > 1048576)
  throw new Error("Choose 1 to 1048576 rows");
const root = await mkdtemp(join(tmpdir(), "luovell-bench-"));
try {
  for (const ext of ["xlsx", "csv"]) {
    const file = join(root, "rows." + ext);
    function* records() {
      for (let row = 1; row <= count; row++)
        yield Array.from({ length: 10 }, (_, col) => "K" + (col + 1) + "V" + row);
    }
    const t0 = performance.now();
    await saveAs(file, records());
    const t1 = performance.now();
    let n = 0;
    for await (const row of readRows(file)) {
      n++;
      assert.equal(row.length, 10);
      for (let j = 0; j < 10; j++) assert.equal(row[j], "K" + (j + 1) + "V" + n);
    }
    const t2 = performance.now();
    assert.equal(n, count);
    console.log({
      format: ext,
      rows: n,
      columns: 10,
      bytes: (await stat(file)).size,
      writeMs: Math.round(t1 - t0),
      readMs: Math.round(t2 - t1),
      processPeakRssMiB: Math.ceil(process.resourceUsage().maxRSS / 1024),
    });
  }
} finally {
  await rm(root, { force: true, recursive: true });
}
