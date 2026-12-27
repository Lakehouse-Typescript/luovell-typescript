import { execFileSync } from "node:child_process";
import { mkdtemp, rm, writeFile, copyFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import assert from "node:assert/strict";

const dir = await mkdtemp(join(tmpdir(), "luovell-package-"));
const npm = process.platform === "win32" ? "npm.cmd" : "npm";
const run = (cmd, args) => execFileSync(cmd, args, { cwd: dir, encoding: "utf8" });
try {
  const [info] = JSON.parse(
    execFileSync(npm, ["pack", "--json", "--silent", "--pack-destination", dir], {
      encoding: "utf8",
    }),
  );
  const files = new Set(info.files.map((f) => f.path));
  for (const path of [
    "dist/index.d.ts",
    "dist/index.js",
    "dist/cli.js",
    "LICENSE",
    "README.md",
    "FEATURES.md",
    "examples/client.ts",
  ])
    assert.ok(files.has(path), "Missing " + path);
  for (const path of files)
    assert.doesNotMatch(path, /^(src|artifacts|node_modules|test|scripts)\//);
  await writeFile(join(dir, "package.json"), JSON.stringify({ private: true, type: "module" }));
  run(npm, [
    "install",
    "--ignore-scripts",
    "--no-audit",
    "--no-fund",
    "--prefer-offline",
    join(dir, info.filename),
    "@types/node@>=20",
  ]);
  await copyFile("examples/client.ts", join(dir, "client.ts"));
  await writeFile(
    join(dir, "tsconfig.json"),
    JSON.stringify({
      compilerOptions: {
        target: "ES2022",
        module: "NodeNext",
        strict: true,
        types: ["node"],
        lib: ["ES2023"],
      },
      include: ["client.ts"],
    }),
  );
  execFileSync(resolve("node_modules/.bin/tsc"), ["--project", dir], { stdio: "inherit" });
  assert.equal(run(process.execPath, ["client.js"]).trim(), "Rivers, Roads");
  const cli = join(dir, "node_modules/.bin/luovell");
  assert.match(run(cli, ["--help"]), /luovell fill/);
  run(process.execPath, ["node_modules/luovell-typescript/examples/report.mjs"]);
  const rows = run(cli, ["query", "artifacts/inventory.xlsx", "--header", "--limit", "1"]);
  assert.equal(JSON.parse(rows)["Total (EUR)"], 1560);
  console.log(
    info.filename,
    info.size + " bytes. Installation, declarations, example and CLI passed.",
  );
} finally {
  await rm(dir, { recursive: true, force: true });
}
