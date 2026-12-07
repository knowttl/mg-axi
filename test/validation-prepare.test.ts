import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { chmodSync, existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { delimiter, join } from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "node:test";

const read = (path: string) => readFileSync(new URL(`../${path}`, import.meta.url), "utf8");
const installCommand = "node tools/run-python-tests.ts install";

const posixOnly = { skip: process.platform === "win32" };

const runnerPath = fileURLToPath(new URL("../tools/run-python-tests.ts", import.meta.url));

const runRunner = (args: string[], platform: "linux" | "win32") => {
  const dir = mkdtempSync(join(tmpdir(), "fake-python-"));
  try {
    const record = join(dir, "record.txt");
    for (const name of ["python3", "python"]) {
      const path = join(dir, name);
      writeFileSync(path, `#!/bin/sh\nprintf '%s\\n' "${name}" "$PYTHONPATH" "$*" > "${record}"\nexit 0\n`);
      chmodSync(path, 0o755);
    }
    const preload = join(dir, "preload.mjs");
    writeFileSync(preload, `Object.defineProperty(process, "platform", { value: "${platform}" });\n`);
    const nodeArgs = ["--import", preload, runnerPath, ...args];
    const result = spawnSync(process.execPath, nodeArgs, {
      env: { ...process.env, PATH: `${dir}${delimiter}${process.env.PATH}`, PYTHONPATH: "" },
      encoding: "utf8",
    });
    const [launched = "", pythonPath = "", argv = ""] = existsSync(record) ? readFileSync(record, "utf8").split("\n") : [];
    return { status: result.status, launched, pythonPath, argv };
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
};

test("python runner CLI launches the unittest discovery with the dependency folder on PYTHONPATH", posixOnly, () => {
  const run = runRunner([], "linux");
  assert.equal(run.status, 0);
  assert.equal(run.launched, "python3");
  assert.equal(run.pythonPath, ".pydeps");
  assert.equal(run.argv, "-m unittest discover -s tools -p test_*.py");
});

test("python runner CLI install launches pip into the dependency folder with the same interpreter", posixOnly, () => {
  const run = runRunner(["install"], "linux");
  assert.equal(run.status, 0);
  assert.equal(run.launched, "python3");
  assert.equal(run.pythonPath, "");
  assert.equal(run.argv, "-m pip install --target .pydeps -r tools/requirements.txt");
});

test("python runner CLI launches python on win32 for both the tests and the install", posixOnly, () => {
  const tests = runRunner([], "win32");
  const install = runRunner(["install"], "win32");
  assert.equal(tests.launched, "python");
  assert.equal(install.launched, "python");
  assert.match(install.argv, /^-m pip install /);
});

test("setup docs and validation preparation install through the runner, not a hardcoded interpreter", () => {
  const prepare = /^ {2}prepare: '(.*)'$/m.exec(read(".no-mistakes.yaml"))?.[1] ?? "";
  const guide = read("CONTRIBUTING.md");
  assert.ok(prepare.includes(installCommand));
  assert.ok(guide.includes(installCommand));
  assert.doesNotMatch(prepare, /python3/);
  assert.doesNotMatch(guide, /python3/);
});

test("contributing guide runs the dependency install before the check sequence", () => {
  const guide = read("CONTRIBUTING.md");
  const install = guide.indexOf(installCommand);
  assert.ok(install >= 0);
  assert.ok(install < guide.indexOf("corepack pnpm build"));
});

test("python runner CLI cases pin the platform instead of inheriting the host", () => {
  const source = read("test/validation-prepare.test.ts");
  const calls = source.match(/runRunner\((?!args: string\[\])[^;]*\);/g) ?? [];
  assert.ok(calls.length >= 4);
  for (const call of calls) assert.match(call, /"(linux|win32)"\)/);
});
