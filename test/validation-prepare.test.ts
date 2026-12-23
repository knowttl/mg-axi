import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { chmodSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "node:test";

const read = (path: string) => readFileSync(new URL(`../${path}`, import.meta.url), "utf8");
const installCommand = "node tools/run-python-tests.ts install";

const posixOnly = { skip: process.platform === "win32" };

const runnerPath = fileURLToPath(new URL("../tools/run-python-tests.ts", import.meta.url));

const runRunner = (args: string[], platform: "linux" | "win32", tools: { pip: boolean; uv: boolean; executable?: string } = { pip: true, uv: false }) => {
  const dir = mkdtempSync(join(tmpdir(), "fake-python-"));
  try {
    const record = join(dir, "record.txt");
    for (const name of ["python3", "python", ...(tools.uv ? ["uv"] : [])]) {
      const path = join(dir, name);
      const probe = `if [ "$1 $2" = "-I -c" ]; then printf '%s\\n' "${tools.executable ?? `/fake/${name}`}" "${tools.pip ? "True" : "False"}"; exit 0; fi`;
      writeFileSync(path, `#!/bin/sh\n${probe}\nprintf '%s\\n' "${name}" "$PYTHONPATH" "$*" > "${record}"\nexit 0\n`);
      chmodSync(path, 0o755);
    }
    const preload = join(dir, "preload.mjs");
    writeFileSync(preload, `Object.defineProperty(process, "platform", { value: "${platform}" });\n`);
    const nodeArgs = ["--import", preload, runnerPath, ...args];
    const result = spawnSync(process.execPath, nodeArgs, {
      env: { ...process.env, PATH: dir, PYTHONPATH: "" },
      encoding: "utf8",
    });
    const [launched = "", pythonPath = "", argv = ""] = existsSync(record) ? readFileSync(record, "utf8").split("\n") : [];
    return { status: result.status, stderr: result.stderr, launched, pythonPath, argv };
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
  assert.equal(run.argv, "-I -m pip install --upgrade --target .pydeps -r tools/requirements.txt");
});

test("python runner CLI install uses uv for the same interpreter when it has no pip", posixOnly, () => {
  const run = runRunner(["install"], "linux", { pip: false, uv: true });
  assert.equal(run.status, 0);
  assert.equal(run.launched, "uv");
  assert.equal(run.argv, "pip install --python /fake/python3 --reinstall --target .pydeps -r tools/requirements.txt");
});

test("python runner CLI install names pip and uv when neither is available", posixOnly, () => {
  const run = runRunner(["install"], "linux", { pip: false, uv: false });
  assert.equal(run.status, 1);
  assert.equal(run.launched, "");
  assert.match(run.stderr, /needs pip or uv/);
});

test("python runner CLI install stops when the interpreter reports no executable path", posixOnly, () => {
  const run = runRunner(["install"], "linux", { pip: true, uv: true, executable: "" });
  assert.equal(run.status, 1);
  assert.equal(run.launched, "");
  assert.match(run.stderr, /python3 did not report its executable path/);
});

for (const local of ["pip.py", "pip/__init__.py"]) {
  test(`python runner CLI install does not take a local ${local} for the real pip`, posixOnly, () => {
    const dir = mkdtempSync(join(tmpdir(), "local-pip-"));
    try {
      const venv = spawnSync("python3", ["-m", "venv", "--without-pip", join(dir, "venv")], { encoding: "utf8" });
      assert.equal(venv.status, 0, venv.stderr);
      const work = join(dir, "work");
      mkdirSync(dirname(join(work, local)), { recursive: true });
      writeFileSync(join(work, local), "");
      const record = join(dir, "record.txt");
      const uv = join(dir, "venv", "bin", "uv");
      writeFileSync(uv, `#!/bin/sh\nprintf '%s' "$*" > "${record}"\n`);
      chmodSync(uv, 0o755);
      const result = spawnSync(process.execPath, [runnerPath, "install"], {
        cwd: work,
        env: { ...process.env, PATH: join(dir, "venv", "bin"), PYTHONPATH: work },
        encoding: "utf8",
      });
      assert.equal(result.status, 0, result.stderr);
      assert.ok(existsSync(record), "uv was not used");
      assert.equal(readFileSync(record, "utf8"), `pip install --python ${join(dir, "venv", "bin", "python3")} --reinstall --target .pydeps -r tools/requirements.txt`);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
}

test("python runner CLI launches python on win32 for both the tests and the install", posixOnly, () => {
  const tests = runRunner([], "win32");
  const install = runRunner(["install"], "win32");
  assert.equal(tests.launched, "python");
  assert.equal(install.launched, "python");
  assert.match(install.argv, /^-I -m pip install /);
});

test("setup docs install through the runner, not a hardcoded interpreter", () => {
  const guide = read("CONTRIBUTING.md");
  assert.ok(guide.includes(installCommand));
  assert.doesNotMatch(guide, /python3/);
});

test("contributing guide runs the dependency install before the check sequence", () => {
  const guide = read("CONTRIBUTING.md");
  const install = guide.indexOf(installCommand);
  assert.ok(install >= 0);
  assert.ok(install < guide.indexOf("corepack pnpm build"));
});

test("test:selective prepares node and python dependencies before the checks", () => {
  const scripts = JSON.parse(read("package.json")).scripts as Record<string, string>;
  const selective = scripts["test:selective"] ?? "";
  const setup = scripts.setup ?? "";
  assert.ok(setup.includes("pnpm install --frozen-lockfile --ignore-scripts"));
  assert.ok(setup.includes(installCommand));
  assert.doesNotMatch(setup, /python3/);
  assert.ok(selective.startsWith("corepack pnpm run setup && "));
});
