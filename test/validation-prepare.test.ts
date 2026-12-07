import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

const read = (path: string) => readFileSync(new URL(`../${path}`, import.meta.url), "utf8");
const installCommand = "node tools/run-python-tests.ts install";

type Invocation = { command: string; args: string[]; env: NodeJS.ProcessEnv };
type Runner = {
  pythonTestInvocation?: (env: NodeJS.ProcessEnv) => Invocation;
  pythonInstallInvocation?: (env: NodeJS.ProcessEnv) => Invocation;
};
const loadRunner = async () => (await import("../tools/run-python-tests.ts").catch(() => ({}))) as Runner;

test("python test runner passes the dependency folder through the spawn environment", async () => {
  const runner = await loadRunner();
  assert.equal(typeof runner.pythonTestInvocation, "function");
  const invocation = runner.pythonTestInvocation!({ PATH: "/bin" });
  assert.deepEqual(invocation.args.slice(0, 3), ["-m", "unittest", "discover"]);
  assert.equal(invocation.env.PYTHONPATH, ".pydeps");
  assert.equal(invocation.env.PATH, "/bin");
});

test("python runner installs the dependencies with the interpreter it tests with", async () => {
  const runner = await loadRunner();
  assert.equal(typeof runner.pythonInstallInvocation, "function");
  const install = runner.pythonInstallInvocation!({ PATH: "/bin" });
  assert.equal(install.command, runner.pythonTestInvocation!({ PATH: "/bin" }).command);
  assert.deepEqual(install.args, ["-m", "pip", "install", "--target", ".pydeps", "-r", "tools/requirements.txt"]);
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
