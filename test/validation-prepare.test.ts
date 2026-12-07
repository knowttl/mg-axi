import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

const read = (path: string) => readFileSync(new URL(`../${path}`, import.meta.url), "utf8");

test("validation preparation installs the Python dependencies the test script imports", () => {
  const prepare = /^ {2}prepare: '(.*)'$/m.exec(read(".no-mistakes.yaml"))?.[1] ?? "";
  assert.match(prepare, /python3 -m pip install --target \.pydeps -r tools\/requirements\.txt/);
});

test("python test runner passes the dependency folder through the spawn environment", async () => {
  const runner = (await import("../tools/run-python-tests.ts").catch(() => ({}))) as {
    pythonTestInvocation?: (env: NodeJS.ProcessEnv) => { command: string; args: string[]; env: NodeJS.ProcessEnv };
  };
  assert.equal(typeof runner.pythonTestInvocation, "function");
  const invocation = runner.pythonTestInvocation!({ PATH: "/bin" });
  assert.deepEqual(invocation.args.slice(0, 3), ["-m", "unittest", "discover"]);
  assert.equal(invocation.env.PYTHONPATH, ".pydeps");
  assert.equal(invocation.env.PATH, "/bin");
});

test("contributing guide installs the Python dependencies before the check sequence", () => {
  const guide = read("CONTRIBUTING.md");
  const install = guide.indexOf("python3 -m pip install --target .pydeps -r tools/requirements.txt");
  const firstCheck = guide.indexOf("corepack pnpm build");
  assert.ok(install >= 0, "setup block installs the Python dependencies");
  assert.ok(install < firstCheck, "install precedes the first check");
});
