import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

const read = (path: string) => readFileSync(new URL(`../${path}`, import.meta.url), "utf8");

test("validation preparation installs the Python dependencies the test script imports", () => {
  const prepare = /^ {2}prepare: '(.*)'$/m.exec(read(".no-mistakes.yaml"))?.[1] ?? "";
  const testScript = (JSON.parse(read("package.json")) as { scripts: Record<string, string> }).scripts.test;
  const python = /(\.venv\/bin\/python3?) -m unittest/.exec(testScript)?.[1];
  assert.ok(python, "the test script runs unittest from the prepared virtual environment");
  assert.match(prepare, /python3 -m venv \.venv/);
  assert.match(prepare, /\.venv\/bin\/pip install -r tools\/requirements\.txt/);
});
