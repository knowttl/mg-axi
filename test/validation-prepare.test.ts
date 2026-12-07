import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

const read = (path: string) => readFileSync(new URL(`../${path}`, import.meta.url), "utf8");

test("validation preparation installs the Python dependencies the test script imports", () => {
  const prepare = /^ {2}prepare: '(.*)'$/m.exec(read(".no-mistakes.yaml"))?.[1] ?? "";
  const testScript = (JSON.parse(read("package.json")) as { scripts: Record<string, string> }).scripts.test ?? "";
  assert.match(testScript, /PYTHONPATH=\.pydeps python3 -m unittest/);
  assert.match(prepare, /python3 -m pip install --target \.pydeps -r tools\/requirements\.txt/);
});
