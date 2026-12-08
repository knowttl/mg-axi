import assert from "node:assert/strict";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "node:test";
import { scanForGateName } from "../tools/gate-name-scan.ts";

const root = fileURLToPath(new URL("..", import.meta.url));

test("instruction files and docs do not name the retired gate and its config file is gone", () => {
  const offenders = scanForGateName(root);
  assert.deepEqual(offenders, [], `retired gate still referenced at: ${offenders.join(", ")}`);
});

test("gate scan skips only the top-level docs/design directory", () => {
  const dir = mkdtempSync(join(tmpdir(), "gate-scan-"));
  try {
    for (const path of ["docs/design", "docs/guide/design"]) mkdirSync(join(dir, path), { recursive: true });
    writeFileSync(join(dir, "docs/design/notes.md"), "no-mistakes\n");
    writeFileSync(join(dir, "docs/guide/design/page.md"), "ok\nno-mistakes\n");
    assert.deepEqual(scanForGateName(dir), ["docs/guide/design/page.md:2"]);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
