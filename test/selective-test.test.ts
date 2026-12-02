import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import {
  SHARED_FALLBACK_FILES,
  SHARED_FALLBACK_PREFIXES,
  collectChangedFiles,
  isSharedFallbackFile,
  planSelectiveRun,
} from "../tools/selective-test.ts";

const repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..");

test("leaf source file selects only its matching tests", () => {
  const plan = planSelectiveRun(["src/entra-domains.ts"], repoRoot);
  assert.equal(plan.mode, "selective");
  assert.deepEqual(plan.tests, ["test/entra-domains.test.ts"]);
  assert.equal(plan.checkDocs, false);
});

test("leaf source file follows direct dist references from other tests", () => {
  const plan = planSelectiveRun(["src/entra-roles.ts"], repoRoot);
  assert.equal(plan.mode, "selective");
  assert.deepEqual(plan.tests, ["test/entra-roles.test.ts", "test/graph-session.test.ts"]);
});

test("leaf source file follows reverse imports across src modules", () => {
  const grantsPlan = planSelectiveRun(["src/entra-grants.ts"], repoRoot);
  assert.equal(grantsPlan.mode, "selective");
  assert.deepEqual(grantsPlan.tests, [
    "test/agent-guide.test.ts",
    "test/entra-apps.test.ts",
    "test/entra-grants.test.ts",
  ]);

  const mailOutputPlan = planSelectiveRun(["src/mail-output.ts"], repoRoot);
  assert.equal(mailOutputPlan.mode, "selective");
  assert.ok(mailOutputPlan.tests.includes("test/mail-messages.test.ts"));
  assert.ok(mailOutputPlan.tests.includes("test/mail-metadata.test.ts"));
  assert.ok(mailOutputPlan.tests.includes("test/mail-message-writes.test.ts"));
  assert.ok(mailOutputPlan.tests.includes("test/mail-folder-writes.test.ts"));
  assert.ok(mailOutputPlan.tests.includes("test/mail-rule-writes.test.ts"));
  assert.ok(mailOutputPlan.tests.includes("test/mail-mailbox.test.ts"));
});

test("entra-groups selects stem, dist-reference, and extra tests", () => {
  const plan = planSelectiveRun(["src/entra-groups.ts"], repoRoot);
  assert.equal(plan.mode, "selective");
  assert.deepEqual(plan.tests, [
    "test/agent-guide.test.ts",
    "test/entra-groups.test.ts",
    "test/runtime-index.test.ts",
  ]);
});

test("every explicit shared fallback file triggers the full suite", () => {
  for (const sharedFile of SHARED_FALLBACK_FILES) {
    assert.equal(isSharedFallbackFile(sharedFile), true, `expected ${sharedFile} to be shared`);
    const plan = planSelectiveRun([sharedFile], repoRoot);
    assert.equal(plan.mode, "full", `expected full-suite fallback for ${sharedFile}`);
    assert.ok(plan.triggerFiles.includes(sharedFile));
  }
});

test("every explicit shared fallback prefix triggers the full suite", () => {
  const samples: Record<string, string> = {
    "src/bin/": "src/bin/mg-axi.ts",
    "test/fixtures/": "test/fixtures/typed.ts",
    "tools/": "tools/isolated-home.ts",
    "inventory/": "inventory/operations.json",
  };
  for (const prefix of SHARED_FALLBACK_PREFIXES) {
    const sample = samples[prefix];
    assert.ok(sample, `missing test sample for shared prefix ${prefix}`);
    const plan = planSelectiveRun([sample], repoRoot);
    assert.equal(plan.mode, "full", `expected full-suite fallback for ${sample}`);
    assert.ok(plan.triggerFiles.includes(sample));
  }
});

test("source change whose reverse imports reach a shared module falls back to full suite", () => {
  const kqlPlan = planSelectiveRun(["src/kql.ts"], repoRoot);
  assert.equal(kqlPlan.mode, "full");
  assert.deepEqual(kqlPlan.triggerFiles, ["src/kql.ts", "src/graph-session.ts"]);

  const downloadPlan = planSelectiveRun(["src/mail-download.ts"], repoRoot);
  assert.equal(downloadPlan.mode, "full");
  assert.deepEqual(downloadPlan.triggerFiles, ["src/mail-download.ts", "src/mutations.ts"]);
});

test("unmapped or deleted source files fail closed to the full suite", () => {
  const unknownConfig = planSelectiveRun([".github/workflows/release-please.yml"], repoRoot);
  assert.equal(unknownConfig.mode, "full");

  const deletedSrc = planSelectiveRun(["src/nonexistent-module.ts"], repoRoot);
  assert.equal(deletedSrc.mode, "full");
});

test("pure docs-only diffs skip tests", () => {
  for (const docs of [["README.md"], ["CONTRIBUTING.md", "docs/execution.md"], ["docs/writes.md"]]) {
    const plan = planSelectiveRun(docs, repoRoot);
    assert.equal(plan.mode, "skip");
    assert.equal(plan.reason, "docs-only diff");
  }
});

test("generated docs select their verification tests and enable docs check", () => {
  const guidePlan = planSelectiveRun(["docs/agent-guide.md"], repoRoot);
  assert.equal(guidePlan.mode, "selective");
  assert.deepEqual(guidePlan.tests, ["test/agent-guide.test.ts"]);
  assert.equal(guidePlan.checkDocs, true);

  const skillPlan = planSelectiveRun(["skills/mg-axi/SKILL.md"], repoRoot);
  assert.equal(skillPlan.mode, "selective");
  assert.deepEqual(skillPlan.tests, ["test/pack.test.ts"]);
  assert.equal(skillPlan.checkDocs, true);
});

test("mixed docs and leaf source selects only the leaf source tests", () => {
  const plan = planSelectiveRun(["README.md", "src/entra-domains.ts"], repoRoot);
  assert.equal(plan.mode, "selective");
  assert.deepEqual(plan.tests, ["test/entra-domains.test.ts"]);
});

test("empty diff skips tests", () => {
  const plan = planSelectiveRun([], repoRoot);
  assert.equal(plan.mode, "skip");
});

test("CLI skips tests and exits zero for docs-only diffs", () => {
  const result = spawnSync(process.execPath, ["tools/selective-test.ts", "--files", "README.md"], {
    cwd: repoRoot,
    encoding: "utf8",
  });
  assert.equal(result.status, 0);
  assert.match(result.stdout, /docs-only diff.*skipping tests/i);
});

test("collectChangedFiles detects committed, unstaged, and untracked changes against base ref", t => {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-selective-git-"));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const git = (args: string[]) => {
    const r = spawnSync("git", args, { cwd: dir, encoding: "utf8" });
    assert.equal(r.status, 0, `git ${args.join(" ")} failed: ${r.stderr}`);
  };
  git(["init", "-b", "main"]);
  git(["config", "user.name", "Test"]);
  git(["config", "user.email", "test@example.invalid"]);
  writeFileSync(join(dir, "README.md"), "base\n");
  writeFileSync(join(dir, "a.ts"), "export const a = 1;\n");
  git(["add", "."]);
  git(["commit", "-m", "init"]);
  git(["update-ref", "refs/remotes/origin/main", "HEAD"]);

  git(["checkout", "-b", "feature"]);
  writeFileSync(join(dir, "a.ts"), "export const a = 2;\n");
  git(["add", "a.ts"]);
  git(["commit", "-m", "update a"]);

  writeFileSync(join(dir, "README.md"), "edited\n");
  writeFileSync(join(dir, "untracked.ts"), "export const u = 1;\n");

  const collected = collectChangedFiles(dir, "origin/main");
  assert.equal(collected.ok, true);
  assert.deepEqual([...collected.files].sort(), ["README.md", "a.ts", "untracked.ts"]);

  const missingBase = collectChangedFiles(dir, "origin/does-not-exist");
  assert.equal(missingBase.ok, false);
});
