import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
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

test("leaf source file selects stem and CLI integration tests without running the full suite", () => {
  const plan = planSelectiveRun(["src/entra-domains.ts"], repoRoot);
  assert.equal(plan.mode, "selective");
  assert.ok(plan.tests.includes("test/entra-domains.test.ts"));
  assert.ok(plan.tests.includes("test/list-totals-wiring.test.ts"));
  assert.ok(plan.tests.includes("test/cli.test.ts"));
  assert.equal(plan.tests.includes("test/entra-users.test.ts"), false);
  assert.equal(plan.tests.includes("test/entra-groups.test.ts"), false);
});

test("leaf source file follows direct dist references from other tests", () => {
  const plan = planSelectiveRun(["src/entra-roles.ts"], repoRoot);
  assert.equal(plan.mode, "selective");
  assert.ok(plan.tests.includes("test/entra-roles.test.ts"));
  assert.ok(plan.tests.includes("test/graph-session.test.ts"));
  assert.ok(plan.tests.includes("test/list-totals-wiring.test.ts"));
});

test("leaf source file follows reverse imports across src modules", () => {
  const grantsPlan = planSelectiveRun(["src/entra-grants.ts"], repoRoot);
  assert.equal(grantsPlan.mode, "selective");
  assert.ok(grantsPlan.tests.includes("test/entra-grants.test.ts"));
  assert.ok(grantsPlan.tests.includes("test/entra-apps.test.ts"));
  assert.ok(grantsPlan.tests.includes("test/agent-guide.test.ts"));

  const mailOutputPlan = planSelectiveRun(["src/mail-output.ts"], repoRoot);
  assert.equal(mailOutputPlan.mode, "selective");
  assert.ok(mailOutputPlan.tests.includes("test/mail-messages.test.ts"));
  assert.ok(mailOutputPlan.tests.includes("test/mail-metadata.test.ts"));
  assert.ok(mailOutputPlan.tests.includes("test/mail-message-writes.test.ts"));
  assert.ok(mailOutputPlan.tests.includes("test/mail-folder-writes.test.ts"));
  assert.ok(mailOutputPlan.tests.includes("test/mail-rule-writes.test.ts"));
  assert.ok(mailOutputPlan.tests.includes("test/mail-mailbox.test.ts"));
});

test("entra-groups selects stem, dist-reference, and CLI guide tests", () => {
  const plan = planSelectiveRun(["src/entra-groups.ts"], repoRoot);
  assert.equal(plan.mode, "selective");
  assert.ok(plan.tests.includes("test/agent-guide.test.ts"));
  assert.ok(plan.tests.includes("test/entra-groups.test.ts"));
  assert.ok(plan.tests.includes("test/runtime-index.test.ts"));
  assert.ok(plan.tests.includes("test/list-totals-wiring.test.ts"));
});

test("entra-audit-logs selects provisioning CLI tests via CLI command coverage", () => {
  const plan = planSelectiveRun(["src/entra-audit-logs.ts"], repoRoot);
  assert.equal(plan.mode, "selective");
  assert.ok(plan.tests.includes("test/entra-audit-logs.test.ts"));
  assert.ok(plan.tests.includes("test/entra-provisioning.test.ts"));
  assert.ok(plan.tests.includes("test/entra-risk.test.ts"));
  assert.ok(plan.tests.includes("test/entra-workload-risk.test.ts"));
});

test("follows direct src imports and transitive test helper imports even when stem test exists", t => {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-selective-transitive-"));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  mkdirSync(join(dir, "src"), { recursive: true });
  mkdirSync(join(dir, "test", "helpers"), { recursive: true });

  writeFileSync(join(dir, "src", "leaf.ts"), "export const value = 1;\n");
  writeFileSync(join(dir, "src", "other.ts"), "export const other = 2;\n");
  writeFileSync(join(dir, "test", "leaf.test.ts"), 'import { value } from "../src/leaf.ts";\n');
  writeFileSync(join(dir, "test", "direct-src-consumer.test.ts"), 'import { value } from "../src/leaf.ts";\n');
  writeFileSync(join(dir, "test", "helpers", "bridge.ts"), 'export { value } from "../../src/leaf.ts";\n');
  writeFileSync(join(dir, "test", "helper-consumer.test.ts"), 'import { value } from "./helpers/bridge.ts";\n');
  writeFileSync(join(dir, "test", "unrelated.test.ts"), 'import { other } from "../src/other.ts";\n');

  const plan = planSelectiveRun(["src/leaf.ts"], dir);
  assert.equal(plan.mode, "selective");
  assert.deepEqual(plan.tests, [
    "test/direct-src-consumer.test.ts",
    "test/helper-consumer.test.ts",
    "test/leaf.test.ts",
  ]);
});

test("accounts for CLI integration tests and fails closed when CLI command coverage is unknown", t => {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-selective-cli-"));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  mkdirSync(join(dir, "src"), { recursive: true });
  mkdirSync(join(dir, "test"), { recursive: true });

  writeFileSync(join(dir, "src", "alpha.ts"), "export function runAlpha() { return 1; }\n");
  writeFileSync(join(dir, "src", "beta.ts"), "export function runBeta() { return 2; }\n");
  writeFileSync(join(dir, "src", "untracked-dispatch.ts"), "export function runMystery() { return 3; }\n");
  writeFileSync(
    join(dir, "src", "cli.ts"),
    [
      'import { runAlpha } from "./alpha.js";',
      'import { runBeta } from "./beta.js";',
      'import { runMystery } from "./untracked-dispatch.js";',
      "export function dispatch(leaf: { path: string }) {",
      '  if (leaf.path === "entra alpha list") return runAlpha();',
      '  if (leaf.path === "entra beta list") return runBeta();',
      "  return runMystery();",
      "}",
    ].join("\n"),
  );
  writeFileSync(join(dir, "test", "alpha.test.ts"), 'import { runAlpha } from "../src/alpha.ts";\n');
  writeFileSync(join(dir, "test", "cli-alpha-journey.test.ts"), 'import { dispatch } from "../dist/cli.js";\ndispatch({ path: "entra alpha list" });\n');
  writeFileSync(join(dir, "test", "cli-beta-journey.test.ts"), 'import { dispatch } from "../dist/cli.js";\ndispatch({ path: "entra beta list" });\n');
  writeFileSync(join(dir, "test", "cli-opaque-journey.test.ts"), 'import { dispatch } from "../dist/cli.js";\nconst dynamic = process.env.CMD ?? "";\ndispatch({ path: dynamic });\n');
  writeFileSync(join(dir, "test", "untracked-dispatch.test.ts"), 'import { runMystery } from "../src/untracked-dispatch.ts";\n');

  const alphaPlan = planSelectiveRun(["src/alpha.ts"], dir);
  assert.equal(alphaPlan.mode, "selective");
  assert.deepEqual(alphaPlan.tests, [
    "test/alpha.test.ts",
    "test/cli-alpha-journey.test.ts",
    "test/cli-opaque-journey.test.ts",
  ]);

  const mysteryPlan = planSelectiveRun(["src/untracked-dispatch.ts"], dir);
  assert.equal(mysteryPlan.mode, "full");
  assert.ok(mysteryPlan.triggerFiles.includes("src/untracked-dispatch.ts"));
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

test("docs-only diffs skip tests for all Markdown files", () => {
  for (const docs of [
    ["README.md"],
    ["CONTRIBUTING.md", "docs/execution.md"],
    ["docs/writes.md"],
    ["docs/agent-guide.md"],
    ["docs/commands.md"],
    ["docs/coverage.md"],
    ["skills/mg-axi/SKILL.md"],
  ]) {
    const plan = planSelectiveRun(docs, repoRoot);
    assert.equal(plan.mode, "skip");
    assert.equal(plan.reason, "docs-only diff");
  }
});

test("mixed docs and leaf source selects only the leaf source tests", () => {
  const plan = planSelectiveRun(["README.md", "docs/agent-guide.md", "src/entra-domains.ts"], repoRoot);
  assert.equal(plan.mode, "selective");
  assert.ok(plan.tests.includes("test/entra-domains.test.ts"));
  assert.ok(plan.tests.includes("test/list-totals-wiring.test.ts"));
});

test("empty diff skips tests", () => {
  const plan = planSelectiveRun([], repoRoot);
  assert.equal(plan.mode, "skip");
});

test("CLI skips tests and exits zero for docs-only diffs including listed Markdown files", () => {
  for (const docFile of ["README.md", "docs/agent-guide.md"]) {
    const result = spawnSync(process.execPath, ["tools/selective-test.ts", "--files", docFile], {
      cwd: repoRoot,
      encoding: "utf8",
    });
    assert.equal(result.status, 0);
    assert.match(result.stdout, /docs-only diff.*skipping tests/i);
  }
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
