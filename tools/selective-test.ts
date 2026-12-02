import { spawnSync } from "node:child_process";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { basename, dirname, join, normalize, posix, relative, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

export const PURE_DOC_FILES = new Set([
  "README.md",
  "CONTRIBUTING.md",
  "PLAN.md",
  "SECURITY.md",
  "LICENSE",
  "CHANGELOG.md",
]);

export const GENERATED_DOC_TESTS: Record<string, string[]> = {
  "docs/agent-guide.md": ["test/agent-guide.test.ts"],
  "docs/commands.md": ["test/pack.test.ts"],
  "docs/coverage.md": ["test/pack.test.ts"],
  "skills/mg-axi/SKILL.md": ["test/pack.test.ts"],
};

export const SHARED_FALLBACK_FILES = new Set([
  "package.json",
  "pnpm-lock.yaml",
  "tsconfig.json",
  "tsconfig.test.json",
  "axi-credential.schema.json",
  ".no-mistakes.yaml",
  "src/cli.ts",
  "src/catalogue.ts",
  "src/graph-session.ts",
  "src/profiles.ts",
  "src/list-totals.ts",
  "src/mutations.ts",
  "src/auth.ts",
  "src/app-auth.ts",
  "src/auth-status.ts",
  "src/api.ts",
  "src/credentials.ts",
  "src/secrets.ts",
  "src/paths.ts",
  "src/private-file.ts",
  "src/redact.ts",
  "src/response-diagnostics.ts",
  "src/response-shape-error.ts",
  "src/runtime-index.ts",
  "src/version.ts",
  "src/invocation.ts",
  "src/docs.ts",
  "src/setup.ts",
  "src/home.ts",
  "src/mail-authorization.ts",
]);

export const SHARED_FALLBACK_PREFIXES = [
  "src/bin/",
  "test/fixtures/",
  "tools/",
  "inventory/",
];

export const EXTRA_SRC_TESTS: Record<string, string[]> = {
  "src/entra-audit-logs.ts": ["test/entra-provisioning.test.ts", "test/agent-guide.test.ts"],
  "src/entra-risk.ts": ["test/entra-workload-risk.test.ts", "test/agent-guide.test.ts"],
  "src/entra-users.ts": ["test/agent-guide.test.ts"],
  "src/entra-groups.ts": ["test/agent-guide.test.ts"],
  "src/entra-apps.ts": ["test/agent-guide.test.ts"],
  "src/entra-grants.ts": ["test/agent-guide.test.ts"],
  "src/mail-folders.ts": ["test/mail-mailbox.test.ts"],
  "src/mail-messages.ts": ["test/mail-mailbox.test.ts"],
  "src/mail-message-show.ts": ["test/mail-messages.test.ts", "test/mail-mailbox.test.ts"],
  "src/mail-metadata.ts": ["test/mail-mailbox.test.ts"],
  "src/kusto-modules.d.ts": ["test/security-hunting.test.ts"],
};

export type SelectivePlan =
  | { mode: "skip"; reason: string; changedFiles: string[] }
  | { mode: "full"; reason: string; triggerFiles: string[]; changedFiles: string[] }
  | { mode: "selective"; tests: string[]; checkDocs: boolean; changedFiles: string[] };

function toPosix(filePath: string): string {
  return filePath.replace(/\\/g, "/").replace(/^\.\//, "");
}

function isPureDoc(filePath: string): boolean {
  if (PURE_DOC_FILES.has(filePath)) return true;
  if (filePath.startsWith("docs/") && filePath.endsWith(".md") && !(filePath in GENERATED_DOC_TESTS)) {
    return true;
  }
  return false;
}

export function isSharedFallbackFile(filePath: string): boolean {
  if (SHARED_FALLBACK_FILES.has(filePath)) return true;
  return SHARED_FALLBACK_PREFIXES.some(prefix => filePath.startsWith(prefix));
}

function listTsFiles(dir: string, repoRoot: string): string[] {
  if (!existsSync(dir)) return [];
  const results: string[] = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) {
      results.push(...listTsFiles(full, repoRoot));
    } else if (entry.name.endsWith(".ts")) {
      results.push(toPosix(relative(repoRoot, full)));
    }
  }
  return results.sort();
}

function listTestFiles(repoRoot: string): string[] {
  const testDir = join(repoRoot, "test");
  if (!existsSync(testDir)) return [];
  return readdirSync(testDir)
    .filter(name => name.endsWith(".test.ts"))
    .sort()
    .map(name => `test/${name}`);
}

function extractRelativeSpecifiers(source: string): string[] {
  const specifiers: string[] = [];
  const pattern = /(?:from\s+|import\s*\(\s*|import\s+)["'](\.\.?\/[^"']+)["']/g;
  for (const match of source.matchAll(pattern)) {
    if (match[1]) specifiers.push(match[1]);
  }
  return specifiers;
}

function buildReverseSrcImports(repoRoot: string): Map<string, Set<string>> {
  const srcFiles = listTsFiles(join(repoRoot, "src"), repoRoot);
  const reverse = new Map<string, Set<string>>();
  for (const file of srcFiles) reverse.set(file, new Set());
  for (const file of srcFiles) {
    if (file === "src/cli.ts") continue;
    const content = readFileSync(join(repoRoot, file), "utf8");
    for (const specifier of extractRelativeSpecifiers(content)) {
      const target = toPosix(posix.normalize(posix.join(posix.dirname(file), specifier))).replace(/\.js$/, ".ts");
      const callers = reverse.get(target);
      if (callers) callers.add(file);
    }
  }
  return reverse;
}

function buildDistReferencesByTest(repoRoot: string, testFiles: string[]): Map<string, Set<string>> {
  const bySrc = new Map<string, Set<string>>();
  const pattern = /["'`](?:\.\.\/|\.\/)?dist\/([^"'`\s)]+\.js)["'`]/g;
  for (const testFile of testFiles) {
    const content = readFileSync(join(repoRoot, testFile), "utf8");
    for (const match of content.matchAll(pattern)) {
      const distRel = match[1];
      if (!distRel || distRel === "cli.js" || distRel.startsWith("bin/")) continue;
      const srcPath = `src/${distRel.replace(/\.js$/, ".ts")}`;
      let set = bySrc.get(srcPath);
      if (!set) {
        set = new Set();
        bySrc.set(srcPath, set);
      }
      set.add(testFile);
    }
  }
  return bySrc;
}

export function planSelectiveRun(rawChangedFiles: string[], repoRoot: string): SelectivePlan {
  const changedFiles = [...new Set(rawChangedFiles.map(toPosix).filter(Boolean))].sort();
  if (changedFiles.length === 0) {
    return { mode: "skip", reason: "no changed files against base", changedFiles };
  }

  const nonDocFiles = changedFiles.filter(file => !isPureDoc(file));
  if (nonDocFiles.length === 0) {
    return { mode: "skip", reason: "docs-only diff", changedFiles };
  }

  const directShared = nonDocFiles.filter(isSharedFallbackFile);
  if (directShared.length > 0) {
    return {
      mode: "full",
      reason: "shared or core files changed",
      triggerFiles: directShared,
      changedFiles,
    };
  }

  const allTests = listTestFiles(repoRoot);
  const allTestSet = new Set(allTests);
  const reverseSrc = buildReverseSrcImports(repoRoot);
  const distRefs = buildDistReferencesByTest(repoRoot, allTests);

  const selected = new Set<string>();
  let checkDocs = false;

  for (const file of nonDocFiles) {
    if (file in GENERATED_DOC_TESTS) {
      checkDocs = true;
      for (const testFile of GENERATED_DOC_TESTS[file] ?? []) {
        if (allTestSet.has(testFile)) selected.add(testFile);
      }
      continue;
    }

    if (/^test\/[^/]+\.test\.ts$/.test(file)) {
      if (allTestSet.has(file)) selected.add(file);
      continue;
    }

    if (file.startsWith("src/") && file.endsWith(".ts")) {
      if (!existsSync(join(repoRoot, file))) {
        return {
          mode: "full",
          reason: "deleted source file",
          triggerFiles: [file],
          changedFiles,
        };
      }
      const visited = new Set<string>([file]);
      const queue = [file];
      while (queue.length > 0) {
        const current = queue.shift()!;
        for (const caller of reverseSrc.get(current) ?? []) {
          if (isSharedFallbackFile(caller)) {
            return {
              mode: "full",
              reason: `changed source reaches shared module ${caller}`,
              triggerFiles: [file, caller],
              changedFiles,
            };
          }
          if (!visited.has(caller)) {
            visited.add(caller);
            queue.push(caller);
          }
        }
      }

      let matchedForFile = 0;
      for (const affectedSrc of visited) {
        const stemTest = `test/${basename(affectedSrc, ".ts")}.test.ts`;
        if (allTestSet.has(stemTest)) {
          selected.add(stemTest);
          matchedForFile++;
        }
        for (const refTest of distRefs.get(affectedSrc) ?? []) {
          selected.add(refTest);
          matchedForFile++;
        }
        for (const extraTest of EXTRA_SRC_TESTS[affectedSrc] ?? []) {
          if (allTestSet.has(extraTest)) {
            selected.add(extraTest);
            matchedForFile++;
          }
        }
      }

      if (matchedForFile === 0) {
        return {
          mode: "full",
          reason: `unmapped source file ${file}`,
          triggerFiles: [file],
          changedFiles,
        };
      }
      continue;
    }

    return {
      mode: "full",
      reason: `unmapped file ${file}`,
      triggerFiles: [file],
      changedFiles,
    };
  }

  const tests = [...selected].sort();
  if (tests.length === 0) {
    return { mode: "skip", reason: "no remaining test files to run", changedFiles };
  }

  return { mode: "selective", tests, checkDocs, changedFiles };
}

export function collectChangedFiles(repoRoot: string, baseRef: string): { ok: true; files: string[] } | { ok: false; reason: string } {
  const mergeBase = spawnSync("git", ["merge-base", baseRef, "HEAD"], {
    cwd: repoRoot,
    encoding: "utf8",
  });
  if (mergeBase.status !== 0 || !mergeBase.stdout.trim()) {
    return { ok: false, reason: `cannot resolve merge-base with ${baseRef}` };
  }
  const baseCommit = mergeBase.stdout.trim();

  const diff = spawnSync("git", ["diff", "--name-only", "--no-renames", "-z", baseCommit], {
    cwd: repoRoot,
    encoding: "utf8",
  });
  if (diff.status !== 0) {
    return { ok: false, reason: `git diff against ${baseRef} failed` };
  }

  const untracked = spawnSync("git", ["ls-files", "--others", "--exclude-standard", "-z"], {
    cwd: repoRoot,
    encoding: "utf8",
  });
  if (untracked.status !== 0) {
    return { ok: false, reason: "git ls-files for untracked files failed" };
  }

  const files = [
    ...diff.stdout.split("\0").filter(Boolean),
    ...untracked.stdout.split("\0").filter(Boolean),
  ];
  return { ok: true, files };
}

function runStep(command: string, args: string[], cwd: string): number {
  const result = spawnSync(command, args, { cwd, stdio: "inherit" });
  if (result.error) throw result.error;
  return result.status ?? 1;
}

function tscBinary(repoRoot: string): string {
  const local = join(repoRoot, "node_modules", ".bin", process.platform === "win32" ? "tsc.cmd" : "tsc");
  return existsSync(local) ? local : "tsc";
}

function runBuildAndTypecheck(repoRoot: string, checkDocs: boolean): number {
  const node = process.execPath;
  const tsc = tscBinary(repoRoot);
  const steps: [string, string[]][] = [
    [node, ["tools/generate-runtime-index.ts"]],
    [tsc, ["-p", "tsconfig.json"]],
    [tsc, ["-p", "tsconfig.test.json"]],
  ];
  if (checkDocs) {
    steps.push([node, ["tools/generate-runtime-index.ts", "--check"]]);
    steps.push([node, ["tools/generate-docs.ts", "--check"]]);
  }
  for (const [cmd, args] of steps) {
    const code = runStep(cmd, args, repoRoot);
    if (code !== 0) return code;
  }
  return 0;
}

function parseCliArgs(argv: string[]): { baseRef: string; dryRun: boolean; files?: string[] } {
  let baseRef = "origin/main";
  let dryRun = false;
  let files: string[] | undefined;
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === "--base" && argv[i + 1]) {
      baseRef = argv[++i]!;
    } else if (arg === "--dry-run") {
      dryRun = true;
    } else if (arg === "--files") {
      files = [];
      while (i + 1 < argv.length && !argv[i + 1]!.startsWith("--")) {
        files.push(argv[++i]!);
      }
    }
  }
  return { baseRef, dryRun, files };
}

function main() {
  const repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..");
  const { baseRef, dryRun, files } = parseCliArgs(process.argv.slice(2));

  let plan: SelectivePlan;
  if (files !== undefined) {
    plan = planSelectiveRun(files, repoRoot);
  } else {
    const diff = collectChangedFiles(repoRoot, baseRef);
    if (!diff.ok) {
      plan = { mode: "full", reason: diff.reason, triggerFiles: [], changedFiles: [] };
    } else {
      plan = planSelectiveRun(diff.files, repoRoot);
    }
  }

  if (dryRun) {
    process.stdout.write(`${JSON.stringify(plan, null, 2)}\n`);
    return;
  }

  if (plan.mode === "skip") {
    process.stdout.write(`test:selective: ${plan.reason} (${plan.changedFiles.length} file(s)); skipping tests.\n`);
    return;
  }

  if (plan.mode === "full") {
    const detail = plan.triggerFiles.length > 0 ? ` [${plan.triggerFiles.join(", ")}]` : "";
    process.stdout.write(`test:selective: full-suite fallback (${plan.reason}${detail}).\n`);
    const prepCode = runBuildAndTypecheck(repoRoot, false);
    if (prepCode !== 0) {
      process.exitCode = prepCode;
      return;
    }
    const allTests = listTestFiles(repoRoot);
    process.exitCode = runStep(
      process.execPath,
      ["tools/isolated-home.ts", process.execPath, "--test", "--test-concurrency=4", ...allTests],
      repoRoot,
    );
    return;
  }

  process.stdout.write(`test:selective: running ${plan.tests.length} test file(s): ${plan.tests.join(", ")}\n`);
  const prepCode = runBuildAndTypecheck(repoRoot, plan.checkDocs);
  if (prepCode !== 0) {
    process.exitCode = prepCode;
    return;
  }
  process.exitCode = runStep(
    process.execPath,
    ["tools/isolated-home.ts", process.execPath, "--test", "--test-concurrency=4", ...plan.tests],
    repoRoot,
  );
}

const isEntrypoint = process.argv[1] !== undefined && import.meta.url === pathToFileURL(normalize(resolve(process.argv[1]))).href;
if (isEntrypoint) {
  main();
}
