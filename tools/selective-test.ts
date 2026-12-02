import { spawnSync } from "node:child_process";
import { existsSync, readdirSync, readFileSync, statSync } from "node:fs";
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
  "src/kusto-modules.d.ts": ["test/security-hunting.test.ts"],
};

export type SelectivePlan =
  | { mode: "skip"; reason: string; changedFiles: string[] }
  | { mode: "full"; reason: string; triggerFiles: string[]; changedFiles: string[] }
  | { mode: "selective"; tests: string[]; changedFiles: string[] };

interface AnalyzedTest {
  file: string;
  directSrcs: Set<string>;
  usesCli: boolean;
  combinedText: string;
  opaqueCli: boolean;
}

interface CliDispatchInfo {
  importedSrcs: Set<string>;
  commandsBySrc: Map<string, Set<string>>;
  allCommands: Set<string>;
}

const CLI_ENTRYPOINT_SRCS = new Set([
  "src/cli.ts",
  "src/bin/mg-axi.ts",
  "src/bin/mg-axi-hook.ts",
]);

function toPosix(filePath: string): string {
  return filePath.replace(/\\/g, "/").replace(/^\.\//, "");
}

function isDocFile(filePath: string): boolean {
  if (PURE_DOC_FILES.has(filePath)) return true;
  return filePath.endsWith(".md");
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
  const runtimeSource = source.replace(/^\s*import\s+type\b[^;\n]*;?/gm, "");
  const pattern = /(?:from\s+|import\s*\(\s*|import\s+)["'](\.\.?\/[^"']+)["']/g;
  for (const match of runtimeSource.matchAll(pattern)) {
    if (match[1]) specifiers.push(match[1]);
  }
  return specifiers;
}

function resolveExistingFile(repoRoot: string, fromFile: string, specifier: string): string | undefined {
  const base = toPosix(posix.normalize(posix.join(posix.dirname(fromFile), specifier)));
  const candidates = [base];
  if (base.endsWith(".js")) {
    candidates.push(base.replace(/\.js$/, ".ts"), base.replace(/\.js$/, ".mts"), base.replace(/\.js$/, ".mjs"));
  } else if (!/\.[a-z]+$/i.test(base)) {
    candidates.push(`${base}.ts`, `${base}.mts`, `${base}.mjs`, `${base}.js`);
  }
  for (const candidate of candidates) {
    const full = join(repoRoot, candidate);
    if (existsSync(full) && statSync(full).isFile()) {
      return candidate;
    }
  }
  return undefined;
}

function mapPathToSrc(relPath: string): string | undefined {
  const cleaned = toPosix(relPath);
  if (cleaned.startsWith("dist/")) {
    return `src/${cleaned.slice("dist/".length).replace(/\.(?:m?js)$/, ".ts")}`;
  }
  if (cleaned.startsWith("src/") && cleaned.endsWith(".ts")) {
    return cleaned;
  }
  return undefined;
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

function escapeRegex(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function textMentionsCommand(text: string, command: string): boolean {
  if (command.startsWith("prefix:")) {
    const prefix = command.slice("prefix:".length).trim();
    const escapedPrefix = escapeRegex(prefix);
    return new RegExp(`["'\`]${escapedPrefix}(?:\\s|["'\`])`).test(text);
  }
  if (text.includes(command)) return true;
  const tokens = command.split(" ");
  const quoted = tokens.map(token => `["'\`]${escapeRegex(token)}["'\`]`);
  if (new RegExp(quoted.join("\\s*,\\s*")).test(text)) return true;
  if (tokens.length >= 3 && (tokens[0] === "mail" || tokens[0] === "entra")) {
    const suffix = quoted.slice(1).join("\\s*,\\s*");
    if (new RegExp(suffix).test(text) && new RegExp(`["'\`]${escapeRegex(tokens[0]!)}["'\`]`).test(text)) {
      return true;
    }
  }
  return false;
}

function extractCliCommands(repoRoot: string): CliDispatchInfo {
  const cliPath = join(repoRoot, "src", "cli.ts");
  const importedSrcs = new Set<string>();
  const commandsBySrc = new Map<string, Set<string>>();
  const allCommands = new Set<string>();
  if (!existsSync(cliPath)) {
    return { importedSrcs, commandsBySrc, allCommands };
  }

  const cli = readFileSync(cliPath, "utf8");
  const symToSrc = new Map<string, string>();
  for (const match of cli.matchAll(/import\s*\{([^}]+)\}\s*from\s*["']\.\/([^"']+)\.(?:js|ts)["']/g)) {
    const src = `src/${match[2]}.ts`;
    importedSrcs.add(src);
    for (const part of match[1]!.split(",")) {
      const cleaned = part.trim();
      if (!cleaned || cleaned.startsWith("type ")) continue;
      const alias = cleaned.split(/\s+as\s+/).pop()!.trim();
      if (alias) symToSrc.set(alias, src);
    }
  }

  const lines = cli.split("\n");
  const scopeStack: { depth: number; paths: string[] }[] = [];
  const switchStack: { depth: number; guardPaths: string[]; seenCases: Set<string>; currentCase: string[] | null }[] = [];
  let depth = 0;

  for (const line of lines) {
    const isIfLine = /^\s*(?:else\s+)?if\s*\(/.test(line);
    const ifPaths = isIfLine && !line.includes("!")
      ? [...line.matchAll(/leaf\.path\s*===\s*"([^"]+)"/g)].map(m => m[1]!)
      : [];
    const arrMatch = isIfLine && !line.includes("![")
      ? line.match(/\[((?:"[^"]+"\s*,?\s*)+)\]\.includes\(leaf\.path\)/)
      : null;
    const arrPaths = arrMatch ? [...arrMatch[1]!.matchAll(/"([^"]+)"/g)].map(m => m[1]!) : [];
    const startsWithMatch = isIfLine && !line.includes("!")
      ? line.match(/leaf\.path\.startsWith\("([^"]+)"\)/)
      : null;
    const caseMatch = line.match(/\bcase\s+"([^"]+)"\s*:/);
    const isDefault = /\bdefault\s*:/.test(line);
    const isSwitch = /\bswitch\s*\(\s*leaf\.path\s*\)/.test(line);

    let linePaths: string[] | null = null;
    if (ifPaths.length > 0) linePaths = ifPaths;
    else if (arrPaths.length > 0) linePaths = arrPaths;
    else if (startsWithMatch?.[1]) linePaths = [`prefix:${startsWithMatch[1]}`];

    if (caseMatch?.[1] && switchStack.length > 0) {
      const sw = switchStack[switchStack.length - 1]!;
      sw.seenCases.add(caseMatch[1]);
      sw.currentCase = [caseMatch[1]];
    } else if (isDefault && switchStack.length > 0) {
      const sw = switchStack[switchStack.length - 1]!;
      const remaining = sw.guardPaths.filter(p => !sw.seenCases.has(p));
      sw.currentCase = remaining.length > 0 ? remaining : sw.guardPaths;
    }

    let effective: string[] = [];
    if (switchStack.length > 0 && switchStack[switchStack.length - 1]!.currentCase) {
      effective = switchStack[switchStack.length - 1]!.currentCase!;
    } else if (linePaths) {
      effective = linePaths;
    } else {
      for (let j = scopeStack.length - 1; j >= 0; j--) {
        if (scopeStack[j]!.paths.length > 0) {
          effective = scopeStack[j]!.paths;
          break;
        }
      }
    }

    for (const call of line.matchAll(/\b([A-Za-z_][A-Za-z0-9_]*)\s*\(/g)) {
      const src = symToSrc.get(call[1]!);
      if (src && effective.length > 0) {
        let cmds = commandsBySrc.get(src);
        if (!cmds) {
          cmds = new Set();
          commandsBySrc.set(src, cmds);
        }
        for (const cmd of effective) {
          cmds.add(cmd);
          if (!cmd.startsWith("prefix:")) allCommands.add(cmd);
        }
      }
    }

    const opens = (line.match(/\{/g) ?? []).length;
    const closes = (line.match(/\}/g) ?? []).length;

    if (opens > closes) {
      if (isSwitch) {
        let guard: string[] = [];
        for (let j = scopeStack.length - 1; j >= 0; j--) {
          if (scopeStack[j]!.paths.length > 0) {
            guard = scopeStack[j]!.paths;
            break;
          }
        }
        switchStack.push({ depth: depth + 1, guardPaths: guard, seenCases: new Set(), currentCase: null });
      }
      if (linePaths) {
        scopeStack.push({ depth: depth + 1, paths: linePaths });
      }
    }
    depth += opens - closes;
    while (scopeStack.length > 0 && scopeStack[scopeStack.length - 1]!.depth > depth) scopeStack.pop();
    while (switchStack.length > 0 && switchStack[switchStack.length - 1]!.depth > depth) switchStack.pop();
  }

  return { importedSrcs, commandsBySrc, allCommands };
}

function analyzeTests(repoRoot: string, testFiles: string[], allCliCommands: Set<string>): AnalyzedTest[] {
  const results: AnalyzedTest[] = [];
  const quotedPathPattern = /["'`]((?:\.\.\/|\.\/)?(?:dist|src|test\/fixtures|fixtures)\/[^"'`\s)]+)["'`]/g;

  for (const testFile of testFiles) {
    const directSrcs = new Set<string>();
    const visitedFiles = new Set<string>([testFile]);
    const queue = [testFile];
    const textParts: string[] = [];
    let usesCli = false;

    while (queue.length > 0) {
      const current = queue.shift()!;
      const absCurrent = join(repoRoot, current);
      if (!existsSync(absCurrent) || !statSync(absCurrent).isFile()) continue;
      const content = readFileSync(absCurrent, "utf8");
      textParts.push(content);

      if (content.includes("docs/agent-guide.md")) {
        const guidePath = join(repoRoot, "docs", "agent-guide.md");
        if (existsSync(guidePath)) textParts.push(readFileSync(guidePath, "utf8"));
      }

      for (const specifier of extractRelativeSpecifiers(content)) {
        const normRel = toPosix(posix.normalize(posix.join(posix.dirname(current), specifier)));
        const mappedSrc = mapPathToSrc(normRel);
        if (mappedSrc) {
          if (CLI_ENTRYPOINT_SRCS.has(mappedSrc)) {
            usesCli = true;
          } else {
            directSrcs.add(mappedSrc);
          }
          continue;
        }
        const resolved = resolveExistingFile(repoRoot, current, specifier);
        if (resolved && resolved.startsWith("test/") && !visitedFiles.has(resolved)) {
          visitedFiles.add(resolved);
          queue.push(resolved);
        }
      }

      const runtimeContent = content.replace(/^\s*import\s+type\b[^;\n]*;?/gm, "");
      for (const match of runtimeContent.matchAll(quotedPathPattern)) {
        const raw = match[1]!;
        const candidate = raw.startsWith(".")
          ? toPosix(posix.normalize(posix.join(posix.dirname(current), raw)))
          : toPosix(raw);
        const mappedSrc = mapPathToSrc(candidate);
        if (mappedSrc) {
          if (CLI_ENTRYPOINT_SRCS.has(mappedSrc)) {
            usesCli = true;
          } else {
            directSrcs.add(mappedSrc);
          }
          continue;
        }
        if (candidate.startsWith("test/") && !visitedFiles.has(candidate)) {
          const absCandidate = join(repoRoot, candidate);
          if (existsSync(absCandidate) && statSync(absCandidate).isFile()) {
            visitedFiles.add(candidate);
            queue.push(candidate);
          }
        }
      }
    }

    const combinedText = textParts.join("\n");
    let opaqueCli = false;
    if (usesCli && allCliCommands.size > 0) {
      let matchedAny = false;
      for (const cmd of allCliCommands) {
        if (textMentionsCommand(combinedText, cmd)) {
          matchedAny = true;
          break;
        }
      }
      opaqueCli = !matchedAny;
    } else if (usesCli) {
      opaqueCli = true;
    }

    results.push({ file: testFile, directSrcs, usesCli, combinedText, opaqueCli });
  }

  return results;
}

export function planSelectiveRun(rawChangedFiles: string[], repoRoot: string): SelectivePlan {
  const changedFiles = [...new Set(rawChangedFiles.map(toPosix).filter(Boolean))].sort();
  if (changedFiles.length === 0) {
    return { mode: "skip", reason: "no changed files against base", changedFiles };
  }

  const nonDocFiles = changedFiles.filter(file => !isDocFile(file));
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
  const cliInfo = extractCliCommands(repoRoot);
  const analyzedTests = analyzeTests(repoRoot, allTests, cliInfo.allCommands);

  const selected = new Set<string>();

  for (const file of nonDocFiles) {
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

        for (const analyzed of analyzedTests) {
          if (analyzed.directSrcs.has(affectedSrc)) {
            selected.add(analyzed.file);
            matchedForFile++;
          }
        }

        if (cliInfo.importedSrcs.has(affectedSrc)) {
          const cmds = cliInfo.commandsBySrc.get(affectedSrc);
          if (!cmds || cmds.size === 0) {
            return {
              mode: "full",
              reason: `cannot determine CLI command coverage for ${affectedSrc}`,
              triggerFiles: [file, affectedSrc],
              changedFiles,
            };
          }
          for (const analyzed of analyzedTests) {
            if (!analyzed.usesCli) continue;
            if (analyzed.opaqueCli) {
              selected.add(analyzed.file);
              matchedForFile++;
              continue;
            }
            for (const cmd of cmds) {
              if (textMentionsCommand(analyzed.combinedText, cmd)) {
                selected.add(analyzed.file);
                matchedForFile++;
                break;
              }
            }
          }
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

  return { mode: "selective", tests, changedFiles };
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

function runBuildAndTypecheck(repoRoot: string): number {
  const node = process.execPath;
  const tsc = tscBinary(repoRoot);
  const steps: [string, string[]][] = [
    [node, ["tools/generate-runtime-index.ts"]],
    [tsc, ["-p", "tsconfig.json"]],
    [tsc, ["-p", "tsconfig.test.json"]],
  ];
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
    const prepCode = runBuildAndTypecheck(repoRoot);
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
  const prepCode = runBuildAndTypecheck(repoRoot);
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
