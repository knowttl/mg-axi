import assert from "node:assert/strict";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join, relative } from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "node:test";

const root = fileURLToPath(new URL("..", import.meta.url));
const gateName = /(?<![.\w/-])no-mistakes(?![\w-])/i;

const markdownUnder = (dir: string): string[] =>
  readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const path = join(dir, entry.name);
    if (entry.isDirectory()) return entry.name === "design" ? [] : markdownUnder(path);
    return entry.name.endsWith(".md") && !/^CHANGELOG/i.test(entry.name) ? [path] : [];
  });

test("instruction files and docs do not name the retired gate and its config file is gone", () => {
  const rootFiles = ["AGENTS.md", "CLAUDE.md", "CONTRIBUTING.md", "README.md"].map((name) => join(root, name)).filter(existsSync);
  const docsDir = join(root, "docs");
  const files = [...rootFiles, ...(existsSync(docsDir) ? markdownUnder(docsDir) : [])];
  const offenders = files.flatMap((file) =>
    readFileSync(file, "utf8")
      .split(/\r?\n/)
      .flatMap((line, index) => (gateName.test(line) ? [`${relative(root, file)}:${index + 1}`] : [])),
  );
  if (existsSync(join(root, ".no-mistakes.yaml"))) offenders.push(".no-mistakes.yaml");
  assert.deepEqual(offenders, [], `retired gate still referenced at: ${offenders.join(", ")}`);
});
