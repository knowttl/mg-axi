import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join, relative } from "node:path";

const gateName = /(?<![.\w/-])no-mistakes(?![\w-])/i;
const rootFiles = ["AGENTS.md", "CLAUDE.md", "CONTRIBUTING.md", "README.md"];

const markdownUnder = (dir: string, skip: string): string[] =>
  readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    const path = join(dir, entry.name);
    if (entry.isDirectory()) return path === skip ? [] : markdownUnder(path, skip);
    return /\.(md|markdown)$/i.test(entry.name) && !/^CHANGELOG(\.[^.]+)?$/i.test(entry.name) ? [path] : [];
  });

export const scanForGateName = (root: string): string[] => {
  const docsDir = join(root, "docs");
  const files = [
    ...rootFiles.map((name) => join(root, name)).filter(existsSync),
    ...(existsSync(docsDir) ? markdownUnder(docsDir, join(docsDir, "design")) : []),
  ];
  const offenders = files.flatMap((file) =>
    readFileSync(file, "utf8")
      .split(/\r?\n/)
      .flatMap((line, index) => (gateName.test(line) ? [`${relative(root, file)}:${index + 1}`] : [])),
  );
  if (existsSync(join(root, ".no-mistakes.yaml"))) offenders.push(".no-mistakes.yaml");
  return offenders;
};
