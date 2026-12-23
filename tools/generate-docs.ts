// Regenerate PACK-01 release records from their single sources in src/.
// Usage: node tools/generate-docs.ts [--check]
// --check exits 1 when a committed file differs instead of rewriting it.
// Build first: this imports the compiled catalogue and inventory readers.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { agentGuideDocument, capabilityDocument, commandDocument, commandEffectsDocument, skillDocument } from "../dist/docs.js";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const skillPath = join(root, "skills", "mg-axi", "SKILL.md");
const coveragePath = join(root, "docs", "coverage.md");
const agentGuidePath = join(root, "docs", "agent-guide.md");
const agentGuide = agentGuideDocument();

const commandsPath = join(root, "docs", "commands.md");
const commands = commandDocument();
const effectsPath = join(root, "command-effects.json");
const effects = commandEffectsDocument();

const check = process.argv.includes("--check");
function readOptional(path: string): string | undefined {
  try { return readFileSync(path, "utf8").replace(/\r\n/g, "\n"); } catch { return undefined; }
}
const skill = skillDocument();
const coverage = capabilityDocument();
if (check) {
  const stale = [
    ...(readFileSync(agentGuidePath, "utf8").replace(/\r\n/g, "\n") === agentGuide ? [] : [agentGuidePath]),
    ...(readFileSync(commandsPath, "utf8").replace(/\r\n/g, "\n") === commands ? [] : [commandsPath]),
    ...(readOptional(effectsPath) === effects ? [] : [effectsPath]),
    ...(readFileSync(skillPath, "utf8").replace(/\r\n/g, "\n") === skill ? [] : [skillPath]),
    ...(readFileSync(coveragePath, "utf8").replace(/\r\n/g, "\n") === coverage ? [] : [coveragePath]),
  ];
  if (stale.length > 0) {
    process.stderr.write(`Stale generated docs: ${stale.join(", ")}. Run: node tools/generate-docs.ts\n`);
    process.exit(1);
  }
} else {
  writeFileSync(agentGuidePath, agentGuide);
  writeFileSync(commandsPath, commands);
  writeFileSync(effectsPath, effects);
  writeFileSync(skillPath, skill);
  writeFileSync(coveragePath, coverage);
}
