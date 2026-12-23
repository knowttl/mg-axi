import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { LEAVES } from "../dist/catalogue.js";
import { commandEffectsDocument } from "../dist/docs.js";

type Effects = { tool: string; commands: { command: string; effect: string; note?: string }[] };
const committed: Effects = JSON.parse(readFileSync(new URL("../command-effects.json", import.meta.url), "utf8"));

test("the committed effect file matches the code that generates it", () => {
  assert.equal(readFileSync(new URL("../command-effects.json", import.meta.url), "utf8"), commandEffectsDocument());
  assert.equal(committed.tool, "mg-axi");
  assert.deepEqual(committed.commands.map(row => row.command), LEAVES.map(leaf => leaf.path));
});

test("every command that can change Graph state or save content is labelled a write", () => {
  const effect = new Map(committed.commands.map(row => [row.command, row.effect]));
  for (const leaf of LEAVES) {
    const method = leaf.operation?.split(":")[0];
    if (method !== undefined && method !== "GET" && leaf.path !== "security hunting query") assert.equal(effect.get(leaf.path), "write", leaf.path);
  }
  for (const command of ["api post", "api put", "api patch", "api delete", "mail attachment save", "mail message export"]) assert.equal(effect.get(command), "write", command);
  assert.equal(effect.get("security hunting query"), "read");
  assert.equal(effect.get("api get"), "read");
  for (const command of ["setup", "config path", "profile list", "auth logout"]) assert.equal(effect.get(command), "local", command);
  assert.ok(committed.commands.every(row => ["read", "write", "local"].includes(row.effect)));
});
