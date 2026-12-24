import { record, records } from "./fixtures/typed.ts";
// Session-start hook: local-only summary, setup installer and argv strictness.
// Every journey runs the packaged binaries against disposable homes and
// configs; no test signs in or contacts Graph. The fetch poison-pill run
// proves the hook stays local even with configured profiles.
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { chmodSync, cpSync, existsSync, lstatSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, symlinkSync, writeFileSync } from "node:fs";
import { installSessionStartHooks } from "axi-sdk-js";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { test } from "node:test";
import { pathToFileURL } from "node:url";
import { decode } from "@toon-format/toon";
import { LEAVES } from "../dist/catalogue.js";
import { hookSummary } from "../dist/hook.js";
import { PrivateFiles } from "../dist/private-file.js";

const tenant = "11111111-1111-4111-8111-111111111111";
const client = "22222222-2222-4222-8222-222222222222";
const appClient = "33333333-3333-4333-8333-333333333333";
const bin = resolve("dist/bin/mg-axi.js");
const hookBin = resolve("dist/bin/mg-axi-hook.js");
const poison = pathToFileURL(resolve("test/fixtures/hook-net-guard.ts")).href;
const version = JSON.parse(readFileSync(resolve("package.json"), "utf8")).version;

function home() {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-hook-"));
  return { dir, config: join(dir, "config.json") };
}

function baseEnv(dir: string, config: string) {
  return { PATH: process.env.PATH, SystemRoot: process.env.SystemRoot, HOME: dir, USERPROFILE: dir, XDG_CONFIG_HOME: join(dir, ".config"), MG_AXI_CONFIG: config };
}

function createProfiles(env: NodeJS.ProcessEnv) {
  for (const args of [
    ["profile", "create", "--name", "soc", "--tenant", tenant, "--client", client, "--cloud", "commercial"],
    ["profile", "create", "--name", "batch", "--tenant", tenant, "--client", appClient, "--cloud", "commercial",
      "--mode", "application", "--federated"],
  ]) {
    const created = spawnSync(process.execPath, [bin, ...args], { encoding: "utf8", input: "", timeout: 30000, env });
    assert.equal(created.status, 0, created.stdout);
  }
}

function runHook(env: NodeJS.ProcessEnv, args: readonly string[] = [], extraArgs: readonly string[] = []) {
  return spawnSync(process.execPath, [...extraArgs, hookBin, ...args], { encoding: "utf8", input: "", timeout: 30000, env });
}

test("hook prints a short not-configured record with exit 0 and empty stderr when unconfigured", () => {
  const { dir, config } = home();
  try {
    const result = runHook(baseEnv(dir, config));
    assert.equal(result.status, 0);
    assert.equal(result.stderr, "");
    assert.match(result.stdout, /not configured/);
    assert.match(result.stdout, /mg-axi setup/);
    assert.ok(result.stdout.split("\n").filter(line => line.trim()).length <= 4);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("hook summarizes configured profiles with tenant, auth, writes, version and one hint", () => {
  const { dir, config } = home();
  try {
    const env = baseEnv(dir, config);
    createProfiles(env);
    const result = runHook(env);
    assert.equal(result.status, 0);
    assert.equal(result.stderr, "");
    const summary = record(decode(result.stdout));
    assert.equal(summary.rawWrites, "enabled");
    assert.deepEqual(records(summary.profiles).map(profile => profile.namedWrites), ["enabled", "enabled"]);
    for (const fragment of ["configured", version, "soc", "batch", tenant, "client-credentials", "mg-axi doctor"]) {
      assert.match(result.stdout, new RegExp(fragment.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")), `missing ${fragment}:\n${result.stdout}`);
    }
    assert.match(result.stdout, /cached|sign-in required|unknown/);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("hook never prints credential references", () => {
  const { dir, config } = home();
  try {
    const env = baseEnv(dir, config);
    createProfiles(env);
    const stored = JSON.parse(readFileSync(config, "utf8"));
    const keys = Object.values(stored.profiles).map(profile => JSON.stringify(record(profile).token));
    assert.ok(keys.length > 0);
    const result = runHook(env);
    assert.equal(result.status, 0);
    for (const key of keys) assert.doesNotMatch(result.stdout, new RegExp(key));
    assert.doesNotMatch(result.stdout, /credentialRef/);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("hook reports configuration invalid with exit 0 for a malformed config", () => {
  const { dir, config } = home();
  try {
    writeFileSync(config, "{not json");
    const result = runHook(baseEnv(dir, config));
    assert.equal(result.status, 0);
    assert.equal(result.stderr, "");
    assert.match(result.stdout, /configuration invalid/);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("hook surfaces hand-enabled write operations from the profile", () => {
  const { dir, config } = home();
  try {
    const env = baseEnv(dir, config);
    createProfiles(env);
    const stored = JSON.parse(readFileSync(config, "utf8"));
    stored.profiles.soc.writes = { allowWrites: true, operations: ["ENTRA_USER_UPDATE"] };
    writeFileSync(config, JSON.stringify(stored));
    const result = runHook(env);
    assert.equal(result.status, 0);
    const summary = record(decode(result.stdout));
    assert.equal(records(summary.profiles).find(profile => profile.name === "soc")?.namedWrites, "ENTRA_USER_UPDATE");
    const readOnly = runHook({ ...env, MG_AXI_READ_ONLY: "TRUE" });
    assert.equal(readOnly.status, 0);
    const readOnlySummary = record(decode(readOnly.stdout));
    assert.equal(readOnlySummary.rawWrites, "disabled");
    assert.deepEqual(records(readOnlySummary.profiles).map(profile => profile.namedWrites), ["disabled", "disabled"]);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("hook maps injected auth presence without touching the credential store", async () => {
  const { dir, config } = home();
  try {
    const env = baseEnv(dir, config);
    createProfiles(env);
    const cached = await hookSummary({ version, configPath: config, authPresence: () => "cached" });
    assert.match(cached, /cached/);
    const failing = await hookSummary({ version, configPath: config, authPresence: () => { throw new Error("store offline"); } });
    assert.match(failing, /unknown/);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("hook resolves Windows file holders through injected files end to end", { skip: process.platform === "win32" }, async () => {
  const { dir, config } = home();
  try {
    writeFileSync(config, JSON.stringify({ version: 1, profiles: { win: { mode: "delegated", tenantId: tenant, clientId: client, cloud: "commercial", token: { file: "C:\\creds\\key.pem" } } } }), { mode: 0o600 });
    const files = new PrivateFiles("win32", () => {});
    const summary = await hookSummary({ version, configPath: config, files });
    assert.match(summary, /configured/);
    assert.match(summary, /win/);
    assert.match(await hookSummary({ version, configPath: config }), /configuration invalid/);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("hook names only real catalogue leaves in its hints", async () => {
  for (const leaf of ["setup", "doctor"] as const) assert.ok(LEAVES.some(item => item.path === leaf), `catalogue lacks ${leaf}`);
  const { dir, config } = home();
  try {
    const env = baseEnv(dir, config);
    assert.match(await hookSummary({ version, configPath: config }), /mg-axi setup/);
    createProfiles(env);
    assert.match(await hookSummary({ version, configPath: config }), /mg-axi doctor/);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("hook makes no network call with configured profiles", () => {
  const { dir, config } = home();
  try {
    const env = baseEnv(dir, config);
    createProfiles(env);
    const result = runHook(env, [], ["--import", poison]);
    assert.equal(result.status, 0, result.stderr);
    assert.equal(result.stderr, "");
    assert.match(result.stdout, /configured/);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("hook rejects argv with a usage error and honors --help without side effects", () => {
  const { dir, config } = home();
  try {
    const env = baseEnv(dir, config);
    const rejected = runHook(env, ["extra"]);
    assert.equal(rejected.status, 2);
    assert.match(rejected.stdout, /VALIDATION_ERROR/);
    assert.match(rejected.stdout, /mg-axi-hook/);
    const help = runHook(env, ["--help"]);
    assert.equal(help.status, 0);
    assert.match(help.stdout, /mg-axi-hook/);
    assert.ok(!existsSync(join(dir, ".claude")) && !existsSync(join(dir, ".codex")) && !existsSync(join(dir, ".config")));
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("setup hooks shows help offline without installing anything", () => {
  const { dir, config } = home();
  try {
    const result = spawnSync(process.execPath, [bin, "setup", "hooks", "--help"],
      { encoding: "utf8", input: "", timeout: 30000, env: baseEnv(dir, config) });
    assert.equal(result.status, 0);
    assert.equal(result.stderr, "");
    assert.match(result.stdout, /mg-axi setup hooks/);
    assert.ok(!existsSync(join(dir, ".claude")) && !existsSync(join(dir, ".codex")) && !existsSync(join(dir, ".config")));
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("setup hooks installs stable SessionStart entries idempotently", () => {
  const { dir, config } = home();
  try {
    const env = baseEnv(dir, config);
    const paths = [
      join(dir, ".claude", "settings.json"),
      join(dir, ".codex", "hooks.json"),
      join(dir, ".config", "opencode", "plugins", "axi-mg-axi-hook.js"),
    ];
    const linkedBin = join(dir, "mg-axi");
    symlinkSync(bin, linkedBin);
    const args = ["--import", pathToFileURL(resolve("test/fixtures/stable-hook-path.ts")).href, linkedBin, "setup", "hooks"];
    const first = spawnSync(process.execPath, args,
      { encoding: "utf8", input: "", timeout: 30000, env });
    assert.equal(first.status, 0, first.stdout + first.stderr);
    assert.equal(first.stderr, "");
    assert.match(first.stdout, /installed/);
    for (const path of paths) assert.match(readFileSync(path, "utf8"), /\/opt\/mg-axi\/dist\/bin\/mg-axi-hook.js/);
    const before = paths.map(path => readFileSync(path, "utf8"));
    const second = spawnSync(process.execPath, args,
      { encoding: "utf8", input: "", timeout: 30000, env });
    assert.equal(second.status, 0);
    assert.deepEqual(paths.map(path => readFileSync(path, "utf8")), before);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

const codexConfigs: Record<string, string> = {
  standard: "model = \"example\"\n\n[features]\nother = true\n",
  dotted: "features.other = true\n",
  inline: "features = { other = true }\n",
  "explicit false": "[features]\nhooks = false\n",
  "invalid TOML": "[features\nhooks = = true\n",
};

for (const [name, content] of [["absent", undefined], ...Object.entries(codexConfigs), ["read-only", codexConfigs.standard], ["symlinked", codexConfigs["explicit false"]]] as const) {
  test(`setup hooks leaves a ${name} Codex config.toml untouched`, () => {
    const { dir, config } = home();
    try {
      const configToml = join(dir, ".codex", "config.toml");
      const claudeSettings = join(dir, ".claude", "settings.json");
      mkdirSync(join(dir, ".claude"), { recursive: true });
      writeFileSync(claudeSettings, "{\"theme\": \"dark\"}\n");
      if (content !== undefined) {
        mkdirSync(join(dir, ".codex"), { recursive: true });
        if (name === "symlinked") {
          writeFileSync(join(dir, "shared-config.toml"), content);
          symlinkSync(join(dir, "shared-config.toml"), configToml);
        } else writeFileSync(configToml, content);
        if (name === "read-only") chmodSync(configToml, 0o444);
      }
      const linkedBin = join(dir, "mg-axi");
      symlinkSync(bin, linkedBin);
      const args = ["--import", pathToFileURL(resolve("test/fixtures/stable-hook-path.ts")).href, linkedBin, "setup", "hooks"];
      const env = baseEnv(dir, config);
      const first = spawnSync(process.execPath, args, { encoding: "utf8", input: "", timeout: 30000, env });
      assert.equal(first.status, 0, first.stdout + first.stderr);
      if (content === undefined) assert.ok(!existsSync(configToml));
      else assert.equal(readFileSync(configToml, "utf8"), content);
      assert.equal(JSON.parse(readFileSync(claudeSettings, "utf8")).theme, "dark");
      assert.match(first.stdout, /does not edit ~\/\.codex\/config\.toml/);
      const files = [claudeSettings, join(dir, ".codex", "hooks.json"), join(dir, ".config", "opencode", "plugins", "axi-mg-axi-hook.js")];
      const before = files.map(path => [readFileSync(path, "utf8"), statSync(path).mtimeMs]);
      const second = spawnSync(process.execPath, args, { encoding: "utf8", input: "", timeout: 30000, env });
      assert.equal(second.status, 0, second.stdout + second.stderr);
      assert.deepEqual(files.map(path => [readFileSync(path, "utf8"), statSync(path).mtimeMs]), before);
      if (content === undefined) assert.ok(!existsSync(configToml));
      else assert.equal(readFileSync(configToml, "utf8"), content);
      if (name === "read-only") assert.equal(statSync(configToml).mode & 0o777, 0o444);
      if (name === "symlinked") assert.ok(lstatSync(configToml).isSymbolicLink());
    } finally {
      if (name === "read-only") chmodSync(join(dir, ".codex", "config.toml"), 0o644);
      rmSync(dir, { recursive: true, force: true });
    }
  });
}

const hookFiles = (dir: string) => [
  join(dir, ".claude", "settings.json"),
  join(dir, ".codex", "hooks.json"),
  join(dir, ".config", "opencode", "plugins", "axi-mg-axi-hook.js"),
] as const;

function setupHooks(dir: string, config: string) {
  const linkedBin = join(dir, "mg-axi");
  if (!existsSync(linkedBin)) symlinkSync(bin, linkedBin);
  return spawnSync(process.execPath, ["--import", pathToFileURL(resolve("test/fixtures/stable-hook-path.ts")).href, linkedBin, "setup", "hooks"],
    { encoding: "utf8", input: "", timeout: 30000, env: baseEnv(dir, config) });
}

test("setup hooks writes the same three files as the SDK installer and nothing else", () => {
  const { dir, config } = home();
  const sdkHome = mkdtempSync(join(tmpdir(), "mg-axi-sdk-"));
  try {
    for (const root of [dir, sdkHome]) {
      mkdirSync(join(root, ".claude"), { recursive: true });
      writeFileSync(join(root, ".claude", "settings.json"), "{\"theme\": \"dark\", \"hooks\": {\"Stop\": []}}\n");
    }
    const result = setupHooks(dir, config);
    assert.equal(result.status, 0, result.stdout + result.stderr);
    installSessionStartHooks({ homeDir: sdkHome, marker: "mg-axi-hook", execPath: "/opt/mg-axi/dist/bin/mg-axi-hook.js", binaryNames: ["mg-axi-hook"], shouldInstall: () => true });
    assert.deepEqual(hookFiles(dir).map(path => readFileSync(path, "utf8")), hookFiles(sdkHome).map(path => readFileSync(path, "utf8")));
    assert.ok(existsSync(join(sdkHome, ".codex", "config.toml")));
    assert.ok(!existsSync(join(dir, ".codex", "config.toml")));
    assert.deepEqual(readdirSync(dir).sort(), [".claude", ".codex", ".config", "mg-axi"]);
  } finally {
    rmSync(dir, { recursive: true, force: true });
    rmSync(sdkHome, { recursive: true, force: true });
  }
});

test("setup hooks keeps a symlinked settings file and its mode", () => {
  const { dir, config } = home();
  try {
    const real = join(dir, "dotfiles", "settings.json");
    mkdirSync(dirname(real), { recursive: true });
    writeFileSync(real, "{\"theme\": \"dark\"}\n", { mode: 0o600 });
    mkdirSync(join(dir, ".claude"));
    symlinkSync(real, join(dir, ".claude", "settings.json"));
    const result = setupHooks(dir, config);
    assert.equal(result.status, 0, result.stdout + result.stderr);
    assert.ok(lstatSync(join(dir, ".claude", "settings.json")).isSymbolicLink());
    assert.equal(statSync(real).mode & 0o777, 0o600);
    assert.match(readFileSync(real, "utf8"), /mg-axi-hook\.js/);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("setup hooks names invalid JSON and writes nothing", () => {
  const { dir, config } = home();
  try {
    const codexHooks = join(dir, ".codex", "hooks.json");
    mkdirSync(dirname(codexHooks), { recursive: true });
    writeFileSync(codexHooks, "{not json");
    const result = setupHooks(dir, config);
    assert.equal(result.status, 1, result.stdout + result.stderr);
    assert.match(result.stdout, /HOOK_INSTALL_FAILED/);
    assert.ok(result.stdout.includes(`${codexHooks}: `), result.stdout);
    assert.match(result.stdout, /Nothing was written/);
    assert.ok(!result.stdout.replaceAll(dir, "").includes(tmpdir()), result.stdout);
    assert.equal(readFileSync(codexHooks, "utf8"), "{not json");
    assert.deepEqual(readdirSync(dir).sort(), [".codex", "mg-axi"]);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("setup hooks names written and unwritten files after a failed write, and a second run repairs it", { skip: process.getuid?.() === 0 }, () => {
  const { dir, config } = home();
  const [claudeSettings, codexHooks, plugin] = hookFiles(dir);
  try {
    mkdirSync(dirname(codexHooks), { recursive: true });
    writeFileSync(codexHooks, "{}\n", { mode: 0o444 });
    const failed = setupHooks(dir, config);
    assert.equal(failed.status, 1, failed.stdout + failed.stderr);
    assert.ok(failed.stdout.includes(`${codexHooks}: EACCES`), failed.stdout);
    assert.ok(failed.stdout.includes(`Written: ${claudeSettings}, ${plugin}`), failed.stdout);
    assert.ok(failed.stdout.includes(`Not written: ${codexHooks}`), failed.stdout);
    assert.equal(readFileSync(codexHooks, "utf8"), "{}\n");
    chmodSync(codexHooks, 0o644);
    const repaired = setupHooks(dir, config);
    assert.equal(repaired.status, 0, repaired.stdout + repaired.stderr);
    assert.match(readFileSync(codexHooks, "utf8"), /mg-axi-hook\.js/);
  } finally {
    if (existsSync(codexHooks)) chmodSync(codexHooks, 0o644);
    rmSync(dir, { recursive: true, force: true });
  }
});

test("setup hooks still refuses an unmanaged OpenCode plugin", () => {
  const { dir, config } = home();
  try {
    const plugin = join(dir, ".config", "opencode", "plugins", "axi-mg-axi-hook.js");
    mkdirSync(dirname(plugin), { recursive: true });
    writeFileSync(plugin, "// hand-written\n");
    const linkedBin = join(dir, "mg-axi");
    symlinkSync(bin, linkedBin);
    const result = spawnSync(process.execPath, ["--import", pathToFileURL(resolve("test/fixtures/stable-hook-path.ts")).href, linkedBin, "setup", "hooks"],
      { encoding: "utf8", input: "", timeout: 30000, env: baseEnv(dir, config) });
    assert.equal(result.status, 1, result.stdout + result.stderr);
    assert.match(result.stdout, /HOOK_INSTALL_FAILED/);
    assert.ok(result.stdout.includes(`${plugin}: refusing to overwrite unmanaged OpenCode plugin`), result.stdout);
    assert.ok(!result.stdout.replaceAll(dir, "").includes(tmpdir()), result.stdout);
    assert.doesNotMatch(result.stdout, /mg-axi-hooks-|<empty home>/);
    assert.equal(readFileSync(plugin, "utf8"), "// hand-written\n");
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("setup hooks refuses a worktree target without touching the selected home", () => {
  const { dir, config } = home();
  try {
    const result = spawnSync(process.execPath, ["--import", pathToFileURL(resolve("test/fixtures/stable-hook-path.ts")).href, bin, "setup", "hooks"],
      { encoding: "utf8", timeout: 30000, env: { ...baseEnv(dir, config), MG_AXI_TEST_WORKTREE: "1" } });
    assert.equal(result.status, 1, result.stdout);
    assert.match(result.stdout, /HOOK_INSTALL_FAILED/);
    assert.match(result.stdout, /temporary directory or worktree/);
    assert.deepEqual(readdirSync(dir), []);
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

for (const linked of [false, true] as const) {
  test(`setup hooks refuses a ${linked ? "symlinked" : "copied"} temporary target`, () => {
    const { dir, config } = home();
    const build = mkdtempSync(join(tmpdir(), "mg-axi-build-"));
    try {
      if (linked) {
        cpSync(resolve("dist"), join(build, "target"), { recursive: true });
        symlinkSync(join(build, "target"), join(build, "dist"), "dir");
      }
      else cpSync(resolve("dist"), join(build, "dist"), { recursive: true });
      symlinkSync(resolve("node_modules"), join(build, "node_modules"), "dir");
      cpSync(resolve("inventory"), join(build, "inventory"), { recursive: true });
      cpSync(resolve("package.json"), join(build, "package.json"));
      const result = spawnSync(process.execPath, [join(build, "dist/bin/mg-axi.js"), "setup", "hooks"],
        { encoding: "utf8", timeout: 30000, env: { ...baseEnv(dir, config), TMPDIR: tmpdir(), TEMP: tmpdir(), TMP: tmpdir() } });
      assert.equal(result.status, 1, result.stdout + result.stderr);
      assert.match(result.stdout, /HOOK_INSTALL_FAILED/, result.stderr);
      assert.deepEqual(readdirSync(dir), []);
    } finally {
      rmSync(dir, { recursive: true, force: true });
      rmSync(build, { recursive: true, force: true });
    }
  });
}

test("ordinary non-interactive CLI commands leave agent configuration untouched", () => {
  const { dir, config } = home();
  try {
    for (const args of [[], ["--help"], ["--version"], ["setup"], ["profile", "list"]]) {
      const result = spawnSync(process.execPath, [bin, ...args],
        { encoding: "utf8", input: "", timeout: 30000, env: { ...baseEnv(dir, config), NODE_ENV: "test", CI: "1" } });
      assert.equal(result.status, 0, result.stdout);
      assert.deepEqual(readdirSync(dir), []);
    }
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

test("a hosted run prints the 0.1 help wherever the new text would not hold there", () => {
  const { dir, config } = home();
  try {
    const run = (args: string[]) => spawnSync(process.execPath, [bin, ...args], { env: { ...baseEnv(dir, config), MG_AXI_HOSTED: "1" }, encoding: "utf8" }).stdout;
    assert.match(run([]), /description: Inspect Microsoft Graph capabilities; named writes are opt-in and raw api writes are open\n/);
    assert.match(run(["api", "post", "--help"]), /\nSend a raw Graph POST immediately, with no write gate, preview or journal; MG_AXI_READ_ONLY=1 refuses it\n/);
    const tag = run(["mail", "message", "tag", "--help"]);
    assert.ok(tag.includes("opt-in mail pack;"));
    assert.ok(tag.includes("--execute: Apply the change; default is a preview. Requires allowWrites and the exact mail.message operation in writes.operations\n"));
    assert.ok(run(["mail", "message", "export", "--help"]).includes("owner opt-in mail.message.export, journaled"));
    assert.ok(run(["mail", "folder", "create", "--help"]).includes("--execute: Apply the change; default is a preview; requires allowWrites and the exact operation in writes.operations\n"));
    assert.ok(!/showSecrets|identity's Graph permissions/.test(run(["api", "post", "--help"]) + run([])));
  } finally { rmSync(dir, { recursive: true, force: true }); }
});
