import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { test } from "node:test";

for (const marker of ["CLAUDECODE", "CODEX_THREAD_ID", "CODEX_SESSION_ID", "PI_CODING_AGENT", "OPENCODE"]) {
  test(`validation commands do not inherit ${marker}`, () => {
    const result = spawnSync(process.execPath, [resolve("tools/isolated-home.ts"), process.execPath, "--input-type=module", "-e", `
      import assert from "node:assert/strict";
      import { executeArgv } from "./dist/cli.js";
      import { skillHomeHints } from "./dist/docs.js";
      assert.equal(process.env[${JSON.stringify(marker)}], undefined);
      assert.deepEqual((await executeArgv([])).help, skillHomeHints());
    `, resolve("dist/bin/mg-axi.js")], {
      encoding: "utf8", timeout: 10000,
      env: { ...process.env, [marker]: "fixture-agent-session" },
    });
    assert.equal(result.status, 0, result.stderr || result.stdout);
  });
}

test("validation commands cannot write to the inherited home or XDG config", () => {
  const sentinel = mkdtempSync(join(tmpdir(), "mg-axi-owner-sentinel-"));
  try {
    writeFileSync(join(sentinel, "owner"), "untouched");
    const result = spawnSync(process.execPath, [resolve("tools/isolated-home.ts"), process.execPath, "--input-type=module", "-e", `
      import { mkdirSync, writeFileSync } from "node:fs";
      import { homedir } from "node:os";
      import { join } from "node:path";
      for (const dir of [homedir(), process.env.XDG_CONFIG_HOME, process.env.XDG_STATE_HOME, process.env.XDG_CACHE_HOME, process.env.APPDATA, process.env.LOCALAPPDATA]) {
        mkdirSync(dir, { recursive: true });
        writeFileSync(join(dir, "validation-write"), "test");
      }
      if (process.env.MG_AXI_CONFIG !== undefined || process.env.MG_AXI_TOKEN !== undefined || process.env.AZURE_FEDERATED_TOKEN_FILE !== undefined) throw new Error("Credential environment leaked");
    `], {
      encoding: "utf8", timeout: 10000,
      env: { ...process.env, HOME: sentinel, USERPROFILE: sentinel, XDG_CONFIG_HOME: sentinel, XDG_STATE_HOME: sentinel, XDG_CACHE_HOME: sentinel, APPDATA: sentinel, LOCALAPPDATA: sentinel, MG_AXI_CONFIG: join(sentinel, "owner-config.json"), MG_AXI_TOKEN: "fixture-owner-token", AZURE_FEDERATED_TOKEN_FILE: join(sentinel, "owner-assertion") },
    });
    assert.equal(result.status, 0, result.stderr);
    assert.deepEqual(readdirSync(sentinel), ["owner"]);
    assert.equal(readFileSync(join(sentinel, "owner"), "utf8"), "untouched");
  } finally { rmSync(sentinel, { recursive: true, force: true }); }
});

// 192.0.2.1 is a documentation address (RFC 5737): without the guard the attempt goes nowhere.
test("validation commands and the Node processes they start reach loopback only", () => {
  const result = spawnSync(process.execPath, [resolve("tools/isolated-home.ts"), process.execPath, "--input-type=module", "-e", `
    import assert from "node:assert/strict";
    import { spawnSync } from "node:child_process";
    import { createServer } from "node:net";
    const code = async url => fetch(url, { signal: AbortSignal.timeout(2000) }).then(() => "connected", error => error.cause?.code ?? error.name);
    assert.equal(await code("https://192.0.2.1/"), "ERR_TEST_NETWORK_REFUSED");
    const child = spawnSync(process.execPath, ["-e", "fetch('https://192.0.2.1/', { signal: AbortSignal.timeout(2000) }).catch(error => console.log(error.cause?.code ?? error.name))"], { encoding: "utf8" });
    assert.equal(child.stdout.trim(), "ERR_TEST_NETWORK_REFUSED");
    const server = createServer(socket => socket.end("HTTP/1.1 204 No Content\\r\\nConnection: close\\r\\n\\r\\n"));
    await new Promise(done => server.listen(0, "127.0.0.1", done));
    assert.equal((await fetch("http://127.0.0.1:" + server.address().port + "/")).status, 204);
    server.close();
  `], { encoding: "utf8", timeout: 20000 });
  assert.equal(result.status, 0, result.stderr || result.stdout);
});

test("a raw read through the command entry cannot reach a real sign-in under the runner", () => {
  const result = spawnSync(process.execPath, [resolve("tools/isolated-home.ts"), process.execPath, "--input-type=module", "-e", `
    import { mkdirSync, writeFileSync } from "node:fs";
    import { join } from "node:path";
    const dir = join(process.env.HOME, "fixture");
    mkdirSync(dir, { recursive: true, mode: 0o700 });
    process.env.MG_AXI_CONFIG = join(dir, "config.json");
    process.env.FIXTURE_SECRET = "fixture-client-secret-value";
    writeFileSync(process.env.MG_AXI_CONFIG, JSON.stringify({ version: 1, defaultProfile: "fixture", profiles: { fixture: { mode: "application", auth: "client-secret",
      tenantId: "00000000-0000-0000-0000-000000000001", clientId: "00000000-0000-0000-0000-000000000002", clientSecret: { env: "FIXTURE_SECRET" } } } }), { mode: 0o600 });
    const net = await import("node:net");
    const guarded = net.Socket.prototype.connect;
    const refused = [];
    net.Socket.prototype.connect = function (...args) {
      try { return guarded.apply(this, args); } catch (error) { refused.push(error.code); throw error; }
    };
    const { executeArgv } = await import("./dist/cli.js");
    const outcome = await executeArgv(["api", "get", "/organization"]).then(() => "answered", error => String(error?.code));
    console.log(JSON.stringify({ outcome, refused: [...new Set(refused)] }));
  `], { encoding: "utf8", timeout: 30000 });
  assert.equal(result.status, 0, result.stderr || result.stdout);
  assert.deepEqual(JSON.parse(result.stdout.trim().split("\n").at(-1)!), { outcome: "AUTH_REQUIRED", refused: ["ERR_TEST_NETWORK_REFUSED"] });
  assert.doesNotMatch(result.stdout + result.stderr, /fixture-client-secret-value/);
});
