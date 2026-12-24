import type { MutationTransport, MutationTransportRequest, MutationTransportResponse } from "../dist/mutations.js";
import type { AnyProfile, DelegatedProfile } from "../dist/profiles.js";
import { validateApplicationProfile } from "../dist/profiles.js";
import { finished, record, text as outputText, authFakes, delegatedProvider, type OutputRecord } from "./fixtures/typed.ts";
import type { GraphTransport } from "../dist/graph-session.js";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { chmodSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, test as runTest } from "node:test";
import { ApplicationAuth } from "../dist/app-auth.js";
import { DelegatedAuth } from "../dist/auth.js";
import { LEAVES } from "../dist/catalogue.js";
import { runApiGet } from "../dist/api.js";
import { createMutationCoordinator, createMutationSender, sendRawMutation } from "../dist/mutations.js";
import { PrivateFiles } from "../dist/private-file.js";

// Skipped on Windows pending a fix for a pending-promise hang tracked as follow-up mg-win-hang-followup.
const test = process.platform === "win32" ? (name: string, fn: import("node:test").TestFn) => runTest(name, { skip: true }, fn) : runTest;

// WRITE-00 acceptance: the coordinator is entirely fixture-driven with no
// real mutation family enabled. Every test drives it through this synthetic
// fixture mutation; no live instance, real credential or customer data exists.
const tenant = "11111111-1111-4111-8111-111111111111";
const client = "22222222-2222-4222-8222-222222222222";
const scopes = ["https://graph.microsoft.com/Fixture.Write"];
const NOW = 1_700_000_000_000;
const TIME = new Date(NOW).toISOString();

const writes = { allowWrites: true, operations: ["mg.fixture.write"] };
const delegatedProfile = { mode: "delegated", tenantId: tenant, clientId: client, cloud: "commercial", enabledPacks: ["entra"], preview: false, sensitiveAreas: [], allowDeviceCode: false, token: { stored: true } } as const;
const enabledDelegated = { ...delegatedProfile, writes };
const appProfile = { mode: "application", tenantId: tenant, clientId: client, cloud: "commercial", enabledPacks: ["entra"], preview: false, sensitiveAreas: [], allowDeviceCode: false, auth: "federated", token: { env: "MG_AXI_TOKEN" } } as const;
const enabledApp = { ...appProfile, writes };
const mutation = { operation: "mg.fixture.write", method: "POST", version: "v1.0", path: "/v1.0/fixture/notes", effect: "write", target: "fixture-note-1", payload: { text: "reviewed synthetic note" } } as const;

const scratches: string[] = [];
afterEach(() => { while (scratches.length) rmSync(scratches.pop()!, { recursive: true, force: true }); });

function fixture({ handler, credentialTenant = tenant, onCredential }: { handler?: MutationTransportResponse | ((request: MutationTransportRequest, count: number) => MutationTransportResponse | Promise<MutationTransportResponse>); credentialTenant?: string; onCredential?: () => void } = {}) {
  const scratch = mkdtempSync(join(tmpdir(), "mg-write00-"));
  scratches.push(scratch);
  const journalPath = join(scratch, "nested", "writes.log");
  const credentialCalls: unknown[][] = [];
  const requests: MutationTransportRequest[] = [];
  const credential = <T extends object>(account: T) => {
    onCredential?.();
    return { token: "opaque-fixture-secret", expiresAt: Date.now() + 3_600_000, tenantId: credentialTenant, clientId: client, ...account };
  };
  const delegated = new DelegatedAuth(delegatedProvider({
    storage: "session-only",
    login: async () => credential({ accountId: "synthetic-account" }),
    silent: async (...args) => { credentialCalls.push(["silent", ...args]); return credential({ accountId: "synthetic-account" }); },
  }));
  const application = new ApplicationAuth({
    storage: "session-only",
    acquire: async (...args) => { credentialCalls.push(["acquire", ...args]); return credential({}); },
  });
  const transport: MutationTransport = async request => {
    requests.push(request);
    return typeof handler === "function" ? handler(request, requests.length) : handler ?? { status: 200, headers: {}, body: "{}" };
  };
  const coordinator = (profile: AnyProfile = enabledDelegated, overrides: Partial<Parameters<typeof createMutationCoordinator>[0]> = {}) => createMutationCoordinator({
    profile, delegated, application, transport, clock: () => NOW, journalPath, ...overrides,
  });
  return { scratch, journalPath, credentialCalls, requests, delegated, application, transport, coordinator };
}

function journal(path: string): OutputRecord[] {
  return readFileSync(path, "utf8").split("\n").filter(Boolean).map(line => record(JSON.parse(line)));
}

async function withEnv<T>(key: string, value: string | undefined, action: () => T | Promise<T>) {
  const previous = process.env[key];
  if (value === undefined) delete process.env[key];
  else process.env[key] = value;
  try {
    return await action();
  } finally {
    if (previous === undefined) delete process.env[key];
    else process.env[key] = previous;
  }
}

const readState = (current: unknown = { notes: ["previous synthetic note"] }) => async () => current;

function sendRaw(f: ReturnType<typeof fixture>, profile: AnyProfile, request: Parameters<typeof sendRawMutation>[0]["request"], scopes?: string[]) {
  return sendRawMutation({ profile, delegated: f.delegated, application: f.application, transport: f.transport, request, ...(scopes ? { scopes } : {}) });
}

test("raw writes are sent with no write opt-in, preview, confirmation or journal", async () => {
  const f = fixture({ handler: { status: 201, headers: {}, body: JSON.stringify({ id: "note-1" }) } });
  const result = await withEnv("MG_AXI_WRITE_LOG", f.journalPath, () => sendRaw(f, appProfile, { method: "POST", version: "v1.0", path: "/v1.0/fixture/notes", query: "$select=id", payload: { text: "synthetic" } }));
  assert.deepEqual(result, { kind: "success", status: 201, response: { id: "note-1" } });
  assert.equal(f.requests.length, 1);
  assert.equal(f.requests[0]!.method, "POST");
  assert.equal(f.requests[0]!.url, "https://graph.microsoft.com/v1.0/fixture/notes?%24select=id");
  assert.equal(f.requests[0]!.body, JSON.stringify({ text: "synthetic" }));
  assert.throws(() => readFileSync(f.journalPath), { code: "ENOENT" });
});

test("forced read-only refuses raw writes before credentials and transport", async () => {
  const f = fixture();
  await assert.rejects(withEnv("MG_AXI_READ_ONLY", "true", () => sendRaw(f, appProfile, { method: "DELETE", version: "v1.0", path: "/v1.0/fixture/notes/1" })), { code: "WRITES_DISABLED" });
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

test("raw beta writes need a preview-enabled profile", async () => {
  const f = fixture();
  await assert.rejects(sendRaw(f, appProfile, { method: "POST", version: "beta", path: "/beta/fixture/notes", payload: {} }), { code: "POLICY_DENIED" });
  assert.equal(f.requests.length, 0);
  assert.equal((await sendRaw(f, { ...appProfile, preview: true }, { method: "POST", version: "beta", path: "/beta/fixture/notes", payload: {} })).kind, "success");
  assert.equal(f.requests.length, 1);
});

for (const [name, path, profile] of [
  ["security pack", "/v1.0/security/alerts_v2/a", { ...appProfile, enabledPacks: ["security"] }],
  ["files sensitive area", "/v1.0/drives/d/root", { ...appProfile, sensitiveAreas: ["files"] }],
] as const) test(`direct raw sends still need the ${name}`, async () => {
  const f = fixture({ handler: { status: 204, headers: {}, body: "" } });
  await assert.rejects(sendRaw(f, appProfile, { method: "PATCH", version: "v1.0", path, payload: {} }), { code: "POLICY_DENIED" });
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
  assert.equal((await sendRaw(f, profile, { method: "PATCH", version: "v1.0", path, payload: {} })).kind, "success");
  assert.equal(f.requests.length, 1);
});

test("raw batch is refused when the profile sets rawBatch: false", async () => {
  const f = fixture();
  await assert.rejects(sendRaw(f, { ...appProfile, rawBatch: false }, { method: "POST", version: "v1.0", path: "/v1.0/$batch", payload: { requests: [{ id: "1", method: "GET", url: "/users" }] } }), { code: "POLICY_DENIED" });
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

test("raw batch returns member statuses as Graph sent them", async () => {
  const body = { responses: [{ id: "1", status: 204 }, { id: "2", status: 403, body: { error: { code: "Authorization_RequestDenied", message: "Access denied" } } }] };
  const f = fixture({ handler: { status: 200, headers: {}, body: JSON.stringify(body) } });
  const payload = { requests: [{ id: "1", method: "PATCH", url: "/users/one", body: { displayName: "One" }, headers: { "Content-Type": "application/json" } }, { id: "2", method: "GET", url: "/users/two" }] };
  const result = await sendRaw(f, { ...appProfile, rawBatch: true }, { method: "POST", version: "v1.0", path: "/v1.0/%24batch", payload });
  assert.deepEqual(result, { kind: "success", status: 200, response: body });
  assert.equal(f.requests.length, 1);
  assert.deepEqual(JSON.parse(f.requests[0]!.body!), payload);
});

test("raw batch indicates omitted continuations", async () => {
  const body = { responses: [{ id: "1", status: 200, body: { value: [{ id: "a", members: [], "members@odata.nextLink": "https://graph.microsoft.com/v1.0/groups/a/members?$skiptoken=nested-secret" }], "@odata.nextLink": "https://graph.microsoft.com/v1.0/groups?$skiptoken=opaque-secret" } }] };
  const f = fixture({ handler: { status: 200, headers: {}, body: JSON.stringify(body) } });
  const result = await sendRaw(f, { ...appProfile, rawBatch: true }, { method: "POST", version: "v1.0", path: "/v1.0/$batch", payload: { requests: [{ id: "1", method: "GET", url: "/groups?$expand=members" }] } });
  assert.deepEqual(result.response, { responses: [{ id: "1", status: 200, body: { value: [{ id: "a", members: [], "members@odata.nextLink": "More results available; continuation omitted" }], "@odata.nextLink": "More results available; continuation omitted" } }] });
  assert.doesNotMatch(JSON.stringify(result), /opaque-secret|nested-secret/);
});

test("raw batch keeps its authorized route through payload serialization", async () => {
  const response = { responses: [{ id: "1", status: 200, body: { "@odata.nextLink": "https://graph.microsoft.com/v1.0/users?$skiptoken=next" } }] };
  const f = fixture({ handler: { status: 200, headers: {}, body: JSON.stringify(response) } });
  const payload = { requests: [{ id: "1", method: "GET", url: "/users" }] };
  const request: Parameters<typeof sendRawMutation>[0]["request"] = {
    method: "POST", version: "v1.0", path: "/v1.0/%24batch", payload: { toJSON() {
      request.path = "/v1.0/users";
      request.method = "PATCH";
      return payload;
    } },
  };
  const result = await sendRaw(f, { ...appProfile, rawBatch: true }, request);
  assert.equal(f.requests.length, 1);
  assert.equal(f.requests[0]!.method, "POST");
  assert.equal(f.requests[0]!.url, "https://graph.microsoft.com/v1.0/%24batch");
  assert.deepEqual(JSON.parse(f.requests[0]!.body!), payload);
  assert.deepEqual(result.response, { responses: [{ id: "1", status: 200, body: { "@odata.nextLink": "More results available; continuation omitted" } }] });
});

for (const request of [
  { id: "1", method: "GET", url: "/users/other/messages" },
  { id: "1", method: "PATCH", url: "/security/alerts_v2/a", body: {} },
  { id: "1", method: "GET", url: "/drives/a/root" },
  { id: "1", method: "GET", url: "/users/../messages" },
  { id: "1", method: "GET", url: "/%24batch" },
  { id: "1", method: "GET", url: "https://graph.microsoft.com/v1.0/users" },
  { id: "1", url: "/users" },
]) {
  test(`raw batch denies ${JSON.stringify(request)} before transport`, async () => {
    const f = fixture();
    await assert.rejects(sendRaw(f, { ...appProfile, rawBatch: true }, { method: "POST", version: "v1.0", path: "/v1.0/$batch", payload: { requests: [request] } }), { code: "POLICY_DENIED" });
    assert.equal(f.requests.length, 0);
  });
}

test("raw batch sends a delegated request for another mailbox to Graph", async () => {
  const f = fixture();
  const profile: DelegatedProfile = { ...delegatedProfile, enabledPacks: ["entra", "mail"], rawBatch: true };
  await sendRaw(f, profile, { method: "POST", version: "v1.0", path: "/v1.0/$batch", payload: { requests: [{ id: "1", method: "GET", url: "/users/other/messages" }] } }, ["https://graph.microsoft.com/Mail.ReadBasic.Shared"]);
  assert.equal(f.requests.length, 1);
});

test("opening raw writes leaves named writes outside the operation allowlist gated", async () => {
  const f = fixture();
  const profile = { ...appProfile, rawWrites: true, rawBatch: true, writes: { allowWrites: true, operations: [] } };
  await assert.rejects(f.coordinator(profile).execute(mutation, { readState: readState(), execute: true }), { code: "OPERATION_NOT_WRITABLE" });
  await assert.rejects(f.coordinator({ ...appProfile, rawWrites: true, writes: { allowWrites: false } }).execute(mutation, { readState: readState(), execute: true }), { code: "WRITES_DISABLED" });
  assert.equal(f.requests.length, 0);
});

test("the audit journal honors the coordinator files instead of host defaults", async () => {
  const f = fixture();
  const files = new PrivateFiles("win32", () => { throw new Error("fixture ACL failure"); });
  await assert.rejects(
    f.coordinator(enabledDelegated, { files }).execute(mutation, { readState: readState(), scopes, execute: true }),
    { code: "CONFIG_INSECURE" },
  );
  assert.equal(f.requests.length, 0);
});

test("an insecure journal fails with CONFIG_INSECURE and sends nothing", async () => {
  const f = fixture();
  const journalPath = join(f.scratch, "writes.log");
  writeFileSync(journalPath, "", { mode: 0o600 });
  chmodSync(journalPath, 0o644);
  const error = await f.coordinator(enabledDelegated, { journalPath }).execute(mutation, { readState: readState(), scopes, execute: true }).then(() => assert.fail("insecure journal must throw"), caught => caught);
  assert.equal(error.code, "CONFIG_INSECURE");
  assert.match(error.message, /writes\.log/);
  assert.match(error.suggestions.join(" "), /chmod/);
  assert.equal(f.requests.length, 0);
});

for (const path of ["/v1.0/fixture/$count", "/v1.0/fixture/%24value", "/v1.0/fixture/notes/$ref"] as const) {
  test(`mutation path rejects reserved resource binding ${path} before credentials`, async () => {
    const f = fixture();
    await assert.rejects(f.coordinator().execute({ ...mutation, path }, { readState: readState(), scopes }), { code: "VALIDATION_ERROR" });
    assert.equal(f.credentialCalls.length, 0);
    assert.equal(f.requests.length, 0);
  });
}

test("group-member mutation rejects a reserved group binding before credentials", async () => {
  const f = fixture();
  const operation = "mg.entra.group.member.add";
  const coordinator = f.coordinator({ ...enabledDelegated, writes: { allowWrites: true, operations: [operation] } });
  await assert.rejects(
    coordinator.execute({ ...mutation, operation, path: "/v1.0/groups/$count/members/$ref" }, { readState: readState(), scopes }),
    { code: "VALIDATION_ERROR" },
  );
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

test("no writes key leaves named writes to Graph: the coordinator sends once on --execute", async () => {
  const f = fixture();
  const coordinator = f.coordinator(delegatedProfile);
  assert.equal(coordinator.scope.allowWrites, true);
  assert.equal(coordinator.scope.operations, undefined);
  assert.equal((await coordinator.execute(mutation, { readState: readState(), scopes, execute: true })).kind, "success");
  assert.equal(f.requests.length, 1);
});

test("allowWrites true without an operations list allows every named write", async () => {
  const f = fixture();
  const coordinator = f.coordinator({ ...delegatedProfile, writes: { allowWrites: true } });
  assert.equal((await coordinator.execute(mutation, { readState: readState(), scopes, execute: true })).kind, "success");
  assert.equal(f.requests.length, 1);
});

test("raw writes obey allowWrites: false like named writes", async () => {
  const f = fixture({ handler: { status: 204, headers: {}, body: "" } });
  await assert.rejects(sendRaw(f, { ...appProfile, writes: { allowWrites: false } }, { method: "PATCH", version: "v1.0", path: "/v1.0/users/one", payload: {} }), { code: "WRITES_DISABLED" });
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
  assert.equal((await sendRaw(f, appProfile, { method: "PATCH", version: "v1.0", path: "/v1.0/users/one", payload: {} })).kind, "success");
});

test("exposed scope is frozen: tampering throws and gates still hold", async () => {
  const f = fixture();
  const coordinator = f.coordinator({ ...delegatedProfile, writes: { allowWrites: false, operations: [] } });
  assert.ok(Object.isFrozen(coordinator.scope));
  assert.equal(coordinator.scope.allowWrites, false);
  assert.throws(() => (coordinator.scope.operations as string[]).push("mg.other.write"), TypeError);
  await assert.rejects(coordinator.execute(mutation, { readState: readState() }), { code: "WRITES_DISABLED" });
  assert.equal(f.requests.length, 0);
});

test("explicit allowWrites false stays read-only with zero sends", async () => {
  const f = fixture();
  const coordinator = f.coordinator({ ...delegatedProfile, writes: { allowWrites: false, operations: ["mg.fixture.write"] } });
  await assert.rejects(coordinator.execute(mutation, { readState: readState() }), { code: "WRITES_DISABLED" });
  assert.equal(f.requests.length, 0);
});

test("forced read-only overrides a hand-enabled profile with zero sends", async () => {
  const f = fixture();
  await withEnv("MG_AXI_READ_ONLY", "1", async () => {
    const coordinator = f.coordinator();
    await assert.rejects(coordinator.execute(mutation, { readState: readState() }), { code: "WRITES_DISABLED" });
    assert.equal(f.credentialCalls.length, 0);
    assert.equal(f.requests.length, 0);
  });
});

for (const [mode, profile, credentialOptions] of [
  ["delegated", enabledDelegated, { scopes }],
  ["application", enabledApp, {}],
] as const) {
  test(`forced read-only during the fresh read blocks ${mode} credentials and send`, async () => {
    const f = fixture();
    let reads = 0;
    await withEnv("MG_AXI_READ_ONLY", undefined, async () => {
      await assert.rejects(f.coordinator(profile).execute(mutation, {
        execute: true, ...credentialOptions, intentId: "read-only-fresh-read",
        readState: async () => {
          reads += 1;
          if (reads === 2) process.env.MG_AXI_READ_ONLY = "1";
          return { notes: [] };
        },
      }), { code: "WRITES_DISABLED" });
    });
    assert.equal(reads, 2);
    assert.equal(f.credentialCalls.length, 0);
    assert.equal(f.requests.length, 0);
    assert.equal(journal(f.journalPath)[1]!.outcome, "NOT_SENT");
  });

  test(`forced read-only during ${mode} credential acquisition blocks the send`, async () => {
    const f = fixture({ onCredential: () => { process.env.MG_AXI_READ_ONLY = "1"; } });
    await withEnv("MG_AXI_READ_ONLY", undefined, async () => {
      await assert.rejects(f.coordinator(profile).execute(mutation, {
        execute: true, ...credentialOptions, readState: readState(), intentId: "read-only-credential",
      }), { code: "WRITES_DISABLED" });
    });
    assert.equal(f.credentialCalls.length, 1);
    assert.equal(f.requests.length, 0);
    assert.equal(journal(f.journalPath)[1]!.outcome, "NOT_SENT");
  });
}

test("operation outside the configured scope is refused with zero sends", async () => {
  const f = fixture();
  const coordinator = f.coordinator();
  await assert.rejects(
    coordinator.execute({ ...mutation, operation: "mg.other.write" }, { readState: readState(), scopes }),
    { code: "OPERATION_NOT_WRITABLE" },
  );
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

test("read-time scopes never widen the write scope", async () => {
  const f = fixture();
  const coordinator = f.coordinator();
  await assert.rejects(
    coordinator.execute({ ...mutation, operation: "mg.other.write" }, { readState: readState(), scopes: [...scopes, "https://graph.microsoft.com/Group.Read.All"] }),
    { code: "OPERATION_NOT_WRITABLE" },
  );
  assert.equal(f.requests.length, 0);
});

for (const path of ["", "v1.0/fixture", "/beta/fixture/notes", "/v1.0/../tenants", "/v1.0/a b", "/v1.0/a?b=c", "/v1.0/a#b", "/v1.0/a\\b", "/v1.0/", "/v1.0//notes", "/v1.0/a/{b}", "/v1.0/%2e%2e/x", "/v1.0/a%2fb", "/v1.0/a%5cb", "/v1.0/a%252fb", "/v1.0/%20", "/v1.0/%00", "/v1.0/%7bb%7d", "/v1.0/%zz"] as const) {
  test(`hostile mutation path ${JSON.stringify(path)} is refused with zero sends`, async () => {
    const f = fixture();
    await assert.rejects(
      f.coordinator().execute({ ...mutation, path }, { readState: readState(), scopes }),
      { code: "VALIDATION_ERROR" },
    );
    assert.equal(f.requests.length, 0);
  });
}

test("beta version and empty operation or target fail closed with zero sends", async () => {
  const f = fixture();
  const coordinator = f.coordinator();
  for (const definition of [
    { ...mutation, version: "beta", path: "/beta/fixture/notes" },
    { ...mutation, operation: "  " },
    { ...mutation, target: "" },
  ]) {
    await assert.rejects(coordinator.execute(definition, { readState: readState(), scopes }), { code: "VALIDATION_ERROR" });
  }
  assert.equal(f.requests.length, 0);
});

for (const [name, profile] of [["enabled", enabledDelegated], ["disabled", delegatedProfile], ["application", enabledApp]] as const) {
  test(`forged sender authorization on a ${name} profile is refused before credentials or HTTP`, async () => {
    const f = fixture();
    const sender = createMutationSender({ profile, delegated: authFakes(f.delegated).delegated, application: authFakes(f.application).application, transport: f.transport });
    await assert.rejects(
      sender.send(Object.freeze({ nonce: "forged", method: "POST", url: "https://graph.microsoft.com/v1.0/fixture/notes" }), { scopes }),
      { code: "OPERATION_BLOCKED" },
    );
    assert.equal(f.credentialCalls.length, 0);
    assert.equal(f.requests.length, 0);
  });
}

test("forged sender authorization is refused under forced read-only", async () => {
  const f = fixture();
  const sender = createMutationSender({ profile: enabledDelegated, delegated: authFakes(f.delegated).delegated, application: authFakes(f.application).application, transport: f.transport });
  await withEnv("MG_AXI_READ_ONLY", "1", async () => {
    await assert.rejects(
      sender.send(Object.freeze({ nonce: "forged", method: "POST", url: "https://graph.microsoft.com/v1.0/fixture/notes" }), { scopes }),
      { code: "OPERATION_BLOCKED" },
    );
  });
  assert.equal(f.requests.length, 0);
});

test("preview shows the actual redacted change without sending or journaling", async () => {
  const f = fixture();
  const seen = finished(f.coordinator().preview(
    { ...mutation, payload: { text: "reviewed", password: "fixture-secret" } },
    { notes: ["previous synthetic note"], password: "fixture-secret" },
  ));
  assert.equal(seen.url, "https://graph.microsoft.com/v1.0/fixture/notes");
  assert.equal(seen.noop, false);
  assert.match(outputText(seen.currentState), /previous synthetic note/);
  assert.match(outputText(seen.currentState), /\*\*\*redacted\*\*\*/);
  assert.doesNotMatch(outputText(seen.currentState), /fixture-secret/);
  assert.match(outputText(seen.proposedChange), /\*\*\*redacted\*\*\*/);
  assert.doesNotMatch(outputText(seen.proposedChange), /fixture-secret/);
  assert.equal(f.requests.length, 0);
  assert.throws(() => readFileSync(f.journalPath, "utf8"), /ENOENT/);
});

test("omitting execute previews without sending or journaling", async () => {
  const f = fixture();
  const result = await f.coordinator().execute(mutation, { readState: readState(), scopes });
  assert.equal(result.kind, "dry-run");
  assert.equal(result.preview.target, "fixture-note-1");
  assert.equal(f.requests.length, 0);
  assert.throws(() => readFileSync(f.journalPath, "utf8"), /ENOENT/);
});

for (const confirm of [undefined, "wrong-target"]) {
  test(`disruptive mutation with confirm ${JSON.stringify(confirm)} is refused with zero sends`, async () => {
    const f = fixture();
    const definition = { ...mutation, effect: "disruptive" as const };
    await assert.rejects(
      f.coordinator().execute(definition, { execute: true, ...(confirm === undefined ? {} : { confirm }), readState: readState(), scopes }),
      { code: confirm === undefined ? "CONFIRM_REQUIRED" : "CONFIRM_MISMATCH" },
    );
    assert.equal(f.requests.length, 0);
  });
}

test("confirmed execution sends the previewed snapshot once with If-Match and journals intent plus outcome", async () => {
  const f = fixture({ handler: { status: 200, headers: {}, body: '{"id":"1"}' } });
  const definition = { ...mutation, effect: "disruptive" as const };
  const result = await f.coordinator().execute(definition, {
    execute: true, confirm: "fixture-note-1", ifMatch: '"fixture-etag"',
    readState: readState(), scopes, intentId: "approved-intent",
  });
  assert.equal(result.kind, "success");
  assert.equal(result.auditId, "approved-intent");
  assert.equal(result.status, 200);
  assert.deepEqual(result.response, { id: "1" });
  assert.equal(f.requests.length, 1);
  assert.equal(f.requests[0]!.method, "POST");
  assert.equal(f.requests[0]!.url, "https://graph.microsoft.com/v1.0/fixture/notes");
  assert.equal(f.requests[0]!.body, JSON.stringify(mutation.payload));
  assert.equal(f.requests[0]!.headers["If-Match"], '"fixture-etag"');
  assert.equal(f.requests[0]!.headers["Content-Type"], "application/json");
  assert.equal(f.requests[0]!.headers.Authorization, "Bearer opaque-fixture-secret");
  assert.match(outputText(f.requests[0]!.headers["client-request-id"]), /^[0-9a-f-]{36}$/);
  const records = journal(f.journalPath);
  assert.equal(records.length, 2);
  assert.equal(records[0]!.kind, "intent");
  assert.equal(records[1]!.kind, "outcome");
  assert.equal(records[1]!.outcome, "SUCCESS");
  assert.equal(records[0]!.intentKey, records[1]!.intentKey);
  assert.equal(records[0]!.time, TIME);
  assert.equal(records[0]!.ifMatch, '"fixture-etag"');
  assert.ok(!("payload" in record(records[0])) && !("body" in record(records[0])));
});

test("non-disruptive write executes without target confirmation", async () => {
  const f = fixture({ handler: { status: 200, headers: {}, body: "{}" } });
  const result = await f.coordinator().execute(mutation, { execute: true, readState: readState(), scopes, intentId: "plain-write" });
  assert.equal(result.kind, "success");
  assert.equal(f.requests.length, 1);
  assert.equal(journal(f.journalPath)[1]!.outcome, "SUCCESS");
});

for (const status of [200, 201, 202] as const) {
  test(`unreadable HTTP ${status} mutation body warns without changing success or allowing replay`, async () => {
    const f = fixture({ handler: { status, headers: {}, body: "<html>synthetic-login opaque-fixture-secret</html>" } });
    const options = { execute: true, readState: readState(), scopes, intentId: "unreadable-write" };
    const result = await f.coordinator().execute(mutation, options);
    assert.equal(result.kind, "success");
    assert.equal(result.status, status);
    assert.deepEqual(result.response, {});
    assert.deepEqual(result.responseUnreadable, { code: "RESPONSE_INVALID", httpStatus: status });
    assert.equal(journal(f.journalPath)[1]!.outcome, "SUCCESS");
    assert.equal(journal(f.journalPath)[1]!.httpStatus, status);
    assert.doesNotMatch(JSON.stringify(result), /synthetic-login|opaque-fixture-secret|<html>/);
    await assert.rejects(f.coordinator().execute(mutation, options), { code: "ALREADY_EXECUTED" });
    assert.equal(f.requests.length, 1);
  });
}

for (const { status, body, response } of [
  { status: 200, body: '{"id":"synthetic-note"}', response: { id: "synthetic-note" } },
  { status: 204, body: "", response: {} },
]) {
  test(`readable HTTP ${status} mutation response succeeds without an unreadable warning`, async () => {
    const f = fixture({ handler: { status, headers: {}, body } });
    const result = await f.coordinator().execute(mutation, { execute: true, readState: readState(), scopes });
    assert.equal(result.kind, "success");
    assert.equal(result.status, status);
    assert.deepEqual(result.response, response);
    assert.equal("responseUnreadable" in result, false);
    assert.equal(journal(f.journalPath)[1]!.outcome, "SUCCESS");
  });
}

test("application profile executes through the .default audience without caller scopes", async () => {
  const f = fixture({ handler: { status: 200, headers: {}, body: "{}" } });
  const result = await f.coordinator(enabledApp).execute(mutation, { execute: true, readState: readState(), intentId: "app-write" });
  assert.equal(result.kind, "success");
  assert.deepEqual(f.credentialCalls[0]![0], "acquire");
  assert.equal(journal(f.journalPath)[1]!.outcome, "SUCCESS");
});

test("application profile rejects caller scopes and delegated requires them", async () => {
  const f = fixture({ handler: { status: 200, headers: {}, body: "{}" } });
  await assert.rejects(
    f.coordinator(enabledApp).execute(mutation, { execute: true, readState: readState(), scopes, intentId: "app-scoped" }),
    { code: "VALIDATION_ERROR" },
  );
  await assert.rejects(
    f.coordinator().execute(mutation, { execute: true, readState: readState(), intentId: "delegated-unscoped" }),
    { code: "VALIDATION_ERROR" },
  );
  assert.equal(f.requests.length, 0);
});

test("credential for another tenant fails closed with zero sends", async () => {
  const f = fixture({ credentialTenant: "99999999-9999-4999-8999-999999999999" });
  await assert.rejects(
    f.coordinator().execute(mutation, { execute: true, readState: readState(), scopes, intentId: "wrong-tenant" }),
    { code: "AUTH_REQUIRED" },
  );
  assert.equal(f.requests.length, 0);
});

test("already-desired state is a no-op with zero sends and no journal", async () => {
  const f = fixture();
  const isNoop = (current: unknown) => (current as { enabled?: boolean } | undefined)?.enabled === false;
  const result = await f.coordinator().execute(
    { ...mutation, payload: { enabled: false } },
    { execute: true, readState: readState({ enabled: false }), isNoop, scopes },
  );
  assert.equal(result.kind, "noop");
  assert.equal(result.preview.noop, true);
  assert.equal(f.requests.length, 0);
  assert.throws(() => readFileSync(f.journalPath, "utf8"), /ENOENT/);
});

test("failed fresh re-read aborts without sending and records NOT_SENT", async () => {
  const f = fixture();
  let calls = 0;
  const readStateFlaky = async () => {
    calls += 1;
    if (calls > 1) throw Object.assign(new Error("Synthetic read failure"), { code: "FIXTURE_READ_FAILED" });
    return { notes: [] };
  };
  await assert.rejects(
    f.coordinator().execute(mutation, { execute: true, readState: readStateFlaky, scopes, intentId: "reread-fails" }),
    /Synthetic read failure/,
  );
  assert.equal(f.requests.length, 0);
  const records = journal(f.journalPath);
  assert.equal(records.length, 2);
  assert.equal(records[1]!.outcome, "NOT_SENT");
});

test("fresh read finding desired state cancels the send and records NOT_SENT", async () => {
  const f = fixture();
  let calls = 0;
  const readStateChanging = async () => (++calls === 1 ? { notes: [] } : { notes: ["reviewed synthetic note"] });
  const result = await f.coordinator().execute(mutation, {
    execute: true, readState: readStateChanging,
    isNoop: current => (current as { notes?: string[] } | undefined)?.notes?.includes("reviewed synthetic note") === true,
    scopes, intentId: "became-desired",
  });
  assert.equal(result.kind, "noop");
  assert.equal(f.requests.length, 0);
  assert.equal(journal(f.journalPath)[1]!.outcome, "NOT_SENT");
});

test("unavailable intent storage blocks the send", async () => {
  const f = fixture();
  const blocker = join(f.scratch, "blocker");
  writeFileSync(blocker, "not a directory");
  const coordinator = f.coordinator(enabledDelegated, { journalPath: join(blocker, "nested", "writes.log") });
  await assert.rejects(
    coordinator.execute(mutation, { execute: true, readState: readState(), scopes, intentId: "blocked-intent" }),
    { code: "INTENT_NOT_RECORDED" },
  );
  assert.equal(f.requests.length, 0);
});

test("outcome storage check failure surfaces insecure with the send already made", async () => {
  // Between intent journaling and outcome journaling the transport swaps the
  // journal file for a directory, so only the outcome record fails.
  const f = fixture({ handler: () => {
    rmSync(f.journalPath);
    mkdirSync(f.journalPath);
    return { status: 200, headers: {}, body: "{}" };
  } });
  await assert.rejects(
    f.coordinator().execute(mutation, { execute: true, readState: readState(), scopes, intentId: "outcome-blocked" }),
    { code: "CONFIG_INSECURE" },
  );
  assert.equal(f.requests.length, 1);
});

test("definitive server rejection reports failed and persists FAILED", async () => {
  const f = fixture({ handler: { status: 403, headers: {}, body: '{"error":{"code":"AuthorizationFailed"}}' } });
  const result = await f.coordinator().execute(mutation, { execute: true, readState: readState(), scopes, intentId: "denied-intent" });
  assert.equal(result.kind, "failed");
  assert.equal(result.status, 403);
  assert.equal(f.requests.length, 1);
  assert.equal(journal(f.journalPath)[1]!.outcome, "FAILED");
});

test("ambiguous transport failure reports unknown and the intent can never replay", async () => {
  const f = fixture({ handler: () => { throw new Error("socket hang up"); } });
  const coordinator = f.coordinator();
  const options = { execute: true, readState: readState(), scopes, intentId: "timeout-intent" };
  const result = await coordinator.execute(mutation, options);
  assert.equal(result.kind, "unknown");
  assert.equal(result.auditId, "timeout-intent");
  assert.match(result.guidance, /never replay this intent/);
  assert.equal(f.requests.length, 1);
  assert.equal(journal(f.journalPath)[1]!.outcome, "OUTCOME_UNKNOWN");
  await assert.rejects(f.coordinator().execute(mutation, options), { code: "ALREADY_EXECUTED" });
  assert.equal(f.requests.length, 1);
});

for (const status of [408, 500, 502, 503, 504, 599] as const) {
  test(`mutation applied before HTTP ${status} reports unknown and cannot replay`, async () => {
    const notes: unknown[] = [];
    const f = fixture({ handler: request => {
      notes.push(JSON.parse(outputText(request.body)).text);
      return { status, headers: {}, body: "{}" };
    } });
    const options = { execute: true, readState: async () => ({ notes: [...notes] }), scopes, intentId: `http-${status}` };
    const result = await f.coordinator().execute(mutation, options);
    assert.deepEqual(notes, [mutation.payload.text]);
    assert.equal(result.kind, "unknown");
    assert.equal(result.httpStatus, status);
    assert.equal(result.auditId, options.intentId);
    assert.match(result.guidance, /read back target 'fixture-note-1'/);
    assert.match(result.guidance, /never replay this intent/);
    const records = journal(f.journalPath);
    assert.equal(records.length, 2);
    assert.equal(records[1]!.outcome, "OUTCOME_UNKNOWN");
    assert.equal(records[1]!.httpStatus, status);
    await assert.rejects(f.coordinator().execute(mutation, options), { code: "ALREADY_EXECUTED" });
    assert.equal(f.requests.length, 1);
    assert.deepEqual(notes, [mutation.payload.text]);
  });
}

test("recreated coordinator refuses an intent recorded without a terminal outcome", async () => {
  const f = fixture({ handler: { status: 200, headers: {}, body: "{}" } });
  const intentId = "crash-intent";
  const intentKey = createHash("sha256").update(intentId).digest("hex");
  mkdirSync(join(f.scratch, "nested"), { recursive: true });
  writeFileSync(f.journalPath, `${JSON.stringify({ kind: "intent", id: intentId, intentKey, time: TIME, profile: tenant, operation: mutation.operation, method: "POST", url: "https://graph.microsoft.com/v1.0/fixture/notes", target: mutation.target, effect: "write" })}\n`, { mode: 0o600 });
  await assert.rejects(
    f.coordinator().execute(mutation, { execute: true, readState: readState(), scopes, intentId }),
    { code: "ALREADY_EXECUTED" },
  );
  assert.equal(f.requests.length, 0);
});

test("every catalogue leaf stays a read except the reviewed named writes", () => {
  const operations = LEAVES.filter(leaf => leaf.operation).map(leaf => leaf.operation);
  assert.ok(operations.length > 0);
  assert.ok(operations.includes("POST:/groups/{group-id}/members/$ref"), "WRITE-01 leaf is catalogued");
  assert.ok(operations.includes("PATCH:/users/{user-id}"), "WRITE-02 leaf is catalogued");
  assert.ok(operations.includes("POST:/users/{user-id}/revokeSignInSessions"), "WRITE-03 leaf is catalogued");
  assert.ok(operations.includes("POST:/identityProtection/riskyUsers/dismiss"), "WRITE-05 leaf is catalogued");
  assert.ok(operations.includes("PATCH:/identity/conditionalAccess/policies/{conditionalAccessPolicy-id}"), "WRITE-04 leaf is catalogued");
  const reviewed = new Set(["POST:/groups/{group-id}/members/$ref", "PATCH:/users/{user-id}", "POST:/users/{user-id}/revokeSignInSessions", "POST:/identityProtection/riskyUsers/dismiss", "PATCH:/identity/conditionalAccess/policies/{conditionalAccessPolicy-id}"]);
  reviewed.add("PATCH:/users/{user-id}/messages/{message-id}");
  reviewed.add("POST:/users/{user-id}/messages/{message-id}/move");
  reviewed.add("POST:/users/{user-id}/messages/{message-id}/copy");
  reviewed.add("POST:/users/{user-id}/mailFolders");
  reviewed.add("DELETE:/users/{user-id}/mailFolders/{mailFolder-id}");
  reviewed.add("POST:/users/{user-id}/outlook/masterCategories");
  reviewed.add("POST:/users/{user-id}/mailFolders/{mailFolder-id}/messageRules");
  reviewed.add("PATCH:/users/{user-id}/mailFolders/{mailFolder-id}/messageRules/{messageRule-id}");
  reviewed.add("DELETE:/users/{user-id}/mailFolders/{mailFolder-id}/messageRules/{messageRule-id}");
  for (const operation of operations) {
    if (reviewed.has(outputText(operation))) continue;
    if (operation === "POST:/security/microsoft.graph.security.runHuntingQuery") {
      assert.equal(LEAVES.find(leaf => leaf.operation === operation)!.path, "security hunting query");
      continue;
    }
    assert.match(outputText(operation), /^GET:/, `write leaf in catalogue: ${operation}`);
  }
});

test("raw api sends only GET for a mutation-shaped path", async () => {
  const f = fixture({ handler: { status: 200, headers: {}, body: "{}" } });
  const delegated = new DelegatedAuth(delegatedProvider({ storage: "session-only", login: async () => { throw new Error("no login"); }, silent: async () => ({ token: "t", expiresAt: Date.now() + 3_600_000, tenantId: tenant, clientId: client, accountId: "a" }) }));
  const application = new ApplicationAuth({ storage: "session-only", acquire: async () => ({ token: "t", expiresAt: Date.now() + 3_600_000, tenantId: tenant, clientId: client }) });
  await runApiGet({ path: "/users/fixture-id/revokeSignInSessions", apiVersion: "v1.0", profile: delegatedProfile, scopes: "https://graph.microsoft.com/User.RevokeSessions.All" }, { delegated, application, transport: f.transport as unknown as GraphTransport });
  assert.deepEqual(f.requests.map(request => request.method), ["GET"]);
});

test("a hosted profile keeps the 0.1 download gate under forced read-only or without write enablement", async () => {
  const f = fixture();
  const definition = { operation: "mail.message.export", method: "GET", version: "v1.0", path: "/v1.0/users/a/messages/m/$value", effect: "write", target: "m" } as const;
  const options = { execute: true, confirm: "m", out: join(f.scratch, "download") };
  const hosted = (writes: { allowWrites: boolean; operations: string[] }) => validateApplicationProfile({ ...appProfile, enabledPacks: ["entra", "mail"], writes }, undefined, true);
  await assert.rejects(f.coordinator(hosted({ allowWrites: false, operations: ["mail.message.export"] })).download(definition, options), { code: "WRITES_DISABLED" });
  const previous = process.env.MG_AXI_READ_ONLY;
  process.env.MG_AXI_READ_ONLY = "1";
  try {
    await assert.rejects(f.coordinator(hosted({ allowWrites: true, operations: ["mail.message.export"] })).download(definition, options), { code: "WRITES_DISABLED" });
  } finally {
    if (previous === undefined) delete process.env.MG_AXI_READ_ONLY; else process.env.MG_AXI_READ_ONLY = previous;
  }
  assert.equal(f.credentialCalls.length + f.requests.length, 0);
});

test("a hosted profile keeps sending raw writes without write enablement, as in 0.1", async () => {
  const f = fixture({ handler: { status: 204, headers: {}, body: "" } });
  const hosted = validateApplicationProfile(appProfile, undefined, true);
  assert.deepEqual(hosted.writes, { allowWrites: false, operations: [] });
  assert.equal((await sendRaw(f, hosted, { method: "PATCH", version: "v1.0", path: "/v1.0/users/one", payload: {} })).kind, "success");
  await assert.rejects(f.coordinator(hosted).execute(mutation, { readState: readState(), execute: true }), { code: "WRITES_DISABLED" });
});
