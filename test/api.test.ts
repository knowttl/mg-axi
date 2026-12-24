import { finished, record, records, text as outputText, strings, delegatedProvider, type RawResponseHandler } from "./fixtures/typed.ts";
import type { GraphTransport, TransportRequest, TransportResponse } from "../dist/graph-session.js";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { test } from "node:test";
import { decode } from "@toon-format/toon";
import { ApplicationAuth } from "../dist/app-auth.js";
import { DelegatedAuth } from "../dist/auth.js";
import { isHosted, Profiles } from "../dist/profiles.js";
import { fetchTransport, runApiGet } from "../dist/api.js";
import { GraphSession, hideGraphText, hideGraphValue, MAX_CURSOR_BYTES, redactGraphValue, rawReadOperation, returnsSecret } from "../dist/graph-session.js";
import { cutBeforeMark, finishRedaction, hiddenMark, redactSecrets, registerSecret, SECRETS_HIDDEN_NOTICE, setVendorSecretMode, SHOW_SECRETS_HINT, withSecretsNotice } from "../dist/redact.js";
import { executeArgv } from "../dist/cli.js";
import { hookSummary } from "../dist/hook.js";

// API-01 through the lowest real interface observing behavior: runApiGet with
// real DelegatedAuth/ApplicationAuth and a fake credential/transport boundary
// (the same seam CORE-01/CORE-02 tests use), plus CLI subprocess checks for
// grammar and refusal precedence.

const tenant = "11111111-1111-4111-8111-111111111111";
const client = "22222222-2222-4222-8222-222222222222";
const delegatedProfile = { mode: "delegated", tenantId: tenant, clientId: client, cloud: "commercial", enabledPacks: ["entra"], preview: false, sensitiveAreas: [], allowDeviceCode: false, token: { stored: true } } as const;
const appProfile = { mode: "application", tenantId: tenant, clientId: client, cloud: "commercial", enabledPacks: ["entra"], preview: false, sensitiveAreas: [], allowDeviceCode: false, auth: "federated", token: { env: "MG_AXI_TOKEN" } } as const;
const scopes = "https://graph.microsoft.com/User.Read.All";

function json(status: number, body: unknown, headers: Record<string, string> = {}): TransportResponse {
  return { status, headers, body: JSON.stringify(body) };
}

function fixture(handler?: RawResponseHandler) {
  const credentialCalls: unknown[][] = [];
  const requests: TransportRequest[] = [];
  const credential = <T extends object>(account: T) => ({ token: "opaque-fixture-secret", expiresAt: Date.now() + 3_600_000, tenantId: tenant, clientId: client, ...account });
  const delegated = new DelegatedAuth(delegatedProvider({
    storage: "session-only",
    login: async () => credential({ accountId: "synthetic-account" }),
    silent: async (...args) => { credentialCalls.push(["silent", ...args]); return credential({ accountId: "synthetic-account" }); },
  }));
  const application = new ApplicationAuth({
    storage: "session-only",
    acquire: async (...args) => { credentialCalls.push(["acquire", ...args]); return credential({}); },
  });
  const transport: GraphTransport = async request => {
    requests.push(request);
    const response = typeof handler === "function" ? await handler(request, requests.length) : handler;
    return { headers: {}, body: "", ...response } as TransportResponse;
  };
  return { credentialCalls, requests, deps: { delegated, application, transport } };
}

const read = (overrides: Partial<import("../dist/api.js").ApiGetArgs> = {}, handler: RawResponseHandler = json(200, { value: [] })) => {
  const f = fixture(handler);
  return { ...f, run: async (args: Partial<import("../dist/api.js").ApiGetArgs>) => finished(await runApiGet({ path: "/users", apiVersion: "v1.0", profile: delegatedProfile, scopes, ...overrides, ...args }, f.deps)) };
};

test("any v1.0 path is sent as written to the Graph host", async () => {
  const f = read({ path: "/groups/abc/members/unknownSegment/deeper" }, json(200, { value: [] }));
  await f.run({});
  assert.equal(f.requests[0]!.url, "https://graph.microsoft.com/v1.0/groups/abc/members/unknownSegment/deeper");
});

test("beta reads go to the beta endpoint on a preview profile", async () => {
  const f = read({ path: "/users", apiVersion: "beta", profile: { ...delegatedProfile, preview: true } }, json(200, { value: [] }));
  await f.run({});
  assert.equal(new URL(f.requests[0]!.url).pathname, "/beta/users");
});

for (const path of ["/security/alerts_v2", "/%73ecurity/alerts_v2"]) test(`raw security route ${path} requires the security pack`, async () => {
  const denied = read({ path });
  await assert.rejects(denied.run({}), error => /Pack security/.test(outputText(record(error).message)));
  assert.equal(denied.credentialCalls.length, 0);
  const allowed = read({ path, profile: { ...delegatedProfile, enabledPacks: ["security"] } });
  assert.equal((await allowed.run({})).complete, true);
  const direct = fixture(json(200, { id: "alert" }));
  const session = new GraphSession(direct.deps);
  const operation = rawReadOperation("v1.0", path);
  await assert.rejects(session.execute({ profile: delegatedProfile, operation, raw: true, scopes: [scopes] }), error => /Pack security/.test(outputText(record(error).message)));
  assert.deepEqual(await session.execute({ profile: { ...delegatedProfile, enabledPacks: ["security"] }, operation, raw: true, scopes: [scopes] }), { id: "alert" });
});

test("raw security writes require the security pack", async () => {
  const f = fixture();
  const session = new GraphSession(f.deps);
  let sends = 0;
  const args = { profile: appProfile, method: "PATCH" as const, version: "v1.0", path: "/security/alerts_v2/a", transport: async () => { sends++; return { status: 204, headers: {}, body: "" }; } };
  await assert.rejects(session.rawWrite(args), error => /Pack security/.test(outputText(record(error).message)));
  assert.equal(sends, 0);
  assert.deepEqual(await session.rawWrite({ ...args, profile: { ...appProfile, enabledPacks: ["security"] } }), { kind: "success", status: 204, response: {} });
  assert.equal(sends, 1);
});

test("secret-bearing responses are redacted on the raw path", async () => {
  const f = read({ path: "/directory/deviceLocalCredentials" }, json(200, { value: [{ id: "a", credentials: [{ passwordBase64: "c2VjcmV0" }] }] }));
  const result = await f.run({});
  assert.doesNotMatch(JSON.stringify(result), /c2VjcmV0/);
});

test("raw credentials retain metadata while masking secrets in reads and write responses", async () => {
  const body = { keyCredentials: [{ keyId: "key-1", type: "AsymmetricX509Cert", usage: "Verify", key: "key-material" }], passwordCredentials: [{ keyId: "password-1", hint: "abc", secretText: "secret-value" }] };
  const expected = { keyCredentials: [{ keyId: "key-1", type: "AsymmetricX509Cert", usage: "Verify", key: "***redacted***" }], passwordCredentials: [{ keyId: "password-1", hint: "abc", secretText: "***redacted***" }] };
  const f = read({ path: "/applications/a" }, json(200, body));
  assert.deepEqual(await f.run({}), expected);
  const session = new GraphSession(f.deps);
  let sent = "";
  const result = finished(await session.rawWrite({ profile: appProfile, method: "PATCH", version: "v1.0", path: "/applications/a", payload: body, transport: async request => { sent = request.body ?? ""; return { status: 200, headers: {}, body: JSON.stringify(body) }; } }));
  assert.deepEqual(JSON.parse(sent), body);
  assert.deepEqual(result, { kind: "success", status: 200, response: expected });
});

test("secret key-value pairs stay redacted in reads, cursors and write responses", async () => {
  const pair = { key: "SecretToken", value: "private-value" };
  const f = read({ path: "/servicePrincipals/a/synchronization/secrets", limit: 1 }, json(200, { value: [{ id: "first" }, { id: "second", nested: [pair] }] }));
  const first = await f.run({});
  assert.doesNotMatch(JSON.stringify(first), /private-value/);
  const resumed = await f.run({ cursor: String(first.cursor) });
  assert.deepEqual(records(resumed.value)[0]!.nested, [{ key: "SecretToken", value: "***redacted***" }]);
  const session = new GraphSession(f.deps);
  const result = finished(await session.rawWrite({ profile: appProfile, method: "PUT", version: "v1.0", path: "/servicePrincipals/a/synchronization/secrets", payload: { value: [pair] }, transport: async () => ({ status: 200, headers: {}, body: JSON.stringify({ value: [pair] }) }) }));
  assert.deepEqual(result, { kind: "success", status: 200, response: { value: [{ key: "SecretToken", value: "***redacted***" }] } });
});

test("raw nested expansions survive direct reads and continuation resumes", async () => {
  const expand = "members($select=id;$expand=owners($select=id))";
  const f = read({ path: "/groups", query: `$expand=${encodeURIComponent(expand)}`, limit: 1 }, (_request, count) => count === 1
    ? json(200, { value: [{ id: "a" }], "@odata.nextLink": `https://graph.microsoft.com/v1.0/groups?$skiptoken=next&$expand=${encodeURIComponent(expand)}` })
    : json(200, { value: [{ id: "b" }] }));
  const partial = await f.run({});
  assert.equal(new URL(f.requests[0]!.url).searchParams.get("$expand"), expand);
  assert.deepEqual((await f.run({ cursor: String(partial.cursor) })).value, [{ id: "b" }]);
  assert.equal(new URL(f.requests[1]!.url).searchParams.get("$expand"), expand);
  const direct = fixture(json(200, { id: "group" }));
  const session = new GraphSession(direct.deps);
  assert.deepEqual(await session.execute({ profile: delegatedProfile, operation: rawReadOperation("v1.0", "/groups/a"), raw: true, scopes: [scopes], query: { $expand: expand } }), { id: "group" });
});

for (const expand of ["members($expand=messages)", "members($expand=%6dessages)", "members($expand=drive)"]) test(`raw nested expansion ${expand} respects sensitive policy`, async () => {
  const f = read({ path: "/groups", query: `$expand=${encodeURIComponent(expand)}` });
  await assert.rejects(f.run({}), error => record(error).code === "POLICY_DENIED");
  assert.equal(f.requests.length, 0);
});

for (const [expand, profile] of [
  ["members($expand=messages)", { ...delegatedProfile, enabledPacks: ["entra", "mail"] }],
  ["members($expand=drive)", { ...delegatedProfile, sensitiveAreas: ["files"] }],
] as const) test(`raw expansion ${expand} goes to Graph when the profile enables that area, and Graph's 403 is passed on`, async () => {
  const f = read({ path: "/groups", query: `$expand=${encodeURIComponent(expand)}`, profile }, json(403, { error: { code: "Authorization_RequestDenied", message: "Insufficient privileges" } }));
  await assert.rejects(f.run({}), error => record(error).code === "GRAPH_ERROR" && /403/.test(outputText(record(error).message)));
  assert.equal(f.requests.length, 1);
  assert.equal(new URL(f.requests[0]!.url).searchParams.get("$expand"), expand);
});

test("recovery keys remain redacted in singleton and buffered collection output", async () => {
  const singleton = read({ path: "/informationProtection/bitlocker/recoveryKeys/a" }, json(200, { id: "a", key: "recovery-secret" }));
  assert.deepEqual(await singleton.run({}), { id: "a", key: "***redacted***" });
  const collection = read({ path: "/informationProtection/bitlocker/recoveryKeys", limit: 1 }, json(200, { value: [{ id: "a", key: "first-secret" }, { id: "b", key: "second-secret" }] }));
  const partial = await collection.run({});
  assert.doesNotMatch(JSON.stringify(partial), /first-secret|second-secret/);
  const resumed = await collection.run({ cursor: String(partial.cursor) });
  assert.deepEqual(resumed.value, [{ id: "b", key: "***redacted***" }]);
});

test("oversized singleton returns a cursor and delivers the buffered object on resume", async () => {
  const f = read({ path: "/users/a" }, { ...json(200, { id: "a", displayName: "Adele" }), receivedBodyBytes: 5000001 });
  const partial = await f.run({});
  assert.equal(partial.complete, false);
  assert.match(String(partial.reason), /byte budget exceeded/);
  assert.equal(typeof partial.cursor, "string");
  assert.deepEqual(await f.run({ cursor: String(partial.cursor) }), { id: "a", displayName: "Adele" });
  assert.equal(f.requests.length, 1);
});

for (const value of [[], ["alpha", "beta"], [{ label: "first" }, { label: "second" }]] as const) test(`raw resource retains its array value ${JSON.stringify(value)}`, async () => {
  const f = read({ path: "/users/a/extensions/example", limit: 1 }, json(200, { id: "example", value, secretText: "hidden" }));
  const result = await f.run({});
  assert.equal(result.id, "example");
  assert.deepEqual(result.value, value);
  assert.equal(result.secretText, "***redacted***");
  assert.equal(result.cursor, undefined);
});

test("raw resource with an array value resumes intact after its byte budget", async () => {
  const body = { id: "example", value: ["alpha", "beta"] };
  const f = read({ path: "/users/a/extensions/example", limit: 1 }, { ...json(200, body), receivedBodyBytes: 5000001 });
  const partial = await f.run({});
  assert.equal(partial.complete, false);
  assert.equal(typeof partial.cursor, "string");
  assert.deepEqual(await f.run({ cursor: String(partial.cursor) }), { id: "example", value: ["alpha", "beta"] });
  assert.equal(f.requests.length, 1);
});

test("raw resource without an id retains its array value and other properties", async () => {
  const f = read({ path: "/users/a/extensions/example", limit: 1 }, json(200, { displayName: "example", value: ["alpha", "beta"] }));
  const result = await f.run({});
  assert.equal(result.displayName, "example");
  assert.deepEqual(result.value, ["alpha", "beta"]);
});

test("delegated raw mail sends shared scopes and other mailboxes to Graph", async () => {
  const profile = { ...delegatedProfile, enabledPacks: ["entra", "mail"] } as const;
  const shared = read({ path: "/users/other@example.com/messages", profile, scopes: "https://graph.microsoft.com/Mail.Read.Shared" });
  assert.equal((await shared.run({})).complete, true);
  assert.equal(shared.requests.length, 1);
  const own = read({ path: "/me/messages", profile, scopes: "https://graph.microsoft.com/Mail.Read" });
  assert.equal((await own.run({})).complete, true);
  const unrelated = read({ path: "/users/other@example.com/messages", profile, scopes: "https://graph.microsoft.com/User.Read.All" });
  await assert.rejects(unrelated.run({}), error => record(error).code === "VALIDATION_ERROR");
  assert.equal(unrelated.requests.length, 0);
});

test("delegated raw mail settings refuse a MailboxSettings.Read.Shared scope Graph does not have", async () => {
  const profile = { ...delegatedProfile, enabledPacks: ["entra", "mail"] } as const;
  const f = read({ path: "/users/other@example.com/mailboxSettings", profile, scopes: "https://graph.microsoft.com/MailboxSettings.Read.Shared" });
  await assert.rejects(f.run({}), error => record(error).code === "VALIDATION_ERROR"
    && strings(record(error).suggestions).some(hint => /MailboxSettings\.Read has no \.Shared variant/.test(hint)));
  assert.equal(f.requests.length, 0);
  const plain = read({ path: "/users/other@example.com/mailboxSettings", profile, scopes: "https://graph.microsoft.com/MailboxSettings.Read" });
  assert.equal(plain.requests.length, 0);
  await plain.run({});
  assert.equal(plain.requests.length, 1);
});

test("Graph's 403 for another user's mailbox is passed on", async () => {
  const f = read({ path: "/users/other@example.com/%6dessages", profile: { ...delegatedProfile, enabledPacks: ["entra", "mail"] }, scopes: "https://graph.microsoft.com/Mail.Read" },
    json(403, { error: { code: "ErrorAccessDenied", message: "Access is denied." } }));
  await assert.rejects(f.run({}), error => record(error).code === "GRAPH_ERROR" && /403/.test(outputText(record(error).message)));
  assert.equal(f.requests.length, 1);
});

test("raw mail reads use the mail pack without the Entra pack", async () => {
  const f = read({ path: "/me/messages", profile: { ...delegatedProfile, enabledPacks: ["mail"] }, scopes: "https://graph.microsoft.com/Mail.Read" });
  assert.equal((await f.run({})).complete, true);
});

for (const action of ["sendMail", "%73endMail", "microsoft.graph.sendMail"]) test(`raw ${action} uses mail authorization`, async () => {
  const f = fixture();
  const session = new GraphSession(f.deps);
  const path = `/users/other@example.com/${action}`;
  const profile = { ...delegatedProfile, enabledPacks: ["mail"] } as const;
  let sent = false;
  const args = { profile, method: "POST" as const, version: "v1.0", path, scopes: ["https://graph.microsoft.com/Mail.Send"], transport: async () => { sent = true; return { status: 202, headers: {}, body: "" }; } };
  await assert.rejects(session.rawWrite({ ...args, profile: { ...profile, enabledPacks: ["entra"] } }), error => /Pack mail/.test(outputText(record(error).message)));
  assert.equal(sent, false);
  assert.equal((await session.rawWrite({ ...args, scopes: ["https://graph.microsoft.com/Mail.Send.Shared"] })).kind, "success");
  assert.equal(sent, true);
  sent = false;
  assert.equal((await session.rawWrite(args)).kind, "success");
  assert.equal(sent, true);
  const own = await session.rawWrite({ ...args, path: `/me/${action}` });
  assert.equal(own.kind, "success");
});

test("temporary access passes are redacted in raw reads, and creating one needs showSecrets", async () => {
  const path = "/users/a/authentication/temporaryAccessPassMethods";
  const f = read({ path }, json(200, { value: [{ id: "a", temporaryAccessPass: "secret-pass" }] }));
  assert.deepEqual((await f.run({})).value, [{ id: "a", temporaryAccessPass: "***redacted***" }]);
  const session = new GraphSession(f.deps);
  let sends = 0;
  const transport = async () => { sends++; return { status: 201, headers: {}, body: JSON.stringify({ id: "tap", temporaryAccessPass: "secret-pass" }) }; };
  await assert.rejects(session.rawWrite({ profile: appProfile, method: "POST", version: "v1.0", path, payload: {}, transport }), { code: "SECRETS_HIDDEN" });
  assert.equal(sends, 0);
  setVendorSecretMode("shown");
  try {
    const result = finished(await session.rawWrite({ profile: { ...appProfile, showSecrets: true }, method: "POST", version: "v1.0", path, payload: {}, transport }));
    assert.deepEqual(result, { kind: "success", status: 201, response: { id: "tap", temporaryAccessPass: "secret-pass" } });
  } finally {
    setVendorSecretMode("hidden");
  }
});

for (const [method, path, query] of [
  ["POST", "/applications/a/addPassword", undefined],
  ["POST", "/servicePrincipals/a/microsoft.graph.addPassword", undefined],
  ["POST", "/users/a/authentication/passwordMethods/p/resetPassword", undefined],
] as const) test(`raw ${method} ${path} returns a secret and is refused before sending unless the profile shows secrets`, async () => {
  const f = fixture();
  const session = new GraphSession(f.deps);
  let sends = 0;
  const args = { profile: appProfile, method, version: "v1.0", path, ...(query ? { query } : {}), payload: {}, transport: async () => { sends++; return json(200, {}); } };
  await assert.rejects(session.rawWrite(args), { code: "SECRETS_HIDDEN", suggestions: ["Nothing was sent", SHOW_SECRETS_HINT] });
  assert.equal(f.credentialCalls.length + sends, 0);
  assert.equal((await session.rawWrite({ ...args, profile: { ...appProfile, showSecrets: true } })).kind, "success");
  assert.equal(sends, 1);
});

test("sorts each Graph route into returns a secret or not", () => {
  const yes: [string, string, Record<string, string>?][] = [
    ["POST", "/applications/a/addPassword"], ["post", "/applications/a/Microsoft.Graph.AddPassword()"], ["POST", "/applications/a/%61ddPassword"],
    ["POST", "/users/a/authentication/temporaryAccessPassMethods"], ["POST", "/users/a/authentication/passwordMethods/p/resetPassword"],
    ["GET", "/informationProtection/bitlocker/recoveryKeys/k", { $select: "key" }], ["GET", "/informationProtection/bitlocker/recoveryKeys/k", { $SELECT: "id, key" }],
    ["GET", "/directory/deviceLocalCredentials/d", { $select: "credentials" }],
    ["POST", "/applications/a/ADDPASSWORD/"], ["POST", "/applications/a/addPassword."], ["POST", "/applications/a/addPassword,"],
    ["POST", "/applications/a/addPassword%20"], ["POST", "/applications/a/addPassword%2C%20."], ["POST", "/applications/a/addPassword/."],
    ["POST", "/applications/a//addPassword"], ["POST", "/applications/a/addPassword;x=1"], ["POST", "/applications/a/b/../addPassword"],
    ["GET", "/informationProtection/bitlocker/recoveryKeys/./k", { $select: "key" }],
    ["GET", "/informationProtection/bitlocker/recoveryKeys/k", { $select: "id", $SELECT: "key" }], ["GET", "/informationProtection/bitlocker/recoveryKeys/k", { $select: "*" }],
    ["GET", "/informationProtection/bitlocker/recoveryKeys", { $select: "key" }], ["GET", "/informationProtection/bitlocker/recoveryKeys/k/key"],
    ["GET", "/directory/deviceLocalCredentials", { $Select: "id,credentials" }], ["GET", "/directory/deviceLocalCredentials/d/credentials"],
    ["POST", "/applications/a/microsoft.graph.Microsoft.Graph.addPassword"],
    ["GET", "/informationProtection/bitlocker/recoveryKeys('k')/key"], ["GET", "/informationProtection/bitlocker/recoveryKeys(id='k')/key/$value"],
    ["GET", "/informationProtection/bitlocker/recoveryKeys/k/key/$value"], ["GET", "/informationProtection/bitlocker/recoveryKeys(%27k%27)", { $select: "key" }],
    ["GET", "/directory/deviceLocalCredentials('d')/credentials"], ["GET", "/directory/deviceLocalCredentials('d')/credentials/$value"], ["GET", "/directory/deviceLocalCredentials('d')", { $select: "*" }],
  ];
  const no: [string, string, Record<string, string>?][] = [
    ["POST", "/applications/a/addKey"], ["POST", "/applications/a/removePassword"], ["POST", "/me/changePassword"], ["DELETE", "/users/a/authentication/temporaryAccessPassMethods/t"],
    ["GET", "/users/a/authentication/temporaryAccessPassMethods"], ["GET", "/informationProtection/bitlocker/recoveryKeys/k"], ["GET", "/informationProtection/bitlocker/recoveryKeys", { $select: "id" }],
    ["GET", "/directory/deviceLocalCredentials/d"], ["GET", "/users/a/authentication/phoneMethods"],
    ["GET", "/informationProtection/bitlocker/recoveryKeys('k')"], ["GET", "/directory/deviceLocalCredentials('d')/deviceName"], ["GET", "/directory/deviceLocalCredentials()"],
  ];
  for (const [method, path, query] of yes) assert.equal(returnsSecret(method, path, query), true, `${method} ${path}`);
  for (const [method, path, query] of no) assert.equal(returnsSecret(method, path, query), false, `${method} ${path}`);
});

for (const status of [401, 403]) test(`a Graph ${status} reason is shown with its secrets hidden, and left out in a hosted run`, async () => {
  const body = JSON.stringify({ error: { code: "Denied", message: "Denied for https://x.example/f?sig=realsecret&tempauth=realsecret2" } });
  const refuse = async () => {
    const f = fixture();
    return new GraphSession(f.deps).rawWrite({ profile: appProfile, method: "PATCH", version: "v1.0", path: "/users/a", payload: {}, transport: async () => ({ status, headers: {}, body }) })
      .then(() => assert.fail("must be refused"), (caught: unknown) => record(caught));
  };
  const shown = await refuse();
  assert.ok(!JSON.stringify(shown).includes("realsecret"));
  assert.equal(shown.message, `write refused by graph.microsoft.com (HTTP ${status}), nothing was changed: Denied for https://x.example/f?sig=***redacted***&tempauth=***redacted***`);
  assert.deepEqual(shown.details, { httpStatus: status, graphCode: "Denied", graphMessage: "Denied for https://x.example/f?sig=***redacted***&tempauth=***redacted***" });
  setVendorSecretMode("hosted");
  try {
    const hosted = await refuse();
    assert.equal(hosted.message, `write refused by graph.microsoft.com (HTTP ${status}), nothing was changed`);
    assert.deepEqual(hosted.details, status === 401 ? { httpStatus: status } : { httpStatus: status, graphCode: "Denied" });
  } finally {
    setVendorSecretMode("hidden");
  }
});

test("the caller's own secret Graph echoes is hidden whole and as a whole word in that write's error, never inside other text", async () => {
  const payload = { passwordProfile: { password: "Caller-Pass-1" }, displayName: "Caller-Pass-1" };
  const write = (status: number, body: unknown) => {
    const f = fixture();
    return new GraphSession(f.deps).rawWrite({ profile: appProfile, method: "POST", version: "v1.0", path: "/users", payload, transport: async () => ({ status, headers: {}, body: JSON.stringify(body) }) });
  };
  const created = finished(await write(201, { id: "u", displayName: "Caller-Pass-1", note: "xCaller-Pass-1x", "Caller-Pass-1": "key" }));
  assert.deepEqual(created.response, { id: "u", displayName: "***redacted***", note: "xCaller-Pass-1x", "Caller-Pass-1": "key" });
  assert.equal(record(created).secretsHidden, undefined);
  const error = await write(400, { error: { code: "Weak", message: "Password Caller-Pass-1 is too weak, unlike xCaller-Pass-1x" } }).then(() => assert.fail("must fail"), (caught: unknown) => record(caught));
  assert.equal(record(error.details).graphMessage, "Password ***redacted*** is too weak, unlike xCaller-Pass-1x");
  for (const status of [400, 403]) {
    const cut = await write(status, { error: { code: "Weak", message: `${"x".repeat(289)} Caller-Pass-1 is too weak` } }).then(() => assert.fail("must fail"), (caught: unknown) => record(caught));
    assert.ok(!JSON.stringify([cut.message, cut.details]).includes("Caller"), String(status));
    assert.ok(String(record(cut.details).graphMessage).startsWith("x".repeat(289)));
  }
});

test("a query name given twice in any letter case is refused, in api get and in $batch", async () => {
  const f = fixture();
  await withConfig({ soc: bare }, {}, () => assert.rejects(executeArgv(["api", "get", "/informationProtection/bitlocker/recoveryKeys/k", "--odata", "$select=id&$SELECT=key"], f.deps), { code: "VALIDATION_ERROR", message: "Duplicate query key $SELECT" }));
  const session = new GraphSession(f.deps);
  let sends = 0;
  const batch = (url: string) => session.rawWrite({ profile: { ...appProfile, rawBatch: true }, method: "POST", version: "v1.0", path: "/$batch", payload: { requests: [{ id: "1", method: "GET", url }] }, transport: async () => { sends++; return json(200, { responses: [] }); } });
  await assert.rejects(batch("/informationProtection/bitlocker/recoveryKeys/k?$select=id&$Select=key"), { code: "POLICY_DENIED", message: "Duplicate batch query key $Select" });
  await assert.rejects(batch("/informationProtection/bitlocker/recoveryKeys/k?$select=*"), { code: "SECRETS_HIDDEN" });
  assert.equal(sends, 0);
  assert.equal(f.credentialCalls.length, 0);
});

test("text that assigns sig, tempauth or a token is hidden, a placeholder is not, and paging links stay", () => {
  const hidden = ["token=realsecret", "token=***redacted***realsecret=", "sig=***redacted***YWJj=", "sig=abc", "tempauth=v1.abc", "access_token=abc", "https://x.example/f?tempauth=abc&x=1",
    "a=1,token=abc", "header:sig=abc", "x|access_token=abc", "(token=abc)", "foo/token=abc", 'token="abc"', "a,sig=abc@example.com"];
  for (const value of hidden) assert.deepEqual(finishRedaction(redactGraphValue({ note: value })).value, { note: "***redacted***" }, value);
  assert.deepEqual(finishRedaction(redactGraphValue({ "@microsoft.graph.downloadUrl": "https://x.example/f?tempauth=abc" })).value, { "@microsoft.graph.downloadUrl": "***redacted***" });
  for (const value of ["token=***redacted***", "token='***redacted***'", "mytoken=abc", "token=", "$skiptoken=abc", "$deltatoken=abc", "next_token=abc", "sync-token=abc"]) assert.deepEqual(finishRedaction(redactGraphValue({ note: value })).value, { note: value }, value);
  const paging = { "@odata.deltaLink": "https://graph.microsoft.com/v1.0/drive/root/delta?token=next", "@odata.nextLink": "https://graph.microsoft.com/v1.0/users?$skiptoken=next" };
  assert.deepEqual(finishRedaction(redactGraphValue(paging)).value, paging);
  for (const name of ["tempauth", "access_token", "id_token", "refresh_token", "sig"]) {
    assert.deepEqual(finishRedaction(redactGraphValue({ "@odata.nextLink": `https://graph.microsoft.com/v1.0/users?${name}=abc` })).value, { "@odata.nextLink": "***redacted***" }, name);
  }
  for (const [text, expected] of [['bad token="super secret value" kept', "bad token=***redacted*** kept"], ["bad password='it\\'s secret' kept", "bad password=***redacted*** kept"], ['bad token="never closed', "bad token=***redacted***"], ['token="***redacted***"', 'token="***redacted***"']] as const) {
    assert.equal(hideGraphText(text), expected);
  }
  assert.deepEqual(finishRedaction(redactGraphValue({ hasSecrets: true, isPasswordSet: false, secret: true, password: null, passwords: [true, "p"] })).value,
    { hasSecrets: true, isPasswordSet: false, secret: true, password: null, passwords: [true, "***redacted***"] });
});

test("a describing word right before a secret word keeps the value readable", () => {
  const readable = { next_token: "page2", "resp.next_token": "page3", prevToken: "page1", sync_token: "s1", skipToken: "k", has_password: "yes", "meta.has_password": "no" };
  assert.deepEqual(finishRedaction(redactGraphValue(readable)).value, readable);
  assert.deepEqual(finishRedaction(redactGraphValue({ accessToken: "a", this_password: "b", nextTokenSecret: "c" })).value, { accessToken: "***redacted***", this_password: "***redacted***", nextTokenSecret: "***redacted***" });
});

test("a Graph 401 or 403 page that is not Graph's own error shape makes no refusal claim", async () => {
  for (const status of [401, 403]) {
    const f = fixture();
    const error = await new GraphSession(f.deps).rawWrite({ profile: appProfile, method: "PATCH", version: "v1.0", path: "/users/a", payload: {}, transport: async () => ({ status, headers: {}, body: "<html>proxy says no</html>" }) })
      .then(() => assert.fail("must fail"), (caught: unknown) => record(caught));
    assert.doesNotMatch(String(error.message), /nothing was changed/);
    assert.ok(strings(error.suggestions).some(line => line.includes("Read back the target")), String(error.suggestions));
  }
});

test("a Graph reason is hidden before it is cut, so no part of the tool's own secret is left", async () => {
  registerSecret("own-edge-secret-0123456789");
  const f = fixture();
  const body = JSON.stringify({ error: { code: "Denied", message: `${"a".repeat(290)}own-edge-secret-0123456789` } });
  const error = await new GraphSession(f.deps).rawWrite({ profile: appProfile, method: "PATCH", version: "v1.0", path: "/users/a", payload: {}, transport: async () => ({ status: 403, headers: {}, body }) })
    .then(() => assert.fail("must fail"), (caught: unknown) => record(caught));
  assert.doesNotMatch(JSON.stringify(error), /own-edge/);
});

for (const path of ["/applications/a/addKey", "/applications/a/federatedIdentityCredentials", "/users/a/changePassword"]) test(`raw POST ${path} only sets a credential and is an ordinary write`, async () => {
  const f = fixture();
  const session = new GraphSession(f.deps);
  let sends = 0;
  assert.equal((await session.rawWrite({ profile: appProfile, method: "POST", version: "v1.0", path, payload: {}, transport: async () => { sends++; return json(200, {}); } })).kind, "success");
  assert.equal(sends, 1);
});

for (const path of ["/$batch", "/%24batch"]) test(`raw batch ${path} is refused by rawBatch: false before credentials or transport, and allowed without it`, async () => {
  const f = fixture();
  const session = new GraphSession(f.deps);
  const payload = { requests: [{ id: "1", method: "GET", url: "/users?$skiptoken=opaque-value&$top=5" }] };
  const sent: { method: string; url: string; body?: string }[] = [];
  const args = { profile: appProfile, method: "POST" as const, version: "v1.0", path, payload, transport: async (request: (typeof sent)[number]) => { sent.push(request); return json(200, { responses: [{ id: "1", status: 200 }] }); } };
  await assert.rejects(session.rawWrite({ ...args, profile: { ...appProfile, rawBatch: false } }), { code: "POLICY_DENIED" });
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(sent.length, 0);
  const result = finished(await session.rawWrite(args));
  assert.deepEqual(result, { kind: "success", status: 200, response: { responses: [{ id: "1", status: 200 }] } });
  assert.equal(sent.length, 1);
  assert.equal(sent[0]!.method, "POST");
  assert.equal(sent[0]!.url, `https://graph.microsoft.com/v1.0${path}`);
  assert.deepEqual(JSON.parse(sent[0]!.body ?? ""), payload);
});

for (const [pack, path, otherPath] of [["mail", "/users/a/messages", "/security/alerts_v2"], ["security", "/security/alerts_v2", "/users/a/messages"]] as const) {
  for (const batchPath of ["/$batch", "/%24batch"]) test(`${pack} profile authorizes batch members independently for ${batchPath}`, async () => {
    const f = fixture();
    const session = new GraphSession(f.deps);
    const profile = { ...appProfile, enabledPacks: [pack], rawBatch: true };
    let sends = 0;
    const args = { profile, method: "POST" as const, version: "v1.0", path: batchPath, transport: async () => { sends++; return { status: 200, headers: {}, body: JSON.stringify({ responses: [{ id: "1", status: 200 }] }) }; } };
    assert.equal((await session.rawWrite({ ...args, payload: { requests: [{ id: "1", method: "GET", url: path }] } })).kind, "success");
    await assert.rejects(session.rawWrite({ ...args, payload: { requests: [{ id: "1", method: "GET", url: otherPath }] } }), { code: "POLICY_DENIED" });
    assert.equal(sends, 1);
  });
}

for (const name of ["ConsistencyLevel", "consistencylevel", "CONSISTENCYLEVEL"]) test(`batch accepts ${name} header for advanced queries`, async () => {
  const f = fixture();
  const session = new GraphSession(f.deps);
  const profile = { ...appProfile, rawBatch: true };
  const sent: string[] = [];
  const result = await session.rawWrite({ profile, method: "POST", version: "v1.0", path: "/$batch", payload: { requests: [{ id: "1", method: "GET", url: "/users?$count=true", headers: { [name]: "eventual" } }] }, transport: async ({ body }) => {
    sent.push(body ?? "");
    return json(200, { responses: [{ id: "1", status: 200 }] });
  } });
  assert.equal(result.kind, "success");
  assert.equal(sent.length, 1);
  assert.deepEqual(records(record(JSON.parse(sent[0]!)).requests)[0]?.headers, { [name]: "eventual" });
});

test("batch rejects advanced queries without a consistency header", async () => {
  const f = fixture();
  const session = new GraphSession(f.deps);
  const profile = { ...appProfile, rawBatch: true };
  let sends = 0;
  await assert.rejects(session.rawWrite({ profile, method: "POST", version: "v1.0", path: "/$batch", payload: { requests: [{ id: "1", method: "GET", url: "/users?$count=true" }] }, transport: async () => { sends++; return { status: 200, headers: {}, body: "{}" }; } }), { code: "POLICY_DENIED" });
  assert.equal(sends, 0);
});

for (const path of ["/drives/d/root", "/%64rives/d/root", "/shares/s/driveItem"]) test(`raw file route ${path} needs the files sensitive area`, async () => {
  const denied = read({ path });
  await assert.rejects(denied.run({}), error => record(error).code === "POLICY_DENIED" && /Sensitive area files/.test(outputText(record(error).message)));
  assert.equal(denied.credentialCalls.length, 0);
  const allowed = read({ path, profile: { ...delegatedProfile, sensitiveAreas: ["files"] } });
  assert.equal((await allowed.run({})).complete, true);
});

test("the files sensitive area does not admit raw mail routes", async () => {
  const f = read({ path: "/users/a/messages", profile: { ...delegatedProfile, sensitiveAreas: ["files"] } });
  await assert.rejects(f.run({}), error => /Pack mail/.test(outputText(record(error).message)));
  assert.equal(f.credentialCalls.length, 0);
});

for (const sensitiveAreas of [[], ["files"]] as const) test(`raw mail routes require the mail pack with sensitive areas ${sensitiveAreas.join(",")}`, async () => {
  const path = "/users/a/messages";
  const denied = read({ path, profile: { ...appProfile, sensitiveAreas }, scopes: undefined });
  await assert.rejects(denied.run({}), error => record(error).code === "POLICY_DENIED");
  const allowed = read({ path, profile: { ...appProfile, sensitiveAreas, enabledPacks: ["mail"] }, scopes: undefined });
  assert.equal((await allowed.run({})).complete, true);
});

test("raw collection preserves Graph metadata across pages", async () => {
  const f = read({ path: "/users/delta", limit: 1 }, json(200, { "@odata.count": 2, "@odata.deltaLink": "https://graph.microsoft.com/v1.0/users/delta?token=done", value: [{ id: "a" }, { id: "b" }] }));
  const partial = await f.run({});
  assert.equal(partial["@odata.count"], 2);
  const result = await f.run({ cursor: String(partial.cursor) });
  assert.equal(result["@odata.deltaLink"], "https://graph.microsoft.com/v1.0/users/delta?token=done");
  assert.deepEqual(result.value, [{ id: "b" }]);
});

test("raw delta queries reuse returned tokens and follow Graph continuation parameters", async () => {
  const deltaLink = "https://graph.microsoft.com/v1.0/users/delta?$deltatoken=next%2Btoken";
  const f = read({ path: "/users/delta" }, (_request, count) => count === 1
    ? json(200, { value: [{ id: "a" }], "@odata.deltaLink": deltaLink })
    : count === 2 ? json(200, { value: [{ id: "b" }], "@odata.nextLink": "https://graph.microsoft.com/v1.0/users/delta?$skiptoken=page2&custom=opaque" })
      : json(200, { value: [{ id: "c" }] }));
  const first = await f.run({});
  assert.equal(first["@odata.deltaLink"], deltaLink);
  const second = await f.run({ query: new URL(deltaLink).search.slice(1) });
  assert.deepEqual(second.value, [{ id: "b" }, { id: "c" }]);
  assert.equal(new URL(f.requests[1]!.url).searchParams.get("$deltatoken"), "next+token");
  assert.equal(new URL(f.requests[2]!.url).searchParams.get("$skiptoken"), "page2");
  assert.equal(new URL(f.requests[2]!.url).searchParams.get("custom"), "opaque");
});

test("raw query accepts an explicit skip token", async () => {
  const f = read({ path: "/users/delta", query: "$skiptoken=opaque%2Bvalue" });
  await f.run({});
  assert.equal(new URL(f.requests[0]!.url).searchParams.get("$skiptoken"), "opaque+value");
});

test("raw mail pages request only the remaining row allowance", async () => {
  const profile = { ...delegatedProfile, enabledPacks: ["mail"] } as const;
  const f = read({ path: "/me/messages", profile, scopes: "https://graph.microsoft.com/Mail.Read", limit: 100 }, (_request, count) => count === 1
    ? json(200, { value: Array.from({ length: 60 }, (_, i) => ({ id: String(i) })), "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/messages?$skiptoken=second&$top=100" })
    : count === 2 ? json(200, { value: Array.from({ length: 40 }, (_, i) => ({ id: String(i + 60) })), "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/messages?$skiptoken=third&$top=100" })
      : json(200, { value: [{ id: "100" }] }));
  const first = await f.run({});
  assert.equal(first.returned, 100);
  assert.equal(first.complete, false);
  assert.equal(new URL(f.requests[1]!.url).searchParams.get("$top"), "40");
  const resumed = await f.run({ cursor: String(first.cursor) });
  assert.deepEqual(resumed.value, [{ id: "100" }]);
  assert.equal(new URL(f.requests[2]!.url).searchParams.get("$top"), "100");
});

for (const odata of ["$count=true", '$search="displayName:x"']) test(`raw query ${odata} sends eventual consistency`, async () => {
  const f = read({ odata });
  assert.deepEqual(await f.run({}), { returned: 0, complete: true, value: [] });
  assert.equal(f.requests[0]!.headers.ConsistencyLevel, "eventual");
});

test("raw reads allow literal braces and uncatalogued roots", async () => {
  for (const path of ["/directoryObjects", "/domainDnsRecords", "/scopedRoleMemberships", "/users/{literal}"]) {
    const f = read({ path });
    await f.run({});
    assert.equal(new URL(f.requests[0]!.url).pathname, new URL(`https://graph.microsoft.com/v1.0${path}`).pathname);
  }
});

test("raw mail rejects oversized pages and protects attachment content", async () => {
  const profile = { ...delegatedProfile, enabledPacks: ["entra", "mail"] } as const;
  const args = { profile, scopes: "https://graph.microsoft.com/Mail.Read" };
  const f = read({ ...args, path: "/me/messages", limit: 1 }, json(200, { value: [{ id: "a" }, { id: "b" }] }));
  await assert.rejects(f.run({}), error => record(error).code === "GRAPH_ERROR");
  const attachment = read({ ...args, path: "/me/messages/a/attachments/b" }, json(200, { id: "b", contentBytes: "c2VjcmV0" }));
  assert.deepEqual(await attachment.run({}), { id: "b", contentBytes: "***redacted***" });
  const mime = read({ ...args, path: "/me/messages/a/$value" });
  await assert.rejects(mime.run({}), error => record(error).code === "POLICY_DENIED");
});

test("raw writes are sent without write opt-in, preview, confirmation or journal", async () => {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-raw-write-"));
  const previous = process.env.MG_AXI_WRITE_LOG;
  process.env.MG_AXI_WRITE_LOG = join(dir, "writes.log");
  try {
    const f = fixture();
    const sent: { method: string; url: string; body?: string }[] = [];
    const session = new GraphSession(f.deps);
    const result = finished(await session.rawWrite({ profile: appProfile, method: "PATCH", version: "v1.0", path: "/users/a", payload: { displayName: "Adele" }, transport: async request => { sent.push(request); return { status: 200, headers: {}, body: '{"id":"a","key":"secret","temporaryAccessPass":"pass-value"}' }; } }));
    assert.deepEqual(result, { kind: "success", status: 200, response: { id: "a", key: "***redacted***", temporaryAccessPass: "***redacted***" } });
    assert.equal(sent.length, 1);
    assert.equal(sent[0]!.method, "PATCH");
    assert.equal(sent[0]!.url, "https://graph.microsoft.com/v1.0/users/a");
    assert.deepEqual(JSON.parse(sent[0]!.body ?? ""), { displayName: "Adele" });
    assert.equal(existsSync(join(dir, "writes.log")), false);
  } finally {
    if (previous === undefined) delete process.env.MG_AXI_WRITE_LOG;
    else process.env.MG_AXI_WRITE_LOG = previous;
    rmSync(dir, { recursive: true, force: true });
  }
});

test("raw writes report an unknown outcome after transport loses the response", async () => {
  const f = fixture();
  const session = new GraphSession(f.deps);
  let sends = 0;
  await assert.rejects(session.rawWrite({
    profile: appProfile,
    method: "POST",
    version: "v1.0",
    path: "/users",
    payload: {},
    transport: async () => {
      sends++;
      throw new TypeError("socket closed before the response finished");
    },
  }), error => {
    assert.equal(record(error).code, "OUTCOME_UNKNOWN");
    assert.match(strings(record(error).suggestions).join(" "), /read back the target/i);
    return true;
  });
  assert.equal(sends, 1);
});

for (const value of ["1", "true", "TRUE"]) test(`MG_AXI_READ_ONLY=${value} refuses raw writes before credentials`, async () => {
  const previous = process.env.MG_AXI_READ_ONLY;
  process.env.MG_AXI_READ_ONLY = value;
  try {
    const f = fixture();
    let sends = 0;
    const session = new GraphSession(f.deps);
    await assert.rejects(session.rawWrite({ profile: appProfile, method: "DELETE", version: "v1.0", path: "/users/a", transport: async () => { sends++; return { status: 204, headers: {}, body: "" }; } }), error => record(error).code === "WRITES_DISABLED");
    assert.equal(sends, 0);
    assert.equal(f.credentialCalls.length, 0);
  } finally {
    if (previous === undefined) delete process.env.MG_AXI_READ_ONLY;
    else process.env.MG_AXI_READ_ONLY = previous;
  }
});

for (const value of [undefined, "0", "false"]) test(`MG_AXI_READ_ONLY=${value ?? "unset"} leaves raw writes open`, async () => {
  const previous = process.env.MG_AXI_READ_ONLY;
  if (value === undefined) delete process.env.MG_AXI_READ_ONLY;
  else process.env.MG_AXI_READ_ONLY = value;
  try {
    const session = new GraphSession(fixture().deps);
    const methods: string[] = [];
    assert.equal((await session.rawWrite({ profile: appProfile, method: "DELETE", version: "v1.0", path: "/users/a", transport: async request => { methods.push(request.method); return { status: 204, headers: {}, body: "" }; } })).kind, "success");
    assert.deepEqual(methods, ["DELETE"]);
  } finally {
    if (previous === undefined) delete process.env.MG_AXI_READ_ONLY;
    else process.env.MG_AXI_READ_ONLY = previous;
  }
});

test("raw beta writes still need a preview-enabled profile", async () => {
  const session = new GraphSession(fixture().deps);
  let sends = 0;
  const args = { method: "POST" as const, version: "beta", path: "/users", payload: {}, transport: async () => { sends++; return { status: 201, headers: {}, body: "{}" }; } };
  await assert.rejects(session.rawWrite({ ...args, profile: appProfile }), error => record(error).code === "POLICY_DENIED");
  assert.equal(sends, 0);
  assert.equal((await session.rawWrite({ ...args, profile: { ...appProfile, preview: true } })).kind, "success");
  assert.equal(sends, 1);
});

test("mail route without the mail pack is refused before credentials", async () => {
  const f = read({ path: "/me/messages" });
  await assert.rejects(f.run({}), error => /Pack mail is not enabled/.test(outputText(record(error).message)));
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

for (const pathname of ["https://graph.microsoft.com/v1.0/users", "/users?$top=2", "/users#frag", "users", ""] as const) test(`host/query/path escape ${pathname || "(empty)"} is refused`, async () => {
  const f = read({ path: pathname });
  await assert.rejects(f.run({}), error => record(error).code === "VALIDATION_ERROR" && /Refused raw path/.test(outputText(record(error).message)));
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

test("an unsupported api version is refused before credentials", async () => {
  const f = read({ apiVersion: "v2" });
  await assert.rejects(f.run({}), error => record(error).code === "VALIDATION_ERROR" && /Unsupported raw api version v2/.test(outputText(record(error).message)));
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

for (const binding of ["..", "."] as const) test(`dot segment ${binding} never reaches credentials`, async () => {
  const f = read({ path: `/users/${binding}` });
  await assert.rejects(f.run({}), error => record(error).code === "VALIDATION_ERROR");
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

test("application profiles refuse delegated scopes before credentials", async () => {
  const f = fixture(json(200, { value: [] }));
  await assert.rejects(
    runApiGet({ path: "/users", apiVersion: "v1.0", profile: appProfile, scopes }, f.deps),
    error => record(error).code === "VALIDATION_ERROR" && /\.default audience/.test(outputText(record(error).message)),
  );
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

for (const [path, body, result] of [
  ["/users/a", { id: "a" }, { id: "a" }],
  ["/users", { value: [{ id: "a" }] }, { returned: 1, complete: true, value: [{ id: "a" }] }],
] as const) test(`application read ${path} uses the configured audience without caller scopes`, async () => {
  const f = fixture(json(200, body));
  assert.deepEqual(await runApiGet({ path, apiVersion: "v1.0", profile: appProfile }, f.deps), result);
  assert.equal(f.credentialCalls.length, 1);
  assert.equal(f.credentialCalls[0]![0], "acquire");
  assert.deepEqual(f.credentialCalls[0]![2], ["https://graph.microsoft.com/.default"]);
  assert.equal(f.requests.length, 1);
  assert.equal(f.requests[0]!.headers.Authorization, "Bearer opaque-fixture-secret");
});

for (const path of ["/users/a", "/users"] as const) {
  for (const location of [
    "https://example.invalid/v1.0/users",
    "https://graph.microsoft.com/beta/users",
    "https://graph.microsoft.com/v1.0/groups",
  ] as const) test(`fetch-backed read ${path} refuses redirect to ${location}`, async t => {
    const requests: { url: string; options: RequestInit & { headers: Record<string, string> } }[] = [];
    t.mock.method(globalThis, "fetch", async (url: string, options: RequestInit & { headers: Record<string, string> }) => {
      requests.push({ url, options });
      return new Response("", { status: 302, headers: { Location: location } });
    });
    const f = fixture();
    await assert.rejects(
      runApiGet({ path, apiVersion: "v1.0", profile: delegatedProfile, scopes }, { ...f.deps, transport: fetchTransport }),
      { code: "POLICY_DENIED" },
    );
    assert.equal(requests.length, 1);
    assert.equal(requests[0]!.options.redirect, "manual");
  });
}

for (const [path, body, result] of [
  ["/users/a", { id: "a" }, { id: "a" }],
  ["/users", { value: [{ id: "a" }] }, { returned: 1, complete: true, value: [{ id: "a" }] }],
] as const) test(`fetch-backed read ${path} follows an authorized redirect`, async t => {
  const requests: { url: string; options: RequestInit & { headers: Record<string, string> } }[] = [];
  const target = `https://graph.microsoft.com/v1.0${path}?$select=id`;
  t.mock.method(globalThis, "fetch", async (url: string, options: RequestInit & { headers: Record<string, string> }) => {
    requests.push({ url, options });
    return requests.length === 1
      ? new Response("", { status: 302, headers: { Location: target } })
      : new Response(JSON.stringify(body), { status: 200 });
  });
  const f = fixture();
  assert.deepEqual(await runApiGet({ path, apiVersion: "v1.0", profile: delegatedProfile, scopes }, { ...f.deps, transport: fetchTransport }), result);
  assert.equal(requests.length, 2);
  assert.equal(new URL(requests[1]!.url).pathname, new URL(target).pathname);
  assert.equal(new URL(requests[1]!.url).searchParams.get("$select"), "id");
  assert.equal(requests[0]!.options.redirect, "manual");
  assert.equal(requests[1]!.options.redirect, "manual");
  assert.equal(requests[1]!.options.headers.Authorization, "Bearer opaque-fixture-secret");
});

test("collection read returns redacted rows with truthful completion", async () => {
  const f = read({}, json(200, { value: [{ id: "a", displayName: "AccountKey=fixture-secret" }] }));
  assert.deepEqual(await f.run({}), {
    returned: 1,
    complete: true,
    value: [{ id: "a", displayName: "***redacted***" }],
  });
  assert.equal(f.requests.length, 1);
  assert.equal(f.requests[0]!.method, "GET");
  assert.equal(new URL(f.requests[0]!.url).pathname, "/v1.0/users");
  assert.equal(f.requests[0]!.headers.Authorization, "Bearer opaque-fixture-secret");
});

test("$select travels on the authorized URL", async () => {
  const f = read({ odata: "$select=id,displayName" }, json(200, { value: [{ id: "a" }] }));
  await f.run({});
  assert.equal(f.requests[0]!.url, "https://graph.microsoft.com/v1.0/users?%24select=id%2CdisplayName");
});

for (const path of ["/users/a", "/users"] as const) test(`${path} returns the whole response with secret values redacted`, async () => {
  const row = { id: "a", jobTitle: "kept", ownedObjects: [{ id: "kept-too" }], passwordProfile: { password: "secret-value-123" } };
  const f = read({ path }, json(200, path === "/users" ? { value: [row] } : row));
  const result = await f.run({});
  assert.doesNotMatch(JSON.stringify(result), /secret-value-123/);
  const shown = path === "/users" ? (result.value as Record<string, unknown>[])[0]! : result;
  assert.equal(shown.jobTitle, "kept");
  assert.deepEqual(shown.ownedObjects, [{ id: "kept-too" }]);
});

test("a singleton route serves its whole body", async () => {
  const f = read({ path: "/me", scopes: "https://graph.microsoft.com/User.Read" }, json(200, { id: "a", jobTitle: "kept" }));
  assert.deepEqual(await f.run({}), { id: "a", jobTitle: "kept" });
  assert.equal(new URL(f.requests[0]!.url).pathname, "/v1.0/me");
});

test("a $count route returns the scalar count from its text body", async () => {
  const f = read({ path: "/users/$count" }, { status: 200, headers: { "content-type": "text/plain" }, body: "42" });
  assert.deepEqual(await f.run({}), { count: 42 });
  assert.equal(f.requests.length, 1);
});

test("--all follows @odata.nextLink continuations", async () => {
  const f = read({ limit: undefined }, (request, count) => count === 1
    ? json(200, { value: [{ id: "a" }], "@odata.nextLink": "https://graph.microsoft.com/v1.0/users?$skiptoken=abc" })
    : json(200, { value: [{ id: "b" }] }));
  assert.deepEqual(await f.run({}), { returned: 2, complete: true, value: [{ id: "a" }, { id: "b" }] });
  assert.equal(f.requests.length, 2);
});

test("row cap ends partial with the buffered remainder reason", async () => {
  const f = read({ limit: 2 }, json(200, { value: [{ id: "a" }, { id: "b" }, { id: "c" }] }));
  const result = await f.run({});
  assert.equal(result.complete, false);
  assert.match(outputText(result.reason), /row limit reached/);
  assert.deepEqual(records(result.value).map(row => row.id), ["a", "b"]);
  assert.match(strings(result.help).join("\n"), /--all/);
  assert.equal(typeof result.cursor, "string");
});

test("cursor resumes buffered rows and the next page with its original query", async () => {
  const f = read({ path: "/groups/g/members", limit: 2 }, (request, count) => count === 1
    ? json(200, { value: [{ id: "a" }, { id: "b" }, { id: "c" }], "@odata.nextLink": "https://graph.microsoft.com/v1.0/groups/g/members?$skiptoken=next" })
    : json(200, { value: [{ id: "d" }] }));
  const first = await f.run({});
  assert.equal(first.complete, false);
  assert.equal(first["@odata.nextLink"], undefined);
  assert.deepEqual(first.value, [{ id: "a" }, { id: "b" }]);
  assert.deepEqual(JSON.parse(Buffer.from(outputText(first.cursor), "base64url").toString("utf8")).buffered, [{ id: "c" }]);
  assert.deepEqual(await f.run({ cursor: outputText(first.cursor), limit: undefined }), { returned: 2, complete: true, value: [{ id: "c" }, { id: "d" }] });
  assert.equal(f.requests.length, 2);
  assert.equal(new URL(f.requests[1]!.url).searchParams.get("$skiptoken"), "next");
});

test("cursor preserves untruncated buffered strings", async () => {
  const long = "x".repeat(5000);
  const f = read({ limit: 1 }, json(200, { value: [{ id: "a" }, { id: "b", displayName: long }] }));
  const first = await f.run({});
  const resumed = await f.run({ cursor: outputText(first.cursor), full: true });
  assert.deepEqual(resumed, { returned: 1, complete: true, value: [{ id: "b", displayName: long }] });
  assert.equal(f.requests.length, 1);
});

test("throttled partial output exposes a usable cursor", async () => {
  const f = read({}, (request, count) => count === 1
    ? { status: 429, headers: { "Retry-After": "3600" } }
    : json(200, { value: [{ id: "a" }] }));
  const first = await f.run({});
  assert.equal(first.complete, false);
  assert.match(outputText(first.reason), /throttled/);
  assert.deepEqual(await f.run({ cursor: outputText(first.cursor) }), { returned: 1, complete: true, value: [{ id: "a" }] });
});

for (const [name, extra, padding] of [
  ["whitespace", {}, " ".repeat(2_500_001)],
  ["large string properties", { unreviewed: "x".repeat(2_500_001) }, ""],
  ["UTF-8 properties", { unreviewed: "é".repeat(1_250_001) }, ""],
] as const) test(`raw ${name} bytes enforce the budget before rows are buffered`, async () => {
  const firstBody = JSON.stringify({ value: [{ id: "a", ...extra }], "@odata.nextLink": "https://graph.microsoft.com/v1.0/users?$skiptoken=next" }) + padding;
  const secondBody = JSON.stringify({ value: [{ id: "b", ...extra }] }) + padding;
  const f = read({ full: true }, (request, count) => ({ status: 200, body: count === 1 ? firstBody : secondBody }));
  const result = await f.run({});
  assert.equal(result.complete, false);
  assert.match(outputText(result.reason), /byte budget exceeded/);
  assert.deepEqual(result.value, [{ id: "a", ...extra }]);
  assert.equal(f.requests.length, 2);
  assert.deepEqual(await f.run({ cursor: outputText(result.cursor) }), { returned: 1, complete: true, value: [{ id: "b", ...extra }] });
  assert.equal(f.requests.length, 2);
});

test("raw response preserves an upstream transport's received byte count", async () => {
  const f = read({}, { ...json(200, { value: [{ id: "a" }] }), receivedBodyBytes: 5_000_001 });
  const result = await f.run({});
  assert.equal(result.complete, false);
  assert.match(outputText(result.reason), /byte budget exceeded after 5000001 bytes/);
  assert.deepEqual(result.value, []);
  assert.deepEqual(await f.run({ cursor: outputText(result.cursor) }), { returned: 1, complete: true, value: [{ id: "a" }] });
  assert.equal(f.requests.length, 1);
});

for (const overrides of [
  { path: "/users" },
  { path: "/groups/h/members" },
  { profile: { ...delegatedProfile, clientId: "44444444-4444-4444-8444-444444444444" } },
  { scopes: "https://graph.microsoft.com/GroupMember.Read.All" },
  { odata: "$select=displayName" },
]) test(`cursor refuses changed bindings ${JSON.stringify(overrides)}`, async () => {
  const f = read({ path: "/groups/g/members", limit: 1 }, json(200, { value: [{ id: "a" }, { id: "b" }] }));
  const first = await f.run({ odata: "$select=id" });
  await assert.rejects(f.run({ ...overrides, cursor: outputText(first.cursor) }), { code: "VALIDATION_ERROR" });
  assert.equal(f.requests.length, 1);
});

test("singleton reads refuse collection cursors before credentials", async () => {
  const f = read({ path: "/users/a", cursor: "invalid" });
  await assert.rejects(f.run({}), { code: "VALIDATION_ERROR" });
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

test("raw output retains long strings with or without --full", async () => {
  const long = "x".repeat(5000);
  const over = read({}, json(200, { value: [{ id: "a", displayName: long }] }));
  const output = await over.run({});
  assert.equal(records(output.value)[0]!.displayName, long);
  assert.equal(output.help, undefined);
  const f = fixture(json(200, { value: [{ id: "a", displayName: long }] }));
  const full = await runApiGet({ path: "/users", apiVersion: "v1.0", profile: delegatedProfile, scopes, full: true }, f.deps);
  assert.equal(records(full.value)[0]!.displayName, long);
  assert.equal(full.help, undefined);
  const singleton = read({ path: "/users/a" }, json(200, { id: "a", description: long }));
  assert.equal((await singleton.run({})).description, long);
  const metadata = read({}, json(200, { "@odata.context": long, value: [{ id: "a", nested: { description: long } }] }));
  const result = await metadata.run({});
  assert.equal(result["@odata.context"], long);
  assert.equal(record(records(result.value)[0]!.nested).description, long);
});

const bin = resolve("dist/bin/mg-axi.js");
const profileConfig = JSON.stringify({ version: 1, defaultProfile: "soc", profiles: { soc: delegatedProfile } });

function cli(args: readonly string[], config: string | null = null, input = "", bootstrap?: string) {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-api-"));
  try {
    if (config) writeFileSync(join(dir, "config.json"), config, { mode: 0o600 });
    return spawnSync(process.execPath, bootstrap === undefined ? [bin, ...args] : ["--input-type=module", "-e", bootstrap, ...args], {
      encoding: "utf8", input, timeout: 10000,
      env: { PATH: process.env.PATH, SystemRoot: process.env.SystemRoot, HOME: dir, USERPROFILE: dir, XDG_CONFIG_HOME: join(dir, ".config"), MG_AXI_CONFIG: join(dir, "config.json") },
    });
  } finally { rmSync(dir, { recursive: true, force: true }); }
}

test("CLI renders safe response diagnostics on stdout for an HTML login page", () => {
  const body = "<html>private-response-value</html>";
  const bootstrap = `
    import { MsalProvider } from "./dist/msal-provider.js";
    import { Socket } from "node:net";
    Socket.prototype.connect = () => { throw new Error("Unexpected network request"); };
    MsalProvider.prototype.silent = async profile => ({
      token: "opaque-fixture-secret", expiresAt: Date.now() + 3600000,
      tenantId: profile.tenantId, clientId: profile.clientId, accountId: "synthetic-account",
    });
    globalThis.fetch = async () => new Response(${JSON.stringify(body)}, { status: 200, headers: { "content-type": "text/html; private=private-header-value" } });
    process.argv = [process.execPath, ${JSON.stringify(bin)}, ...process.argv.slice(1)];
    await (await import("./dist/cli.js")).main();
  `;
  const result = cli(["api", "get", "/users", "--scopes", scopes], profileConfig, "", bootstrap);
  assert.equal(result.status, 1);
  assert.equal(result.stderr, "");
  const output = record(decode(result.stdout));
  assert.equal(output.code, "RESPONSE_INVALID");
  assert.equal(output.status, 200);
  assert.equal(output.contentType, "text/html");
  assert.deepEqual(output.shape, [{ path: "$", type: "string" }]);
  assert.doesNotMatch(result.stdout, /private-response-value|private-header-value|opaque-fixture-secret/);
  assert.match(strings(output.help).join(" "), /API compatibility and proxy/);
});

test("api get help shows the positional path and flags", () => {
  const result = cli(["api", "get", "--help"]);
  assert.equal(result.status, 0);
  assert.match(result.stdout, /mg-axi api get <path>/);
  assert.match(result.stdout, /--odata/);
  assert.match(result.stdout, /--cursor/);
  assert.match(result.stdout, /--scopes/);
  assert.match(result.stdout, /--all/);
});

for (const method of ["post", "put", "patch", "delete"]) test(`api ${method} sends the method, path, query and body with no write gate`, async () => {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-raw-query-"));
  const previous = process.env.MG_AXI_CONFIG;
  const config = join(dir, "config.json");
  writeFileSync(config, JSON.stringify({ version: 1, defaultProfile: "soc", profiles: { soc: appProfile } }), { mode: 0o600 });
  process.env.MG_AXI_CONFIG = config;
  try {
    const f = fixture();
    const requests: { method: string; url: string; body?: string }[] = [];
    const result = await executeArgv(["api", method, "/users/a", "--query", "$select=id&custom=a%20b", "--body", '{"displayName":"Adele"}'], { ...f.deps, mutationTransport: async request => { requests.push(request); return { status: 204, headers: {}, body: "" }; } });
    assert.deepEqual(result, { kind: "success", status: 204, response: {} });
    assert.equal(requests.length, 1);
    assert.equal(requests[0]!.method, method.toUpperCase());
    assert.equal(new URL(requests[0]!.url).pathname, "/v1.0/users/a");
    assert.equal(new URL(requests[0]!.url).searchParams.get("$select"), "id");
    assert.equal(new URL(requests[0]!.url).searchParams.get("custom"), "a b");
    assert.deepEqual(JSON.parse(requests[0]!.body ?? ""), { displayName: "Adele" });
  } finally { process.env.MG_AXI_CONFIG = previous; rmSync(dir, { recursive: true, force: true }); }
});

test("api writes still accept the legacy --execute and --confirm flags", async () => {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-raw-legacy-"));
  const previous = process.env.MG_AXI_CONFIG;
  const config = join(dir, "config.json");
  writeFileSync(config, JSON.stringify({ version: 1, defaultProfile: "soc", profiles: { soc: appProfile } }), { mode: 0o600 });
  process.env.MG_AXI_CONFIG = config;
  try {
    const methods: string[] = [];
    const result = await executeArgv(["api", "delete", "/users/a", "--execute", "--confirm", "/users/a"], { ...fixture().deps, mutationTransport: async request => { methods.push(request.method); return { status: 204, headers: {}, body: "" }; } });
    assert.equal(record(result).kind, "success");
    assert.deepEqual(methods, ["DELETE"]);
  } finally { process.env.MG_AXI_CONFIG = previous; rmSync(dir, { recursive: true, force: true }); }
});

test("api writes are refused by an explicitly set MG_AXI_READ_ONLY", async () => {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-raw-read-only-"));
  const previous = { config: process.env.MG_AXI_CONFIG, readOnly: process.env.MG_AXI_READ_ONLY };
  const config = join(dir, "config.json");
  writeFileSync(config, JSON.stringify({ version: 1, defaultProfile: "soc", profiles: { soc: appProfile } }), { mode: 0o600 });
  process.env.MG_AXI_CONFIG = config;
  process.env.MG_AXI_READ_ONLY = "1";
  try {
    const f = fixture();
    let sends = 0;
    await assert.rejects(executeArgv(["api", "post", "/users", "--body", "{}"], { ...f.deps, mutationTransport: async () => { sends++; return { status: 201, headers: {}, body: "{}" }; } }), error => record(error).code === "WRITES_DISABLED");
    assert.equal(sends, 0);
    assert.equal(f.credentialCalls.length, 0);
  } finally {
    process.env.MG_AXI_CONFIG = previous.config;
    if (previous.readOnly === undefined) delete process.env.MG_AXI_READ_ONLY;
    else process.env.MG_AXI_READ_ONLY = previous.readOnly;
    rmSync(dir, { recursive: true, force: true });
  }
});

async function withConfig(profiles: Record<string, unknown>, env: Record<string, string>, run: () => Promise<void>) {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-settings-"));
  const config = join(dir, "config.json");
  const names = ["MG_AXI_CONFIG", ...Object.keys(env)];
  const previous = Object.fromEntries(names.map(name => [name, process.env[name]]));
  writeFileSync(config, JSON.stringify({ version: 1, defaultProfile: Object.keys(profiles)[0], profiles }), { mode: 0o600 });
  Object.assign(process.env, { MG_AXI_CONFIG: config }, Object.fromEntries(Object.entries(env).map(([name, value]) => [name, value.replace("<dir>", dir)])));
  try { await run(); } finally {
    for (const name of names) { if (previous[name] === undefined) delete process.env[name]; else process.env[name] = previous[name]; }
    rmSync(dir, { recursive: true, force: true });
  }
}

const bare = { mode: "application", tenantId: tenant, clientId: client, cloud: "commercial", auth: "federated", token: { env: "MG_AXI_TOKEN" } } as const;

test("only MG_AXI_HOSTED marks a run hosted, whatever the profile is named", () => withConfig({ artium: bare }, { MG_AXI_READ_ONLY: "false", MG_AXI_WRITE_LOG: "<dir>/writes.log", MG_AXI_HOSTED: "0" }, async () => {
  assert.equal(isHosted(new Profiles().resolve().profile), false);
  process.env.MG_AXI_HOSTED = "yes";
  assert.throws(() => new Profiles().resolve(), { code: "CONFIG_INVALID" });
  process.env.MG_AXI_HOSTED = "1";
  assert.equal(isHosted(new Profiles().resolve().profile), true);
}));

test("hosted by Artium without settings keeps the 0.1 defaults and redaction", () => withConfig({ soc: bare }, { MG_AXI_HOSTED: "1" }, async () => {
  const selected = new Profiles().resolve();
  assert.equal(isHosted(selected.profile), true);
  assert.deepEqual(selected.profile.writes, { allowWrites: false, operations: [] });
  assert.deepEqual([selected.profile.enabledPacks, selected.profile.sensitiveAreas, selected.profile.preview, selected.profile.rawBatch], [["entra"], [], false, false]);
  const f = fixture();
  const sent: string[] = [];
  const mutationTransport = async (request: { url: string }) => { sent.push(new URL(request.url).pathname); return { status: 200, headers: {}, body: JSON.stringify({ keyId: "k", secretText: "vendor-secret" }) }; };
  const created = record(await executeArgv(["api", "post", "/applications/a/addPassword", "--body", "{}"], { ...f.deps, mutationTransport }));
  assert.deepEqual(created.response, { keyId: "k", secretText: "***redacted***" });
  assert.equal(created.secretsHidden, undefined);
  await assert.rejects(executeArgv(["api", "post", "/$batch", "--body", JSON.stringify({ requests: [{ id: "1", method: "GET", url: "/users" }] })], { ...f.deps, mutationTransport }), { code: "POLICY_DENIED" });
  await assert.rejects(executeArgv(["api", "get", "/users/a/messages"], f.deps), { code: "POLICY_DENIED" });
  assert.deepEqual(sent, ["/v1.0/applications/a/addPassword"]);
}));

test("a hosted run without new settings prints the 0.1 hints and hook columns", async () => {
  const hints = async (argv: string[], code: string) => {
    const f = fixture();
    const error = await executeArgv(argv, { ...f.deps, mutationTransport: async () => assert.fail("must not send") }).then(() => assert.fail(`${argv.join(" ")} must be refused`), (caught: unknown) => record(caught));
    assert.equal(error.code, code);
    return error.suggestions;
  };
  await withConfig({ soc: bare }, { MG_AXI_HOSTED: "1", MG_AXI_READ_ONLY: "false" }, async () => {
    assert.deepEqual(await hints(["api", "get", "/users", "--api-version", "beta"], "POLICY_DENIED"), ["Enable preview explicitly for beta reads; v1.0 stays the default with no fallback"]);
    assert.deepEqual(await hints(["api", "get", "/drives/d/root/children"], "POLICY_DENIED"), ["Mail and file content stay disabled unless explicitly enabled for the profile"]);
    assert.deepEqual(await hints(["entra", "conditional-access", "policy", "update", "--id", tenant, "--state", "disabled", "--execute", "--confirm", tenant], "WRITES_DISABLED"),
      ["Writes are disabled for this profile", "Enable named writes explicitly in the profile configuration; see README.md for the write gates"]);
    const summary = record(decode(await hookSummary({ version: "0", configPath: process.env.MG_AXI_CONFIG, authPresence: () => "cached" })));
    assert.deepEqual(records(summary.profiles), [{ name: "soc", tenant, auth: "cached", namedWrites: "disabled" }]);
    const shown = record(record(await executeArgv(["profile", "show"])).profile);
    assert.deepEqual([shown.enabledPacks, shown.preview, "writes" in shown, "rawBatch" in shown, "showSecrets" in shown], [["entra"], false, false, false, false]);
  });
  await withConfig({ soc: { ...bare, showSecrets: false, rawBatch: false, writes: { allowWrites: false, operations: [] } } }, { MG_AXI_HOSTED: "1" }, async () => {
    const shown = record(record(await executeArgv(["profile", "show"])).profile);
    assert.deepEqual([shown.writes, shown.rawBatch, shown.showSecrets], [{ allowWrites: false, operations: [] }, false, false]);
  });
  await withConfig({ soc: bare }, {}, async () => {
    const shown = record(record(await executeArgv(["profile", "show"])).profile);
    assert.deepEqual([shown.writes, shown.rawBatch, shown.showSecrets], [{ allowWrites: true }, true, false]);
  });
  await withConfig({ soc: { ...bare, writes: { allowWrites: true } } }, { MG_AXI_HOSTED: "1" }, async () => {
    assert.throws(() => new Profiles().resolve(), { code: "CONFIG_INVALID", message: /Invalid write policy; use boolean allowWrites and an operations array$/ });
  });
});

test("an empty switch is unset, and an invalid one fails every command, also with a file profile", async () => {
  await withConfig({ soc: bare }, { MG_AXI_HOSTED: "", MG_AXI_SHOW_SECRETS: "" }, async () => {
    assert.equal(isHosted(new Profiles().resolve().profile), false);
    assert.equal(record(await executeArgv(["profile", "list"])).profiles !== undefined, true);
  });
  for (const env of [{ MG_AXI_SHOW_SECRETS: "maybe" }, { MG_AXI_HOSTED: "maybe" }] as Record<string, string>[]) await withConfig({ soc: bare }, env, async () => {
    await assert.rejects(executeArgv(["profile", "list"]), { code: "CONFIG_INVALID" });
  });
});

test("a standalone profile without settings hides returned secrets once, and showSecrets shows them", async () => {
  const user = "33333333-3333-4333-8333-333333333333";
  const answer = json(200, { id: user, displayName: "Adele", jobTitle: "AccountKey=vendor-secret" });
  const show = () => executeArgv(["entra", "user", "show", "--id", user, "--select", "id,displayName,jobTitle"], fixture(answer).deps);
  await withConfig({ soc: bare }, {}, async () => {
    const hidden = record(await show());
    assert.ok(!JSON.stringify(hidden).includes("vendor-secret"));
    assert.equal(hidden.secretsHidden, SECRETS_HIDDEN_NOTICE);
    assert.equal(JSON.stringify(hidden).split("showSecrets").length, 2);
    const f = fixture();
    await assert.rejects(executeArgv(["api", "post", "/applications/a/addPassword", "--body", "{}"], { ...f.deps, mutationTransport: async () => assert.fail("must not send") }), { code: "SECRETS_HIDDEN" });
    assert.equal(f.credentialCalls.length, 0);
  });
  await withConfig({ soc: { ...bare, showSecrets: true } }, {}, async () => {
    const shown = record(await show());
    assert.ok(JSON.stringify(shown).includes("AccountKey=vendor-secret"));
    assert.ok(!JSON.stringify(shown).includes("opaque-fixture-secret"));
    assert.equal(shown.secretsHidden, undefined);
  });
});

test("a hosted showSecrets false hides with the notice and refuses secret answers, and true shows them", async () => {
  const user = "33333333-3333-4333-8333-333333333333";
  const answer = json(200, { id: user, displayName: "Adele", jobTitle: "AccountKey=vendor-secret" });
  const show = () => executeArgv(["entra", "user", "show", "--id", user, "--select", "id,displayName,jobTitle"], fixture(answer).deps);
  await withConfig({ soc: { ...bare, showSecrets: false } }, { MG_AXI_HOSTED: "1" }, async () => {
    assert.equal(record(await show()).secretsHidden, SECRETS_HIDDEN_NOTICE);
    const f = fixture();
    await assert.rejects(executeArgv(["api", "post", "/applications/a/addPassword", "--body", "{}"], { ...f.deps, mutationTransport: async () => assert.fail("must not send") }), { code: "SECRETS_HIDDEN" });
  });
  await withConfig({ soc: { ...bare, showSecrets: true } }, { MG_AXI_HOSTED: "1" }, async () => {
    const shown = record(await show());
    assert.ok(JSON.stringify(shown).includes("AccountKey=vendor-secret"));
    assert.equal(shown.secretsHidden, undefined);
  });
});

test("the notice appears only when a hidden value is in the printed answer", () => withConfig({ soc: bare }, {}, async () => {
  const user = "33333333-3333-4333-8333-333333333333";
  const answer = () => json(200, { id: user, displayName: "Adele", jobTitle: "AccountKey=vendor-secret", officeLocation: "***redacted***" });
  const dropped = record(await executeArgv(["entra", "user", "show", "--id", user, "--select", "id,displayName"], fixture(answer()).deps));
  assert.equal(dropped.secretsHidden, undefined);
  const marker = record(await executeArgv(["entra", "user", "show", "--id", user, "--select", "id,officeLocation"], fixture(answer()).deps));
  assert.equal(marker.secretsHidden, undefined);
  const raw = record(await executeArgv(["api", "get", `/users/${user}`], fixture(answer()).deps));
  assert.equal(raw.secretsHidden, SECRETS_HIDDEN_NOTICE);
  assert.ok(!JSON.stringify(raw).includes("***hidden-"));
}));

test("phone numbers and every value type under a secret field follow the switch", async () => {
  const body = { id: "m", phoneNumber: "+1 555 0100", phoneType: "mobile", pin: 1234, password: 1234, clientSecret: { value: "x" }, passwordRequired: true, secrets: ["a"], keyId: null };
  const read = () => executeArgv(["api", "get", "/users/u/authentication/phoneMethods/m"], fixture(json(200, body)).deps);
  await withConfig({ soc: bare }, {}, async () => {
    const hidden = record(await read());
    assert.deepEqual([hidden.phoneNumber, hidden.password, hidden.clientSecret, hidden.passwordRequired, hidden.secrets, hidden.keyId, hidden.pin], ["***redacted***", "***redacted***", "***redacted***", true, ["***redacted***"], null, 1234]);
    assert.equal(hidden.secretsHidden, SECRETS_HIDDEN_NOTICE);
  });
  await withConfig({ soc: { ...bare, showSecrets: true } }, {}, async () => {
    const shown = record(await read());
    assert.deepEqual([shown.phoneNumber, shown.password, shown.passwordRequired], ["+1 555 0100", 1234, true]);
  });
  await withConfig({ soc: bare }, { MG_AXI_HOSTED: "1" }, async () => {
    const legacy = record(await read());
    assert.deepEqual([legacy.phoneNumber, legacy.password, legacy.clientSecret, legacy.passwordRequired, legacy.secrets], ["***redacted***", 1234, "***redacted***", true, ["a"]]);
    assert.equal(legacy.secretsHidden, undefined);
  });
});

test("a hidden row held in a cursor brings the notice on the page that prints it, and the cursor holds no mark", () => withConfig({ soc: bare }, {}, async () => {
  const answer = json(200, { value: [{ id: "1" }, { id: "2", jobTitle: "AccountKey=vendor-secret" }] });
  const first = record(await executeArgv(["api", "get", "/users", "--limit", "1"], fixture(answer).deps));
  assert.equal(first.secretsHidden, undefined);
  const cursor = Buffer.from(outputText(first.cursor), "base64url").toString("utf8");
  assert.ok(!cursor.includes("***hidden-") && !cursor.includes("vendor-secret"));
  const resumed = record(await executeArgv(["api", "get", "/users", "--cursor", outputText(first.cursor)], fixture(answer).deps));
  assert.deepEqual(records(resumed.value)[0]!.jobTitle, "***redacted***");
  assert.equal(resumed.secretsHidden, SECRETS_HIDDEN_NOTICE);
}));

test("a write preview hides the caller's secrets with showSecrets on, without the notice", () => {
  setVendorSecretMode("shown");
  try {
    const preview = finishRedaction(withSecretsNotice({ payload: hideGraphValue({ passwordProfile: { password: "caller-secret" }, displayName: "Adele" }) })).value;
    assert.deepEqual(preview, { payload: { passwordProfile: { password: "***redacted***" }, displayName: "Adele" } });
  } finally { setVendorSecretMode("hidden"); }
});

test("the tool's own credential is hidden in its base64, base64url, URL and JSON forms", () => {
  const secret = "own~credential/value+with?chars\\";
  registerSecret(secret);
  for (const offset of ["", "a", "ab"]) {
    const encoded = Buffer.from(`${offset}${secret}tail`).toString("base64");
    assert.ok(!redactSecrets(encoded).includes(Buffer.from(secret).toString("base64").slice(4, -4)), offset);
    assert.ok(!redactSecrets(`x${Buffer.from(`${offset}${secret}`).toString("base64url")}`).includes(Buffer.from(`${offset}${secret}`).toString("base64url").slice(8, -4)), offset);
  }
  assert.equal(redactSecrets(encodeURIComponent(secret)), "***redacted***");
  assert.equal(redactSecrets(JSON.stringify(secret).slice(1, -1)), "***redacted***");
  assert.equal(redactSecrets("short"), "short");
});

test("the tool's own secret is hidden URL-encoded with escapes in any letter case", () => {
  const secret = "own?client>secret&value";
  registerSecret(secret);
  const encoded = encodeURIComponent(secret);
  for (const variant of [encoded, encoded.toLowerCase(), encoded.replace("%3F", "%3f"), `x=${encoded.replace("%3E", "%3e")}&y=1`]) {
    assert.doesNotMatch(redactSecrets(variant), /client%3e|secret%26/i, variant);
    assert.ok(redactSecrets(variant).includes("***redacted***"), variant);
  }
  assert.equal(redactSecrets("%3f%3E unrelated"), "%3f%3E unrelated");
  registerSecret("own(sec)ret!a/b*c'd");
  for (const form of ["own%28sec%29ret%21a%2Fb%2Ac%27d", "own(sec)ret!a\\/b*c'd"]) assert.equal(redactSecrets(`x ${form} y`), "x ***redacted*** y", form);
  for (const both of ['sec/ret"with\\esc\n12345', "a/b\\c/d-12345"]) {
    registerSecret(both);
    assert.equal(redactSecrets(JSON.stringify({ note: both }).replaceAll("/", "\\/")), '{"note":"***redacted***"}', both);
  }
  registerSecret("ééé€");
  assert.equal(redactSecrets(`x ${Buffer.from("ééé€").toString("base64").slice(0, 12)} y`), "x ***redacted*** y");
});

test("the tool's own secret is hidden right after a percent sign, in every escape case, plain and base64", () => {
  const secret = "ab12?cd34>ef56~~~>>>";
  registerSecret(secret);
  const url = encodeURIComponent(secret);
  const core = Buffer.from(secret).toString("base64").slice(0, Math.floor(Buffer.byteLength(secret) * 8 / 6));
  const cases = (form: string) => [form, form.replace(/%[0-9A-F]{2}/g, escape => escape.toLowerCase()), form.replace(/%[0-9A-F]{2}/, escape => escape.toLowerCase())];
  for (const prefix of ["%", "%2", "%2f", "%%", "100%a"]) {
    for (const form of [...cases(url), ...cases(encodeURIComponent(core)), core]) assert.equal(redactSecrets(`x ${prefix}${form} y`), `x ${prefix}***redacted*** y`, `${prefix}${form}`);
  }
});

test("a secret is never kept because a placeholder sits beside it, on random layouts", () => {
  let seed = 7;
  const next = () => (seed = (seed * 1103515245 + 12345) % 2 ** 31);
  const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
  for (let round = 0; round < 300; round++) {
    const own = Array.from({ length: 12 + next() % 20 }, () => alphabet[next() % alphabet.length]).join("");
    registerSecret(own);
    const encoded = Buffer.from(own).toString("base64");
    const forms = [own, encoded, encoded.replace(/=+$/, ""), `AccountKey=${own}`, `token=${own}=`];
    const pieces = ["***redacted***", "token=***redacted***", "AccountKey=***redacted***", "=", "==", ...forms];
    const text = Array.from({ length: 2 + next() % 5 }, () => pieces[next() % pieces.length]).join(next() % 2 ? "" : " ") + forms[next() % forms.length];
    const shown = redactSecrets(text);
    assert.ok(!shown.includes(own), text);
    assert.ok(!shown.includes(encoded.slice(0, Math.floor(own.length * 8 / 6))), text);
    assert.deepEqual(finishRedaction(redactGraphValue({ note: `AccountKey=***redacted***vendor${round}YWJj=` })).value, { note: "***redacted***" });
  }
});

test("a number under a plural secret word counts something and stays visible", () => {
  assert.deepEqual(finishRedaction(redactGraphValue({ maxTokens: 5, tokenCount: 3, max_tokens: 7, primaryKeys: 2, password: 1234, accountKey: 9 })).value,
    { maxTokens: 5, tokenCount: 3, max_tokens: 7, primaryKeys: 2, password: "***redacted***", accountKey: "***redacted***" });
});

test("truncation never cuts the finished placeholder either", () => {
  assert.equal(cutBeforeMark("ab***redacted***cd", 5), 2);
  assert.equal(cutBeforeMark("ab***redacted***cd", 16), 16);
  const mark = hiddenMark();
  assert.equal(cutBeforeMark(`ab${mark}cd`, 5), 2);
  assert.equal(cutBeforeMark(`ab${mark}cd`, 2 + mark.length), 2 + mark.length);
});

test("a POST answer with a byte order mark reads as JSON", async () => {
  const original = globalThis.fetch;
  globalThis.fetch = (async () => new Response(new Uint8Array([0xef, 0xbb, 0xbf, ...Buffer.from('{"ok":true}')]), { status: 200 })) as typeof fetch;
  try {
    const response = await fetchTransport({ method: "POST", url: "http://127.0.0.1:9/v1.0/security/runHuntingQuery", headers: {}, body: "{}" } as TransportRequest);
    assert.deepEqual(JSON.parse(response.body), { ok: true });
  } finally { globalThis.fetch = original; }
});

test("a value of any type is hidden under a name that ends in a secret word, and settings named after one stay visible", () => withConfig({ soc: bare }, {}, async () => {
  const body = { id: "g", isAssignableToRole: true, passwordSyncEnabled: false, passwordValidityPeriodInDays: 90, passwordProfile: { forceChange: true, password: "p" }, sasToken: 1234, containerSas: { href: "x" }, containersasurl: "https://example.invalid/?sv=1" };
  const output = record(await executeArgv(["api", "get", "/groups/g"], fixture(json(200, body)).deps));
  assert.deepEqual([output.isAssignableToRole, output.passwordSyncEnabled, output.passwordValidityPeriodInDays, output.passwordProfile], [true, false, 90, { forceChange: true, password: "***redacted***" }]);
  assert.deepEqual([output.sasToken, output.containerSas, output.containersasurl], ["***redacted***", "***redacted***", "***redacted***"]);
}));

test("profile create leaves every read/write and secrets setting out of the file", () => withConfig({ soc: bare }, {}, async () => {
  const profiles = new Profiles();
  profiles.create("batch", tenant, client, "commercial", false, { federated: true });
  const stored = JSON.parse(readFileSync(profiles.path, "utf8"));
  assert.deepEqual(stored.profiles.soc, bare);
  for (const field of ["enabledPacks", "preview", "sensitiveAreas", "writes", "rawWrites", "rawBatch", "showSecrets"]) assert.equal(Object.hasOwn(stored.profiles.batch, field), false, field);
}));

test("missing api path fails with usage output", () => {
  const result = cli(["api", "get"]);
  assert.equal(result.status, 2);
  assert.equal(record(decode(result.stdout)).code, "VALIDATION_ERROR");
});

test("CLI rejects conflicting raw query aliases", () => {
  const result = cli(["api", "get", "/users", "--query", "$top=1", "--odata", "$top=2", "--scopes", scopes], profileConfig);
  assert.equal(result.status, 2);
  assert.match(outputText(record(decode(result.stdout)).error), /either --query or --odata/);
});

test("CLI passes --cursor to collection validation", () => {
  const result = cli(["api", "get", "/users", "--cursor", "invalid", "--scopes", scopes], profileConfig);
  assert.equal(result.status, 2);
  assert.match(outputText(record(decode(result.stdout)).error), /Invalid collection cursor/);
});

test("CLI resumes a cursor larger than the argv limit through stdin", async () => {
  const home = mkdtempSync(join(tmpdir(), "mg-axi-cursor-profile-"));
  const config = join(home, "config.json");
  writeFileSync(config, profileConfig, { mode: 0o600 });
  try {
    const rows = Array.from({ length: 200 }, (_, i) => ({ id: String(i), description: "x".repeat(1000) }));
    const f = read({ path: "/groups", limit: 1, odata: "$top=200&$select=id,description" }, json(200, { value: rows }));
    const first = await f.run({ profile: new Profiles(config).resolve("soc").profile });
    assert.ok(Buffer.byteLength(outputText(first.cursor)) > 265000);
    assert.match(strings(first.help).join("\n"), /--cursor -.*stdin/);
    const bootstrap = `
    import { MsalProvider } from "./dist/msal-provider.js";
    MsalProvider.prototype.silent = async profile => ({
      token: "opaque-fixture-secret", expiresAt: Date.now() + 3600000,
      tenantId: profile.tenantId, clientId: profile.clientId, accountId: "synthetic-account",
    });
    globalThis.fetch = async () => { throw new Error("Unexpected network request"); };
    process.argv = [process.execPath, ${JSON.stringify(bin)}, ...process.argv.slice(1)];
    await (await import("./dist/cli.js")).main();
    `;
    const result = cli(["api", "get", "/groups", "--cursor", "-", "--all", "--scopes", scopes], profileConfig, `${first.cursor}\n`, bootstrap);
    assert.equal(result.error, undefined);
    assert.equal(result.status, 0);
    assert.equal(result.stderr, "");
    assert.deepEqual(record(decode(result.stdout)), { returned: 199, complete: true, value: rows.slice(1) });
  } finally { rmSync(home, { recursive: true, force: true }); }
});

for (const token of ["", "invalid"] as const) test(`CLI stdin cursor refuses ${token || "empty input"}`, () => {
  const result = cli(["api", "get", "/users", "--cursor", "-", "--scopes", scopes], profileConfig, token);
  assert.equal(result.status, 2);
  assert.match(outputText(record(decode(result.stdout)).error), /Invalid collection cursor/);
});

test("stdin cursors retain resource binding checks", async () => {
  const f = read({ path: "/groups/g/members", limit: 1 }, json(200, { value: [{ id: "a" }, { id: "b" }] }));
  const first = await f.run({});
  const result = cli(["api", "get", "/groups/h/members", "--cursor", "-", "--scopes", scopes], profileConfig, outputText(first.cursor));
  assert.equal(result.status, 2);
  assert.match(outputText(record(decode(result.stdout)).error), /Invalid collection cursor|context does not match/);
});

test("stdin cursor input enforces the size ceiling", () => {
  const result = cli(["api", "get", "/users", "--cursor", "-", "--scopes", scopes], profileConfig, "a".repeat(MAX_CURSOR_BYTES + 1));
  assert.equal(result.status, 2);
  assert.match(outputText(record(decode(result.stdout)).error), /cursor exceeds 16000000 bytes/);
});

test("inline cursor input enforces the same size ceiling before credentials", async () => {
  const f = read({ cursor: "a".repeat(MAX_CURSOR_BYTES + 1) });
  await assert.rejects(f.run({}), error => record(error).code === "VALIDATION_ERROR" && /cursor exceeds 16000000 bytes/.test(outputText(record(error).message)));
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});

test("top help discovers the raw read leaf through its group", () => {
  const result = cli(["--help"]);
  assert.equal(result.status, 0);
  assert.match(result.stdout, /mg-axi api --help/);
  const group = cli(["api", "--help"]);
  assert.equal(group.status, 0);
  assert.match(group.stdout, /mg-axi api get --help/);
});

const tenantLookupScope = "https://graph.microsoft.com/CrossTenantInformation.ReadBasic.All";
const commerceRawScope = "https://graph.microsoft.com/Organization.Read.All";
const lookupTenant = "55555555-5555-4555-8555-555555555555";
const lookupCommerce = "66666666-6666-4666-8666-666666666666";

for (const [profile, scopeArgs] of [[delegatedProfile, { scopes: tenantLookupScope }], [appProfile, {}]] as const) {
  test(`${profile.mode} raw tenant lookup by domain binds the canonical function URL`, async () => {
    const row = { tenantId: lookupTenant, defaultDomainName: "example.invalid", displayName: "Example", federationBrandName: null };
    const f = fixture(json(200, row));
    await runApiGet({ path: "/tenantRelationships/findTenantInformationByDomainName(domainName='example.invalid')", apiVersion: "v1.0", profile, ...scopeArgs }, f.deps);
    assert.equal(f.requests[0]!.url, "https://graph.microsoft.com/v1.0/tenantRelationships/findTenantInformationByDomainName(domainName='example.invalid')");
  });

  test(`${profile.mode} raw tenant lookup by tenant ID binds the canonical function URL`, async () => {
    const row = { tenantId: lookupTenant, defaultDomainName: "example.invalid", displayName: "Example", federationBrandName: null };
    const f = fixture(json(200, row));
    await runApiGet({ path: `/tenantRelationships/findTenantInformationByTenantId(tenantId='${lookupTenant}')`, apiVersion: "v1.0", profile, ...scopeArgs }, f.deps);
    assert.equal(f.requests[0]!.url, `https://graph.microsoft.com/v1.0/tenantRelationships/findTenantInformationByTenantId(tenantId='${lookupTenant}')`);
  });
}

for (const [profile, scopeArgs] of [[delegatedProfile, { scopes: commerceRawScope }], [appProfile, {}]] as const) {
  test(`${profile.mode} raw commerce-key lookup binds the canonical function URL`, async () => {
    const row = { id: "860697e3-b0aa-4196-a6c6-7ec361ed58f7", commerceSubscriptionId: lookupCommerce, status: "Enabled" };
    const f = fixture(json(200, row));
    await runApiGet({ path: `/directory/subscriptions(commerceSubscriptionId='${lookupCommerce}')`, apiVersion: "v1.0", profile, odata: "$select=id,commerceSubscriptionId,status", ...scopeArgs }, f.deps);
    assert.equal(f.requests[0]!.url, `https://graph.microsoft.com/v1.0/directory/subscriptions(commerceSubscriptionId='${lookupCommerce}')?%24select=id%2CcommerceSubscriptionId%2Cstatus`);
  });
}

for (const scopes of [undefined, "https://example.invalid/User.Read"] as const) test(`delegated raw read with scopes ${scopes ?? "(none)"} is refused before credentials`, async () => {
  const f = read({ path: "/users", scopes });
  await assert.rejects(f.run({}), error => record(error).code === "VALIDATION_ERROR" && /full https:\/\/graph.microsoft.com\/ names/.test(outputText(record(error).message)));
  assert.equal(f.credentialCalls.length, 0);
  assert.equal(f.requests.length, 0);
});
