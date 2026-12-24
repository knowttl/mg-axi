import type { MutationTransportRequest, MutationTransportResponse } from "../dist/mutations.js";
import { record, records, text, authFakes, type CredentialStub, type CredentialArgs, type ProfileConfig } from "./fixtures/typed.ts";
import type { TransportRequest, TransportResponse } from "../dist/graph-session.js";
import type { TestContext } from "node:test";
import assert from "node:assert/strict";
import { mkdtempSync, readFileSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { decode, encode } from "@toon-format/toon";
import { executeArgv } from "../dist/cli.js";
import { Profiles } from "../dist/profiles.js";

const mailbox = "mailbox@contoso.example";
const rule = { displayName: "Reviewed", sequence: 1, isEnabled: true, conditions: { subjectContains: ["Review"] }, actions: { markAsRead: true } };
const response = (body: unknown) => ({ status: 200, headers: {}, body: JSON.stringify(body) });
function fixture(t: TestContext, action: string, options: {
  payload?: unknown;
  read?: (id: string, count: number) => TransportResponse;
  write?: () => MutationTransportResponse;
} = {}) {
  const directory = mkdtempSync(join(tmpdir(), "mg-axi-rule-writes-"));
  const previousExitCode = process.exitCode;
  t.after(() => { process.exitCode = previousExitCode; rmSync(directory, { recursive: true, force: true }); });
  const config = join(directory, "config.json"), journalPath = join(directory, "writes.log"), file = join(directory, "rule.json");
  writeFileSync(file, JSON.stringify(options.payload ?? (action === "create" ? rule : { isEnabled: false })));
  const profiles = new Profiles(config);
  const tenant = "11111111-1111-4111-8111-111111111111", client = "22222222-2222-4222-8222-222222222222";
  profiles.create("soc", tenant, client, "commercial", false);
  profiles.create("batch", tenant, client, "commercial", false, { federated: true });
  const configuration: ProfileConfig = JSON.parse(readFileSync(config, "utf8"));
  for (const profile of Object.values(configuration.profiles)) {
    profile.enabledPacks = ["mail"];
    profile.writes = { allowWrites: true, operations: ["mail.rule.create", "mail.rule.update", "mail.rule.delete"] };
  }
  configuration.profiles["soc-second"] = structuredClone(configuration.profiles.soc!);
  configuration.profiles["soc-other-tenant"] = Object.assign(structuredClone(configuration.profiles.soc!), { tenantId: "33333333-3333-4333-8333-333333333333" });
  writeFileSync(config, JSON.stringify(configuration));
  const reads: TransportRequest[] = [], writes: MutationTransportRequest[] = [], credentials: { profile: CredentialArgs[0]; scopes: CredentialArgs[1] }[] = [];
  const auth: CredentialStub = { credential: async (profile, scopes) => {
    credentials.push({ profile, scopes });
    return { token: "opaque-fixture-token", tenantId: profile.tenantId, clientId: profile.clientId, accountId: "fixture", username: mailbox };
  } };
  const confirm = action === "create" ? "Reviewed" : "Rule+ID=,Other+ID=";
  const run = (extra: readonly string[] = [], profile = "soc", target = "me", ids = "Rule+ID=,Other+ID=") => executeArgv([
    "mail", "rule", action, "--mailbox", target, ...(action === "create" ? [] : ["--ids", ids]),
    ...(action === "delete" ? [] : ["--file", file]), "--profile", profile, "--config", config, ...extra,
  ], { delegated: authFakes(auth).delegated, application: authFakes(auth).application, journalPath,
    transport: async request => {
      reads.push(request);
      const id = decodeURIComponent(new URL(request.url).pathname.split("/").at(-1)!);
      return options.read?.(id, reads.length) ?? response(action === "create" ? { value: [] } : { id, isReadOnly: false, actions: { markAsRead: true }, body: "unreviewed-state" });
    }, mutationTransport: async request => {
      writes.push(request);
      assert.equal(JSON.parse(text(readFileSync(journalPath, "utf8").trim().split("\n").at(-1))).kind, "intent");
      return options.write?.() ?? { status: action === "delete" ? 204 : action === "create" ? 201 : 200, headers: {}, body: action === "delete" ? "" : '{"id":"new-id","body":"unreviewed-response"}' };
    },
  });
  const journal = () => existsSync(journalPath) ? readFileSync(journalPath, "utf8").trim().split("\n").map(line => record(JSON.parse(line))) : [];
  return { run, reads, writes, credentials, journal, config, configuration, file, confirm };
}

for (const action of ["create", "update", "delete"]) {
  test(`rule ${action} previews without writes or audit`, async t => {
    const f = fixture(t, action);
    const result = record(decode(encode(record(await f.run()))));
    assert.ok(records(result.results).every(row => row.status === "dry-run"));
    assert.equal(f.writes.length, 0); assert.equal(f.journal().length, 0);
    assert.ok(!JSON.stringify(result).includes("unreviewed-"));
  });
  for (const [profile, target] of [["soc", "me"], ["soc", mailbox], ["batch", mailbox]] as const) test(`rule ${action} executes with ${profile}/${target}`, async t => {
    const f = fixture(t, action);
    const result = record(await f.run(["--execute", "--confirm", f.confirm], profile, target));
    const count = action === "create" ? 1 : 2;
    assert.deepEqual(records(result.results).map(row => row.status), Array(count).fill("success"));
    assert.equal(f.writes.length, count); assert.equal(f.reads.length, count * 2);
    assert.deepEqual(f.journal().map(row => row.kind), Array.from({ length: count }, () => ["intent", "outcome"]).flat());
    for (const request of f.writes) {
      assert.equal(request.method, action === "create" ? "POST" : action === "update" ? "PATCH" : "DELETE");
      assert.ok(request.url.startsWith(`https://graph.microsoft.com/v1.0/${target === "me" ? "me" : "users/mailbox%40contoso.example"}/mailFolders/inbox/messageRules`));
      assert.deepEqual(request.body === undefined ? undefined : JSON.parse(request.body), action === "delete" ? undefined : action === "create" ? rule : { isEnabled: false });
    }
    if (profile === "soc") {
      assert.equal(f.credentials.filter(row => row.scopes?.[0] === "https://graph.microsoft.com/MailboxSettings.ReadWrite").length, count);
      assert.ok(f.credentials.every(row => ["https://graph.microsoft.com/MailboxSettings.Read", "https://graph.microsoft.com/MailboxSettings.ReadWrite"].includes(row.scopes?.[0]!)));
    } else assert.ok(f.credentials.every(row => row.scopes === undefined));
    assert.ok(!JSON.stringify(result).includes("unreviewed-"));
    assert.ok(!JSON.stringify(f.journal()).includes("subjectContains"));
  });
  for (const [extra, code] of [[["--execute"], "CONFIRM_REQUIRED"], [["--execute", "--confirm", "wrong"], "CONFIRM_MISMATCH"], [["--api-version", "beta"], "VALIDATION_ERROR"]] as const) test(`rule ${action} refuses ${code} before credentials`, async t => {
    const f = fixture(t, action);
    await assert.rejects(f.run(extra), { code });
    assert.equal(f.credentials.length, 0); assert.equal(f.reads.length, 0); assert.equal(f.writes.length, 0);
  });
  for (const [gate, change, code] of [
    ["pack", (p: ProfileConfig["profiles"][string]) => { p.enabledPacks = ["entra"]; }, "POLICY_DENIED"],
    ["writes", (p: ProfileConfig["profiles"][string]) => { p.writes.allowWrites = false; }, "WRITES_DISABLED"],
    ["operation", (p: ProfileConfig["profiles"][string]) => { p.writes.operations = ["mail.message.mark"]; }, "OPERATION_NOT_WRITABLE"],
  ] as const) test(`rule ${action} enforces ${gate} before credentials`, async t => {
    const f = fixture(t, action);
    change(f.configuration.profiles.soc!); writeFileSync(f.config, JSON.stringify(f.configuration));
    await assert.rejects(f.run(), { code });
    assert.equal(f.credentials.length, 0); assert.equal(f.reads.length, 0); assert.equal(f.writes.length, 0);
  });
  for (const status of [403, 429, 503]) test(`rule ${action} sends once on ${status} and stops the batch`, async t => {
    const f = fixture(t, action, { write: () => ({ status, headers: {}, body: '{"error":{"message":"private-echo"}}' }) });
    const result = record(await f.run(["--execute", "--confirm", f.confirm]));
    assert.equal(records(result.results)[0]!.status, status === 503 ? "unknown" : "failed");
    assert.equal(f.writes.length, 1); assert.equal(process.exitCode, 1);
    assert.ok(!JSON.stringify(result).includes("private-echo"));
    if (action !== "create") assert.equal(records(result.results)[1]!.status, "not-attempted");
  });
  test(`rule ${action} refuses me for application profiles`, async t => {
    const f = fixture(t, action);
    await assert.rejects(f.run([], "batch", "me"), { code: "POLICY_DENIED" });
    assert.equal(f.reads.length, 0); assert.equal(f.writes.length, 0);
  });
  test(`rule ${action} sends another mailbox to Graph and passes its 403 on`, async t => {
    const f = fixture(t, action, { write: () => ({ status: 403, headers: {}, body: '{"error":{"code":"ErrorAccessDenied","message":"Access is denied."}}' }) });
    const result = record(await f.run(["--execute", "--confirm", f.confirm], "soc", "other@contoso.example"));
    assert.equal(records(result.results)[0]!.status, "failed");
    assert.equal(f.writes.length, 1);
    assert.ok(f.writes[0]!.url.includes("/users/other%40contoso.example/"));
  });
}
for (const payload of [[], {}, { id: "bad" }, { sequence: -1 }, { isEnabled: "true" }, { conditions: { unknown: true } }, { conditions: { withinSizeRange: { minimumSize: 10, maximumSize: 1 } } }, { conditions: { fromAddresses: [{ emailAddress: { address: "x", secret: "bad" } }] } }, { actions: { markAsRead: "true" } }, { actions: { forwardTo: "external@contoso.example" } }, { actions: { permanentDelete: "true" } }]) {
  test(`rule file rejects invalid shape ${JSON.stringify(payload)}`, async t => {
    const f = fixture(t, "update", { payload });
    await assert.rejects(f.run(), { code: "VALIDATION_ERROR" });
    assert.equal(f.credentials.length, 0); assert.equal(f.reads.length, 0);
  });
}
for (const content of ["{bad-json-private", " ".repeat(65537), Buffer.from([0xff])]) test("rule file rejects malformed, oversized or invalid UTF-8 input without echo", async t => {
  const f = fixture(t, "create"); writeFileSync(f.file, content);
  await assert.rejects(f.run(), error => record(error).code === "VALIDATION_ERROR" && !text(record(error).message).includes("bad-json-private"));
  assert.equal(f.credentials.length, 0);
});
test("create requires a complete rule", async t => {
  const f = fixture(t, "create", { payload: { displayName: "Reviewed" } });
  await assert.rejects(f.run(), { code: "VALIDATION_ERROR" }); assert.equal(f.credentials.length, 0);
});
for (const action of ["update", "delete"]) {
  test(`rule ${action} refuses read-only rules`, async t => {
    const f = fixture(t, action, { read: id => response({ id, isReadOnly: true, actions: {} }) });
    const result = record(await f.run(["--execute", "--confirm", f.confirm]));
    assert.equal(records(result.results)[0]!.code, "POLICY_DENIED"); assert.equal(f.writes.length, 0);
  });
  for (const ids of ["a,a", "a/../b", Array.from({ length: 21 }, (_, i) => `id${i}`).join(",")]) test(`rule ${action} validates target selection`, async t => {
    const f = fixture(t, action);
    await assert.rejects(f.run([], "soc", "me", ids), { code: "VALIDATION_ERROR" }); assert.equal(f.credentials.length, 0);
  });
}
const forwardTo = (address: string) => ({ forwardTo: [{ emailAddress: { address } }] });
const ack = (preview: Record<string, unknown>): string[] => {
  assert.match(String(preview.riskAcknowledgement), /^[0-9a-f]{16}(,[0-9a-f]{16})*$/);
  return ["--acknowledge-risk", String(preview.riskAcknowledgement)];
};
for (const actions of [forwardTo("external@contoso.example"), { permanentDelete: true }]) test(`update refuses ${Object.keys(actions)[0]} gained after the preview read`, async t => {
  const f = fixture(t, "update", { read: (id, count) => response({ id, isReadOnly: false, actions: count === 1 ? {} : actions }) });
  const result = record(await f.run(["--execute", "--confirm", f.confirm]));
  assert.equal(records(result.results)[0]!.code, "RISK_ACK_REQUIRED"); assert.equal(f.writes.length, 0);
  assert.equal(f.journal().at(-1)!.outcome, "NOT_SENT");
});
test("update refuses a rule whose forwarding recipient changed after the acknowledged preview", async t => {
  let address = "external@contoso.example";
  const f = fixture(t, "update", { read: id => response({ id, isReadOnly: false, actions: forwardTo(address) }) });
  const preview = record(await f.run([], "soc", "me", "Rule+ID="));
  address = "another@contoso.example";
  const result = record(await f.run(["--execute", "--confirm", "Rule+ID=", ...ack(preview)], "soc", "me", "Rule+ID="));
  assert.equal(records(result.results)[0]!.code, "RISK_ACK_MISMATCH"); assert.equal(f.writes.length, 0);
});
for (const [key, value] of [["forwardTo", [{ emailAddress: { address: "external@contoso.example" } }]], ["forwardAsAttachmentTo", [{ emailAddress: { address: "external@contoso.example" } }]], ["redirectTo", [{ emailAddress: { address: "external@contoso.example" } }]], ["permanentDelete", true]] as const) {
  test(`create with ${key} previews a warning and sends only with the preview digest`, async t => {
    const payload = { ...rule, actions: { [key]: value } };
    const f = fixture(t, "create", { payload });
    const preview = record(await f.run());
    assert.ok((preview.warnings as string[]).some(line => line.includes(key) && /no recovery|outside this mailbox/.test(line)));
    assert.equal(f.writes.length, 0);
    const refused = record(await f.run(["--execute", "--confirm", f.confirm]));
    assert.equal(records(refused.results)[0]!.code, "RISK_ACK_REQUIRED"); assert.equal(f.writes.length, 0);
    const result = record(await f.run(["--execute", "--confirm", f.confirm, ...ack(preview)]));
    assert.equal(records(result.results)[0]!.status, "success");
    assert.deepEqual(JSON.parse(f.writes[0]!.body!), payload);
  });
}
test("create refuses a rule file swapped for one with the same name after the preview", async t => {
  const f = fixture(t, "create", { payload: { ...rule, actions: forwardTo("external@contoso.example") } });
  const preview = record(await f.run());
  writeFileSync(f.file, JSON.stringify({ ...rule, actions: forwardTo("another@contoso.example") }));
  const result = record(await f.run(["--execute", "--confirm", f.confirm, ...ack(preview)]));
  assert.equal(records(result.results)[0]!.code, "RISK_ACK_MISMATCH"); assert.equal(f.writes.length, 0);
});
for (const [where, profile] of [["tenant", "soc-other-tenant"], ["profile", "soc-second"]] as const) test(`create refuses a digest from a preview on another ${where} and sends nothing`, async t => {
  const f = fixture(t, "create", { payload: { ...rule, actions: forwardTo("external@contoso.example") } });
  const preview = record(await f.run());
  const result = record(await f.run(["--execute", "--confirm", f.confirm, ...ack(preview)], profile));
  assert.equal(records(result.results)[0]!.code, "RISK_ACK_MISMATCH"); assert.equal(f.writes.length, 0);
  assert.equal(f.journal().filter(row => row.kind === "intent").length, 0);
});
test("risk refusals keep their own guidance and suggestions", async t => {
  const f = fixture(t, "create", { payload: { ...rule, actions: forwardTo("external@contoso.example") } });
  const preview = record(await f.run());
  for (const [extra, code] of [[[], "RISK_ACK_REQUIRED"], [["--acknowledge-risk", "0123456789abcdef"], "RISK_ACK_MISMATCH"]] as const) {
    const row = records(record(await f.run(["--execute", "--confirm", f.confirm, ...extra])).results)[0]!;
    assert.equal(row.code, code);
    assert.match(String(row.guidance), code === "RISK_ACK_REQUIRED" ? /needs --acknowledge-risk with the preview digest/ : /does not match the current risk/);
    assert.match(String(row.guidance), /The change was not sent/);
    assert.doesNotMatch(String(row.guidance), /never replay/);
    assert.deepEqual(row.suggestions, ["Preview again without --execute on this profile, check the warnings, and repeat --execute with the riskAcknowledgement value it prints"]);
  }
  assert.equal(f.writes.length, 0); assert.ok(preview.riskAcknowledgement);
});
test("a malformed --acknowledge-risk digest is refused before any read", async t => {
  const f = fixture(t, "create", { payload: { ...rule, actions: forwardTo("external@contoso.example") } });
  await assert.rejects(f.run(["--execute", "--confirm", f.confirm, "--acknowledge-risk", "0123456789ABCDEF"]), { code: "VALIDATION_ERROR", message: /16 lower-case hexadecimal/ });
  assert.equal(f.reads.length, 0); assert.equal(f.writes.length, 0);
});
for (const [name, actions] of [
  ["a recipient without an address", { forwardTo: [{ emailAddress: { name: "No address" } }] }],
  ["a forwardTo that is not a list", { forwardTo: { emailAddress: { address: "external@contoso.example" } } }],
  ["a forwardTo that is false", { forwardTo: false }],
  ["a permanentDelete that is not a boolean", { permanentDelete: "true" }],
] as const) test(`update warns of ${name} on the current rule as unknown`, async t => {
  const f = fixture(t, "update", { read: id => response({ id, isReadOnly: false, actions }) });
  const preview = record(await f.run([], "soc", "me", "Rule+ID="));
  assert.ok((preview.warnings as string[]).some(line => /currently has (?:forwardTo|permanentDelete) unknown/.test(line)));
  assert.match(String(preview.riskAcknowledgement), /^[0-9a-f]{16}$/);
});
for (const actions of [{ permanentDelete: false }, { permanentDelete: null, forwardTo: null }, { forwardTo: [], redirectTo: [] }, { moveToFolder: "archive" }]) test(`update of a rule with ${JSON.stringify(actions)} needs no acknowledgement`, async t => {
  const f = fixture(t, "update", { read: id => response({ id, isReadOnly: false, actions }) });
  const preview = record(await f.run([], "soc", "me", "Rule+ID="));
  assert.equal(preview.warnings, undefined); assert.equal(preview.riskAcknowledgement, undefined);
  const result = record(await f.run(["--execute", "--confirm", "Rule+ID="], "soc", "me", "Rule+ID="));
  assert.equal(records(result.results)[0]!.status, "success");
});
test("a secret in a rule file recipient is redacted in the warning and the refusal", async t => {
  const secret = ["eyJhbGciOiJIUzI1NiJ9", "eyJzdWIiOiJ0ZXN0In0", "c2lnbmF0dXJlLXZhbHVl"].join(".");
  const f = fixture(t, "create", { payload: { ...rule, actions: forwardTo(`user+${secret}@contoso.example`) } });
  const preview = record(await f.run());
  const refused = record(await f.run(["--execute", "--confirm", f.confirm]));
  assert.equal(records(refused.results)[0]!.code, "RISK_ACK_REQUIRED");
  for (const shown of [preview, refused]) {
    assert.ok(JSON.stringify(shown).includes("The rule file sets forwardTo"));
    for (const part of secret.split(".")) assert.ok(!JSON.stringify(shown).toLowerCase().includes(part.toLowerCase()));
  }
  assert.equal(f.writes.length, 0);
});
test("a preview hides a secret-shaped recipient in its warning even with showSecrets", async t => {
  const secret = ["eyJhbGciOiJIUzI1NiJ9", "eyJzdWIiOiJ0ZXN0In0", "c2lnbmF0dXJlLXZhbHVl"].join(".");
  const f = fixture(t, "create", { payload: { ...rule, actions: forwardTo(`user+${secret}@contoso.example`) } });
  Object.assign(f.configuration.profiles.soc!, { showSecrets: true });
  writeFileSync(f.config, JSON.stringify(f.configuration));
  const preview = record(await f.run());
  assert.ok((preview.warnings as string[]).some(line => line.includes("The rule file sets forwardTo ***redacted***")));
  for (const part of secret.split(".")) assert.ok(!JSON.stringify(preview).toLowerCase().includes(part.toLowerCase()));
  assert.equal(f.writes.length, 0);
});
test("two secrets in recipients on the rule show redacted and still give different digests", async t => {
  const secret = (payload: string) => ["eyJhbGciOiJIUzI1NiJ9", payload, "c2lnbmF0dXJlLXZhbHVl"].join(".");
  let address = `user+${secret("eyJzdWIiOiJ0ZXN0In0")}@contoso.example`;
  const f = fixture(t, "update", { read: id => response({ id, isReadOnly: false, actions: forwardTo(address) }) });
  const preview = record(await f.run([], "soc", "me", "Rule+ID="));
  assert.ok((preview.warnings as string[]).some(line => line.includes("currently has forwardTo ***redacted***")));
  const execute = () => f.run(["--execute", "--confirm", "Rule+ID=", ...ack(preview)], "soc", "me", "Rule+ID=");
  address = `other+${secret("eyJzdWIiOiJvdGhlciJ9")}@other.example`;
  const refused = record(await execute());
  assert.equal(records(refused.results)[0]!.code, "RISK_ACK_MISMATCH"); assert.equal(f.writes.length, 0);
  for (const shown of [preview, refused, f.journal()]) assert.ok(!/eyJ/i.test(JSON.stringify(shown)));
  address = `USER+${secret("eyJzdWIiOiJ0ZXN0In0")}@Contoso.example`;
  assert.equal(records(record(await execute()).results)[0]!.status, "success"); assert.equal(f.writes.length, 1);
});
test("swapping one of several redacted recipients, or its action, needs a new preview", async t => {
  const secret = (payload: string) => `user+${["eyJhbGciOiJIUzI1NiJ9", payload, "c2lnbmF0dXJlLXZhbHVl"].join(".")}@contoso.example`;
  const to = (...addresses: string[]) => addresses.map(address => ({ emailAddress: { address } }));
  const a = secret("eyJzdWIiOiJ0ZXN0In0"), b = secret("eyJzdWIiOiJvdGhlciJ9"), c = secret("eyJzdWIiOiJ0aGlyZCJ9");
  let actions: unknown = { forwardTo: to(a, b) };
  const f = fixture(t, "update", { read: id => response({ id, isReadOnly: false, actions }) });
  const flags = ack(record(await f.run([], "soc", "me", "Rule+ID=")));
  const execute = async () => records(record(await f.run(["--execute", "--confirm", "Rule+ID=", ...flags], "soc", "me", "Rule+ID=")).results)[0]!;
  for (actions of [{ forwardTo: to(a, c) }, { redirectTo: to(a, b) }, { forwardAsAttachmentTo: to(a, b) }]) assert.equal((await execute()).code, "RISK_ACK_MISMATCH");
  assert.equal(f.writes.length, 0);
  actions = { forwardTo: to(b, a) };
  assert.equal((await execute()).status, "success");
});
test("the digest compares file recipients to Graph's in one form and the file is sent as written", async t => {
  const written = { isEnabled: true, actions: { forwardTo: [{ emailAddress: { address: "Zed@Contoso.example" } }, { emailAddress: { address: "abe@contoso.example" } }] } };
  const tidy = { isEnabled: true, actions: { forwardTo: [{ emailAddress: { address: "abe@contoso.example" } }, { emailAddress: { address: "zed@contoso.example" } }] } };
  const f = fixture(t, "update", { payload: tidy, read: id => response({ id, isReadOnly: false, actions: {} }) });
  const preview = record(await f.run([], "soc", "me", "Rule+ID="));
  writeFileSync(f.file, JSON.stringify(written));
  const result = record(await f.run(["--execute", "--confirm", "Rule+ID=", ...ack(preview)], "soc", "me", "Rule+ID="));
  assert.equal(records(result.results)[0]!.status, "success");
  assert.deepEqual(JSON.parse(f.writes[0]!.body!), written);
});
test("update of rules that already forward warns and sends with the preview digests", async t => {
  const f = fixture(t, "update", { read: id => response({ id, isReadOnly: false, actions: forwardTo("external@contoso.example") }) });
  const preview = record(await f.run());
  assert.ok((preview.warnings as string[]).some(line => line.includes("currently has forwardTo external@contoso.example")));
  assert.equal(String(preview.riskAcknowledgement).split(",").length, 2);
  const result = record(await f.run(["--execute", "--confirm", f.confirm, ...ack(preview)]));
  assert.ok(records(result.results).every(row => row.status === "success")); assert.equal(f.writes.length, 2);
});
test("Graph refusal of a forwarding rule is passed on with Graph's error code", async t => {
  const payload = { ...rule, actions: forwardTo("external@contoso.example") };
  const f = fixture(t, "create", { payload, write: () => ({ status: 403, headers: {}, body: '{"error":{"code":"ErrorAccessDenied","message":"Access is denied."}}' }) });
  const preview = record(await f.run());
  const result = record(await f.run(["--execute", "--confirm", f.confirm, ...ack(preview)]));
  const row = records(result.results)[0]!;
  assert.equal(row.status, "failed"); assert.equal(row.httpStatus, 403); assert.equal(row.graphCode, "ErrorAccessDenied"); assert.equal(f.writes.length, 1);
});
for (const actions of [{ permanentDelete: true }, forwardTo("external@contoso.example")]) test(`delete removes a rule with ${Object.keys(actions)[0]} without a risk warning`, async t => {
  const f = fixture(t, "delete", { read: id => response({ id, isReadOnly: false, actions }) });
  const preview = record(await f.run());
  assert.equal(preview.warnings, undefined); assert.equal(preview.riskAcknowledgement, undefined);
  assert.ok(records(record(await f.run(["--execute", "--confirm", f.confirm])).results).every(row => row.status === "success"));
});
test("delete still removes a rule that gained forwarding between the reads", async t => {
  const f = fixture(t, "delete", { read: (id, count) => response({ id, isReadOnly: false, actions: count === 1 ? {} : forwardTo("external@contoso.example") }) });
  const result = record(await f.run(["--execute", "--confirm", f.confirm]));
  assert.ok(records(result.results).every(row => row.status === "success")); assert.equal(f.writes.length, 2);
  assert.equal(result.warnings, undefined);
});
test("create reports unknown when Graph omits the new ID", async t => {
  const f = fixture(t, "create", { write: () => response({}) });
  assert.equal(records(record(await f.run(["--execute", "--confirm", f.confirm])).results)[0]!.status, "unknown"); assert.equal(f.writes.length, 1);
});
test("rule previews truncate with a full escape hatch", async t => {
  const f = fixture(t, "update", { payload: { conditions: { subjectContains: ["x".repeat(501)] } } });
  assert.match(text(record(records(record(await f.run()).results)[0]!.preview).proposedChange), /truncated/);
  assert.deepEqual(JSON.parse(text(record(records(record(await f.run(["--full"])).results)[0]!.preview).proposedChange)), { conditions: { subjectContains: ["x".repeat(501)] } });
});
test("rule output redacts protected values even with full output", async t => {
  const secret = "-----BEGIN PRIVATE KEY-----fixture-----END PRIVATE KEY-----";
  const f = fixture(t, "create", { payload: { ...rule, displayName: secret, conditions: { subjectContains: [secret] } } });
  const result = record(await f.run(["--full"]));
  assert.ok(!JSON.stringify(result).includes(secret));
  assert.match(text(records(result.results)[0]!.id), /redacted/);
});
test("rule writes honor forced read-only before credentials", async t => {
  const previous = process.env.MG_AXI_READ_ONLY;
  t.after(() => { if (previous === undefined) delete process.env.MG_AXI_READ_ONLY; else process.env.MG_AXI_READ_ONLY = previous; });
  process.env.MG_AXI_READ_ONLY = "1";
  const f = fixture(t, "delete");
  await assert.rejects(f.run(), { code: "WRITES_DISABLED" });
  assert.equal(f.credentials.length, 0); assert.equal(f.reads.length, 0);
});
