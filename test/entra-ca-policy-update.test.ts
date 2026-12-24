import type { MutationTransport, MutationTransportRequest } from "../dist/mutations.js";
import { record, records, text as outputText, strings, authFakes, type CredentialStub, type CredentialArgs, type OutputRecord } from "./fixtures/typed.ts";
import type { GraphTransport, TransportRequest, TransportResponse } from "../dist/graph-session.js";
import assert from "node:assert/strict";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { executeArgv } from "../dist/cli.js";
import { Profiles } from "../dist/profiles.js";
import { capabilityDocument, skillCommandTable } from "../dist/docs.js";

// WRITE-04 acceptance through the real CLI interface with fixture-only
// transports: reviewed-field allowlist refusal, current-versus-proposed
// diff preview through the READ-03 route, lockout-analysis refusal and
// acknowledgement, disabled operation when analysis is unavailable, typed
// confirmation, refusal without opt-in or under forced read-only, unknown
// outcome on timeout, journal intent/outcome. No live instance, real
// credential or customer data exists.

const tenant = "11111111-1111-4111-8111-111111111111";
const client = "22222222-2222-4222-8222-222222222222";
const policyId = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
const WRITE_SCOPES = [
  "https://graph.microsoft.com/Policy.Read.All",
  "https://graph.microsoft.com/Policy.ReadWrite.ConditionalAccess",
];
const READ_SCOPES = ["https://graph.microsoft.com/Policy.Read.All"];
const MUTATION_URL = `https://graph.microsoft.com/v1.0/identity/conditionalAccess/policies/${policyId}`;
const POLICY_SELECT = "id,displayName,state,conditions,grantControls,sessionControls";

function basePolicy(overrides: OutputRecord = {}) {
  return {
    id: policyId,
    displayName: "Baseline CA policy",
    state: "enabled",
    conditions: {
      clientAppTypes: ["all"],
      applications: { includeApplications: ["All"], excludeApplications: [] },
      users: { includeUsers: ["11111111-2222-4333-8444-555555555555"], excludeUsers: [], excludeGroups: [] },
    },
    grantControls: { operator: "OR", builtInControls: ["mfa"] },
    sessionControls: { applicationEnforcedRestrictions: null, cloudAppSecurity: null },
    ...overrides,
  };
}

function allUsersPolicy(overrides: OutputRecord = {}) {
  return basePolicy({
    conditions: { ...basePolicy().conditions, users: { includeUsers: ["All"], excludeUsers: [], excludeGroups: [] } },
    ...overrides,
  });
}

function setupProfiles() {
  const dir = mkdtempSync(join(tmpdir(), "mg-axi-write-04-"));
  const previous = process.env.MG_AXI_CONFIG;
  process.env.MG_AXI_CONFIG = join(dir, "config.json");
  const profiles = new Profiles();
  profiles.create("soc", tenant, client, "commercial", false);
  profiles.create("batch", tenant, client, "commercial", false, { federated: true });
  return { dir, previous };
}

// Hand-enabling mirrors production: no command writes the writes object.
function enableWrites(dir: string, name = "soc") {
  const path = join(dir, "config.json");
  const config = JSON.parse(readFileSync(path, "utf8"));
  config.profiles[name].writes = { allowWrites: true, operations: ["entra.conditional-access.policy.update"] };
  writeFileSync(path, JSON.stringify(config, null, 2));
}

function teardown(state: ReturnType<typeof setupProfiles>) {
  process.env.MG_AXI_CONFIG = state.previous;
  rmSync(state.dir, { recursive: true, force: true });
}

function json(status: number, body: unknown): TransportResponse {
  return { status, headers: {}, body: JSON.stringify(body) };
}

// reads: scripted policy answers (object, or { status } for read errors);
// every read must hit the READ-03 policy show route with the reviewed
// select. mutation: scripted PATCH answers or thrown errors.
function fixture({ reads = [basePolicy()], mutation = [{ status: 204, body: "" }] }: { reads?: readonly unknown[]; mutation?: readonly (Error | { status: number; body?: unknown })[] } = {}) {
  const readRequests: TransportRequest[] = [];
  const mutRequests: MutationTransportRequest[] = [];
  const credCalls: [string, ...CredentialArgs][] = [];
  let readIndex = 0;
  let mutIndex = 0;
  const transport: GraphTransport = async request => {
    readRequests.push(request);
    const url = new URL(request.url);
    const match = /^\/v1\.0\/identity\/conditionalAccess\/policies\/([^/]+)$/.exec(url.pathname);
    assert.ok(match, `unexpected read route ${url.pathname}`);
    assert.equal(url.searchParams.get("$select"), POLICY_SELECT);
    const next = readIndex < reads.length ? reads[readIndex++] : reads[reads.length - 1];
    if (next !== null && typeof next === "object" && "status" in next && !("id" in next)) {
      return json((next as { status: number }).status, { error: { code: "fixture-read-error", message: "synthetic read failure" } });
    }
    return json(200, next);
  };
  const mutationTransport: MutationTransport = async request => {
    mutRequests.push(request);
    const next = mutIndex < mutation.length ? mutation[mutIndex++] : mutation[mutation.length - 1];
    if (next instanceof Error) throw next;
    return { status: next!.status, headers: {}, body: (next!.body as string | undefined) ?? "" };
  };
  const credential = (mode: string): CredentialStub => ({
    credential: async (...args) => {
      credCalls.push([mode, ...args]);
      return {
        token: `opaque-fixture-${mode}-token`,
        expiresAt: Date.now() + 3_600_000,
        tenantId: tenant,
        clientId: client,
        ...(mode === "delegated" ? { accountId: "synthetic-account" } : {}),
      };
    },
  });
  const delegated = credential("delegated");
  const application = credential("application");
  const journalPath = join(mkdtempSync(join(tmpdir(), "mg-axi-write-04-journal-")), "writes.log");
  const overrides = { transport, delegated: authFakes(delegated).delegated, application: authFakes(application).application, mutationTransport, journalPath };
  return { readRequests, mutRequests, credCalls, journalPath, overrides };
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

function ack(preview: unknown): string[] {
  const digest = record(preview).riskAcknowledgement;
  assert.match(String(digest), /^[0-9a-f]{16}$/);
  return ["--acknowledge-risk", String(digest)];
}

function updateArgs(extra: readonly string[] = []) {
  return ["entra", "conditional-access", "policy", "update", "--id", policyId, "--profile", "soc", ...extra];
}

test("preview shows the current-versus-proposed diff and sends nothing", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    const result = await executeArgv(updateArgs(["--state", "disabled"]), f.overrides);
    assert.equal(record(record(result).preview).operation, "entra.conditional-access.policy.update");
    assert.equal(record(record(result).preview).target, policyId);
    assert.equal(record(record(result).preview).method, "PATCH");
    assert.equal(record(record(result).preview).url, MUTATION_URL);
    assert.equal(record(record(result).preview).effect, "disruptive");
    assert.deepEqual(record(record(result).preview).changes, [{ field: "state", current: "enabled", proposed: "disabled" }]);
    assert.equal(record(record(result).preview).noop, false);
    assert.deepEqual(record(record(result).preview).lockout, {
      available: true,
      level: "none",
      findings: ["policy state 'disabled' does not enforce access"],
    });
    assert.match(outputText(record(record(result).preview).concurrency), /no ETag|no If-Match|no concurrency/i);
    assert.ok(strings(record(result).help).some(hint => hint.includes("--execute") && hint.includes("--confirm") && hint.includes(policyId)));
    assert.equal(f.mutRequests.length, 0);
    assert.ok(!existsSync(f.journalPath), "dry-run journals nothing");
  } finally { teardown(state); }
});

test("policy diff redacts secrets while PATCH retains reviewed values", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const payload = {
      displayName: "AccountKey=private-name",
      state: "disabled",
      conditions: { applications: { includeApplications: ["AccountKey=private-app", "ordinary-app"] } },
      grantControls: { builtInControls: ["mfa"], customAuthenticationFactors: ["SharedAccessKey=private-factor"] },
      sessionControls: { applicationEnforcedRestrictions: { isEnabled: true, token: "private-token" } },
    };
    const fields = [
      "--display-name", payload.displayName,
      "--state", payload.state,
      "--conditions", JSON.stringify(payload.conditions),
      "--grant-controls", JSON.stringify(payload.grantControls),
      "--session-controls", JSON.stringify(payload.sessionControls),
    ];
    const f = fixture({ reads: [basePolicy({ displayName: "AccountKey=old-private-name" })] });
    const result = await executeArgv(updateArgs(fields), f.overrides);
    assert.deepEqual(records(record(record(result).preview).changes).map(change => change.proposed), [
      "***redacted***",
      "disabled",
      { applications: { includeApplications: ["***redacted***", "ordinary-app"] } },
      { builtInControls: ["mfa"], customAuthenticationFactors: ["***redacted***"] },
      { applicationEnforcedRestrictions: { isEnabled: true, token: "***redacted***" } },
    ]);
    assert.equal(records(record(record(result).preview).changes)[0]!.current, "***redacted***");
    assert.equal(record(result).secretsHidden, undefined, "a preview never carries the notice");
    assert.equal(record(record(result).preview).noop, false);
    assert.equal(f.mutRequests.length, 0);
    await executeArgv(updateArgs([...fields, "--execute", "--confirm", policyId]), f.overrides);
    assert.equal(f.mutRequests.length, 1);
    assert.deepEqual(JSON.parse(outputText(f.mutRequests[0]!.body)), payload);
  } finally { teardown(state); }
});

for (const [field, flag, current, proposed, raw] of [
  ["displayName", "display-name", "AccountKey=old-private-name", "***redacted***", "***redacted***"],
  ["conditions", "conditions", { applications: { includeApplications: ["AccountKey=old-private-app"] } },
    { applications: { includeApplications: ["***redacted***"] } }, '{"applications":{"includeApplications":["***redacted***"]}}'],
  ["grantControls", "grant-controls", { termsOfUse: ["SharedAccessKey=old-private-term"] },
    { termsOfUse: ["***redacted***"] }, '{"termsOfUse":["***redacted***"]}'],
  ["sessionControls", "session-controls", { cloudAppSecurity: { sessionControlType: "AccountKey=old-private-control" } },
    { cloudAppSecurity: { sessionControlType: "***redacted***" } }, '{"cloudAppSecurity":{"sessionControlType":"***redacted***"}}'],
] as const) {
  test(`redacted current ${field} cannot prove a preview no-op`, async () => {
    const state = setupProfiles();
    try {
      enableWrites(state.dir);
      const f = fixture({ reads: [basePolicy({ state: "disabled", [field]: current })] });
      const result = await executeArgv(updateArgs([`--${flag}`, raw]), f.overrides);
      assert.equal(record(record(result).preview).noop, false);
      assert.equal(f.mutRequests.length, 0);
    } finally { teardown(state); }
  });
  for (const readIndex of [0, 1, 2] as const) test(`redacted current ${field} at read ${readIndex} cannot prove a no-op`, async () => {
    const state = setupProfiles();
    try {
      enableWrites(state.dir);
      const ordinary = basePolicy({ state: "disabled" });
      const hidden = basePolicy({ state: "disabled", [field]: current });
      const reads = [ordinary, ordinary, ordinary];
      reads[readIndex] = hidden;
      const f = fixture({ reads });
      const result = await executeArgv(updateArgs([`--${flag}`, raw,
        "--execute", "--confirm", policyId]), f.overrides);
      assert.deepEqual(record(result).policy, { id: policyId });
      assert.equal(f.mutRequests.length, 1);
      assert.deepEqual(JSON.parse(outputText(f.mutRequests[0]!.body)), { [field]: proposed });
      assert.equal(journal(f.journalPath)[1]!.outcome, "SUCCESS");
    } finally { teardown(state); }
  });
}

test("disable sends the exact PATCH target and body with the documented scopes", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    const result = await executeArgv(updateArgs(["--state", "disabled", "--execute", "--confirm", policyId]), f.overrides);
    assert.deepEqual(record(result).policy, { id: policyId });
    assert.equal(typeof record(result).auditId, "string");
    assert.equal(f.mutRequests.length, 1);
    const [sent] = f.mutRequests;
    assert.equal(sent!.method, "PATCH");
    assert.equal(sent!.url, MUTATION_URL);
    assert.equal(sent!.body, JSON.stringify({ state: "disabled" }));
    assert.equal(sent!.headers["Content-Type"], "application/json");
    assert.match(outputText(sent!.headers.Authorization), /^Bearer opaque-fixture-delegated-token$/);
    assert.equal(typeof sent!.headers["client-request-id"], "string");
    assert.ok(f.credCalls.some(([, , scopes]) => JSON.stringify(scopes) === JSON.stringify(WRITE_SCOPES)));
    assert.ok(f.credCalls.some(([, , scopes]) => JSON.stringify(scopes) === JSON.stringify(READ_SCOPES)));
    assert.equal(f.readRequests.length, 3);
    const records = journal(f.journalPath);
    assert.equal(records.length, 2);
    assert.equal(records[0]!.kind, "intent");
    assert.equal(records[0]!.operation, "entra.conditional-access.policy.update");
    assert.equal(records[0]!.method, "PATCH");
    assert.equal(records[0]!.target, policyId);
    assert.equal(records[0]!.effect, "disruptive");
    assert.equal(records[1]!.kind, "outcome");
    assert.equal(records[1]!.outcome, "SUCCESS");
    assert.equal(records[1]!.httpStatus, 204);
    assert.equal(records[1]!.intentKey, records[0]!.intentKey);
    const file = readFileSync(f.journalPath, "utf8");
    assert.ok(!file.includes("opaque-fixture"), "journal carries no credentials");
    assert.ok(!file.includes("disabled"), "journal carries no payload");
  } finally { teardown(state); }
});

test("the PATCH body carries only reviewed fields", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    const result = await executeArgv(updateArgs([
      "--display-name", "Renamed policy",
      "--state", "disabled",
      "--execute", "--confirm", policyId,
    ]), f.overrides);
    assert.deepEqual(record(result).policy, { id: policyId });
    assert.equal(f.mutRequests.length, 1);
    assert.equal(f.mutRequests[0]!.body, JSON.stringify({ displayName: "Renamed policy", state: "disabled" }));
    assert.deepEqual(Object.keys(JSON.parse(f.mutRequests[0]!.body)).sort(),
      ["displayName", "state"].sort());
  } finally { teardown(state); }
});

test("already-desired values are a no-op without sending", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    const result = await executeArgv(updateArgs([
      "--display-name", "Baseline CA policy",
      "--state", "enabled",
      "--execute", "--confirm", policyId,
    ]), f.overrides);
    assert.deepEqual(result, { noop: true, policy: { id: policyId } });
    assert.equal(f.mutRequests.length, 0);
  } finally { teardown(state); }
});

test("an unreviewed field flag is refused before credentials", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    await assert.rejects(
      executeArgv(updateArgs(["--created-date-time", "2026-01-01T00:00:00Z"]), f.overrides),
      { code: "VALIDATION_ERROR" },
    );
    assert.equal(f.readRequests.length, 0);
    assert.equal(f.mutRequests.length, 0);
    assert.equal(f.credCalls.length, 0);
  } finally { teardown(state); }
});

test("an update without any reviewed field is a usage error", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    await assert.rejects(executeArgv(updateArgs(), f.overrides), { code: "VALIDATION_ERROR" });
    assert.equal(f.readRequests.length, 0);
    assert.equal(f.mutRequests.length, 0);
    assert.equal(f.credCalls.length, 0);
  } finally { teardown(state); }
});

for (const value of ["ENABLED", "on", ""] as const) test(`state ${JSON.stringify(value)} is a usage error`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    await assert.rejects(executeArgv(updateArgs(["--state", value]), f.overrides), { code: "VALIDATION_ERROR" });
    assert.equal(f.credCalls.length, 0);
    assert.equal(f.mutRequests.length, 0);
  } finally { teardown(state); }
});

for (const value of ["not-json", "[1,2]", "null", "42"] as const) test(`conditions ${JSON.stringify(value)} must be a JSON object`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    await assert.rejects(executeArgv(updateArgs(["--conditions", value]), f.overrides), { code: "VALIDATION_ERROR" });
    assert.equal(f.credCalls.length, 0);
    assert.equal(f.mutRequests.length, 0);
  } finally { teardown(state); }
});

for (const [name, scope] of [
  ["legacy clients", { clientAppTypes: ["exchangeActiveSync", "other"] }],
  ["browser only", { clientAppTypes: ["browser"] }],
  ["modern clients only", { clientAppTypes: ["mobileAppsAndDesktopClients"] }],
  ["specific application", { applications: { includeApplications: ["33333333-3333-4333-8333-333333333333"], excludeApplications: [] } }],
  ["excluded admin portals", { applications: { includeApplications: ["All"], excludeApplications: ["MicrosoftAdminPortals"] } }],
  ["specific locations", { locations: { includeLocations: ["fixture-location"], excludeLocations: [] } }],
  ["excluded locations", { locations: { includeLocations: ["All"], excludeLocations: ["fixture-location"] } }],
  ["specific platforms", { platforms: { includePlatforms: ["windows"], excludePlatforms: [] } }],
  ["excluded platforms", { platforms: { includePlatforms: ["all"], excludePlatforms: ["windows"] } }],
  ["risk condition", { signInRiskLevels: ["high"] }],
  ["user risk condition", { userRiskLevels: ["low", "medium"] }],
] as const) test(`scoped lockout warning for ${name} permits acknowledged execution`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const policy = allUsersPolicy({
      state: "disabled",
      conditions: { ...allUsersPolicy().conditions, ...scope },
      grantControls: { builtInControls: ["block"] },
    });
    const f = fixture({ reads: [policy] });
    const preview = await executeArgv(updateArgs(["--state", "enabled"]), f.overrides);
    assert.equal(record(record(record(preview).preview).lockout).level, "elevated");
    assert.match(strings(record(record(record(preview).preview).lockout).findings).join("\n"), /scoped warning/);
    await assert.rejects(
      executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId]), f.overrides),
      { code: "RISK_ACK_REQUIRED" },
    );
    assert.equal(f.mutRequests.length, 0);
    await executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId, ...ack(preview)]), f.overrides);
    assert.equal(f.mutRequests.length, 1);
    assert.deepEqual(JSON.parse(outputText(f.mutRequests[0]!.body)), { state: "enabled" });
  } finally { teardown(state); }
});

for (const [name, scope] of [
  ["all clients and apps", { clientAppTypes: ["all"], applications: { includeApplications: ["All"], excludeApplications: [] } }],
  ["browser and modern clients", { clientAppTypes: ["browser", "mobileAppsAndDesktopClients"] }],
  ["admin portals", { applications: { includeApplications: ["MicrosoftAdminPortals"], excludeApplications: [] } }],
  ["include-mode application filter", { applications: { includeApplications: ["All"], excludeApplications: [], applicationFilter: { mode: "include", rule: 'app.displayName -eq "Scoped"' } } }],
  ["exclude-mode filter matching unrelated application", { applications: { includeApplications: ["All"], excludeApplications: [], applicationFilter: { mode: "exclude", rule: 'app.displayName -eq "Unrelated"' } } }],
  ["unknown application filter", { applications: { includeApplications: ["All"], excludeApplications: [], applicationFilter: { futureRule: true } } }],
  ["unverified user exclusion", { users: { includeUsers: ["All"], excludeUsers: ["non-admin"], excludeGroups: [] } }],
  ["unverified group exclusion", { users: { includeUsers: ["All"], excludeUsers: [], excludeGroups: ["non-admin-group"] } }],
  ["unverified role exclusion", { users: { includeUsers: ["All"], excludeUsers: [], excludeGroups: [], excludeRoles: ["non-admin-role"] } }],
  ["condition type annotation", { "@odata.type": "#microsoft.graph.conditionalAccessConditionSet" }],
  ["protocol annotations", { "@odata.context": "fixture-context", "@odata.etag": "fixture-etag" }],
  ["unknown property", { futureCondition: { enabled: true, values: ["legacy"] } }],
  ["null optional conditions", { platforms: null, locations: null, signInRiskLevels: null, userRiskLevels: null, futureCondition: null }],
  ["empty risk conditions", { signInRiskLevels: [], userRiskLevels: [] }],
  ["unknown risk values", { signInRiskLevels: ["futureRisk"], userRiskLevels: ["high", "futureRisk"] }],
  ["risk conditions including no risk", { signInRiskLevels: ["none", "low", "medium", "high"], userRiskLevels: ["none"] }],
  ["all apps with unrelated exclusion", { applications: { includeApplications: ["All"], excludeApplications: ["33333333-3333-4333-8333-333333333333"] } }],
  ["admin portals with unrelated exclusion", { applications: { includeApplications: ["MicrosoftAdminPortals"], excludeApplications: ["33333333-3333-4333-8333-333333333333"] } }],
  ["all platforms", { platforms: { includePlatforms: ["all"], excludePlatforms: [] } }],
  ["all locations", { locations: { includeLocations: ["All"], excludeLocations: [] } }],
  ["all platforms and locations with unrelated app exclusion", {
    platforms: { includePlatforms: ["all"], excludePlatforms: [] },
    locations: { includeLocations: ["All"], excludeLocations: [] },
    applications: { includeApplications: ["All"], excludeApplications: ["33333333-3333-4333-8333-333333333333"] },
  }],
] as const) test(`critical lockout for ${name} warns, needs acknowledgement, then goes to Graph`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const policy = allUsersPolicy({
      state: "disabled",
      conditions: { ...allUsersPolicy().conditions, ...scope },
      grantControls: { builtInControls: ["block"] },
    });
    const f = fixture({ reads: [policy] });
    const preview = await executeArgv(updateArgs(["--state", "enabled"]), f.overrides);
    assert.equal(record(record(record(preview).preview).lockout).level, "critical");
    assert.ok(strings(record(preview).warnings).some(line => /critical lockout risk/.test(line)));
    await assert.rejects(
      executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId]), f.overrides),
      { code: "RISK_ACK_REQUIRED" },
    );
    assert.equal(f.mutRequests.length, 0);
    assert.ok(!existsSync(f.journalPath));
    const sent = fixture({ reads: [policy] });
    await executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId, ...ack(preview)]), sent.overrides);
    assert.equal(sent.mutRequests.length, 1);
  } finally { teardown(state); }
});

for (const [name, scope] of [
  ["missing clients", { clientAppTypes: undefined }],
  ["malformed clients", { clientAppTypes: "all" }],
  ["missing applications", { applications: undefined }],
  ["malformed applications", { applications: [] }],
  ["missing application inclusions", { applications: { excludeApplications: [] } }],
  ["missing application exclusions", { applications: { includeApplications: ["All"] } }],
  ["malformed platforms", { platforms: [] }],
  ["missing platform inclusions", { platforms: { excludePlatforms: [] } }],
  ["missing platform exclusions", { platforms: { includePlatforms: ["all"] } }],
  ["malformed locations", { locations: "All" }],
  ["missing location inclusions", { locations: { excludeLocations: [] } }],
  ["missing location exclusions", { locations: { includeLocations: ["All"] } }],
] as const) test(`unavailable lockout analysis for ${name} disables enforcement`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const policy = allUsersPolicy({
      state: "disabled",
      conditions: { ...allUsersPolicy().conditions, ...scope },
      grantControls: { builtInControls: ["block"] },
    });
    const f = fixture({ reads: [policy] });
    const preview = await executeArgv(updateArgs(["--state", "enabled"]), f.overrides);
    assert.equal(record(record(record(preview).preview).lockout).available, false);
    await assert.rejects(
      executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId, "--acknowledge-risk", "0000000000000000"]), f.overrides),
      { code: "OPERATION_BLOCKED", message: /stays disabled without lockout analysis/ },
    );
    assert.equal(f.mutRequests.length, 0);
  } finally { teardown(state); }
});

for (const readIndex of [1, 2] as const) test(`fresh read ${readIndex} refuses a rise to critical lockout acknowledged at elevated`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const full = allUsersPolicy({
      state: "disabled",
      grantControls: { builtInControls: ["block"] },
      conditions: {
        ...allUsersPolicy().conditions,
        "@odata.type": "#microsoft.graph.conditionalAccessConditionSet",
        futureCondition: { enabled: true },
        platforms: { includePlatforms: ["all"], excludePlatforms: [] },
        locations: { includeLocations: ["All"], excludeLocations: [] },
        applications: { includeApplications: ["All"], excludeApplications: ["33333333-3333-4333-8333-333333333333"], applicationFilter: { mode: "exclude", rule: 'app.displayName -eq "Unrelated"' } },
      },
    });
    const scoped = { ...full, conditions: { ...full.conditions, clientAppTypes: ["exchangeActiveSync", "other"] } };
    const preview = await executeArgv(updateArgs(["--state", "enabled"]), fixture({ reads: [scoped] }).overrides);
    const reads = [scoped, scoped, scoped];
    reads[readIndex] = full;
    const f = fixture({ reads });
    await assert.rejects(
      executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId, ...ack(preview)]), f.overrides),
      { code: "RISK_ACK_MISMATCH", message: /The change was not sent/ },
    );
    assert.equal(f.mutRequests.length, 0);
  } finally { teardown(state); }
});

test("critical lockout: enabling block for all users without exclusions needs acknowledgement and Graph's refusal is passed on", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const blocking = allUsersPolicy({ grantControls: { operator: "OR", builtInControls: ["block"] } });
    const preview = await executeArgv(
      updateArgs(["--grant-controls", JSON.stringify({ operator: "OR", builtInControls: ["block", "mfa"] })]),
      fixture({ reads: [blocking] }).overrides,
    );
    assert.deepEqual(record(record(preview).preview).lockout, {
      available: true,
      level: "critical",
      findings: ["critical lockout risk: enabled all-users block policy covers browser and modern clients on all cloud apps or admin portals, and no verified exclusion protects admins and break-glass access, so this update can lock every account out of the tenant"],
    });
    assert.equal(record(record(preview).preview).noop, false);
    const grant = ["--grant-controls", JSON.stringify({ operator: "OR", builtInControls: ["block", "mfa"] })];
    const f = fixture({ reads: [blocking] });
    const error = await executeArgv(updateArgs([...grant, "--execute", "--confirm", policyId]), f.overrides)
      .then(() => assert.fail("lockout must need acknowledgement"), caught => caught);
    assert.equal(error.code, "RISK_ACK_REQUIRED");
    assert.match(error.message, /critical lockout risk/i);
    assert.equal(f.mutRequests.length, 0);
    assert.ok(!existsSync(f.journalPath), "an unacknowledged execute reserves no intent");
    const denied = fixture({ reads: [blocking], mutation: [{ status: 403, body: JSON.stringify({ error: { code: "AccessDenied", message: "denied" } }) }] });
    const graphError = await executeArgv(updateArgs([...grant, "--execute", "--confirm", policyId, ...ack(preview)]), denied.overrides)
      .then(() => assert.fail("Graph 403 must surface"), caught => caught);
    assert.equal(graphError.code, "GRAPH_ERROR");
    assert.match(graphError.message, /403/);
    assert.equal(denied.mutRequests.length, 1);
  } finally { teardown(state); }
});

test("lockout acknowledgement: all-users coverage without exclusions needs explicit acknowledgement", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const broad = allUsersPolicy({ state: "enabledForReportingButNotEnforced" });
    const preview = await executeArgv(
      updateArgs(["--state", "enabled"]),
      fixture({ reads: [broad] }).overrides,
    );
    assert.equal(record(record(record(preview).preview).lockout).level, "elevated");
    assert.ok(strings(record(preview).help).some(hint => hint.includes(`--acknowledge-risk ${String(record(preview).riskAcknowledgement)}`)));
    const refused = fixture({ reads: [broad] });
    const error = await executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId]), refused.overrides)
      .then(() => assert.fail("unacknowledged risk must refuse"), caught => caught);
    assert.equal(error.code, "RISK_ACK_REQUIRED");
    assert.equal(refused.mutRequests.length, 0);
    const f = fixture({ reads: [broad, broad, broad, broad] });
    const result = await executeArgv(updateArgs([
      "--state", "enabled", "--execute", "--confirm", policyId, ...ack(preview),
    ]), f.overrides);
    assert.deepEqual(record(result).policy, { id: policyId });
    assert.equal(f.mutRequests.length, 1);
    assert.equal(f.mutRequests[0]!.body, JSON.stringify({ state: "enabled" }));
    assert.equal(journal(f.journalPath)[1]!.outcome, "SUCCESS");
  } finally { teardown(state); }
});

for (const targeting of [
  { includeUsers: ["admin"] },
  { includeUsers: [], includeGroups: ["admins"] },
  { includeUsers: [], includeRoles: ["admin-role"] },
]) test(`unverified targeting ${JSON.stringify(targeting)} requires acknowledgement`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const policy = basePolicy({
      state: "disabled",
      conditions: { ...basePolicy().conditions, users: { excludeUsers: [], excludeGroups: [], ...targeting } },
      grantControls: { builtInControls: ["block"] },
    });
    const f = fixture({ reads: [policy] });
    const preview = await executeArgv(updateArgs(["--state", "enabled"]), f.overrides);
    assert.equal(record(record(record(preview).preview).lockout).level, "elevated");
    await assert.rejects(
      executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId]), f.overrides),
      { code: "RISK_ACK_REQUIRED" },
    );
    assert.equal(f.mutRequests.length, 0);
    const result = await executeArgv(updateArgs([
      "--state", "enabled", "--execute", "--confirm", policyId, ...ack(preview),
    ]), f.overrides);
    assert.deepEqual(record(result).policy, { id: policyId });
    assert.equal(f.mutRequests.length, 1);
  } finally { teardown(state); }
});

for (const missing of ["excludeUsers", "excludeGroups"] as const) test(`omitted ${missing} disables conditions updates`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const conditions = { users: { includeUsers: ["All"], excludeUsers: [], excludeGroups: [] } };
    delete conditions.users[missing];
    const f = fixture();
    const fields = ["--conditions", JSON.stringify(conditions)];
    const preview = await executeArgv(updateArgs(fields), f.overrides);
    assert.equal(record(record(record(preview).preview).lockout).available, false);
    await assert.rejects(
      executeArgv(updateArgs([...fields, "--execute", "--confirm", policyId, "--acknowledge-risk", "0000000000000000"]), f.overrides),
      { code: "OPERATION_BLOCKED", message: /stays disabled without lockout analysis/ },
    );
    assert.equal(f.mutRequests.length, 0);
    assert.ok(!existsSync(f.journalPath));
  } finally { teardown(state); }
});

for (const field of ["includeUsers", "includeGroups", "includeRoles", "excludeUsers", "excludeGroups", "excludeRoles"] as const) test(`unreadable ${field} disables enforcement`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const policy = basePolicy({
      conditions: { users: { includeUsers: ["admin"], excludeUsers: [], excludeGroups: [], [field]: null } },
    });
    const f = fixture({ reads: [policy] });
    await assert.rejects(
      executeArgv(updateArgs(["--session-controls", "{}", "--execute", "--confirm", policyId, "--acknowledge-risk", "0000000000000000"]), f.overrides),
      { code: "OPERATION_BLOCKED" },
    );
    assert.equal(f.mutRequests.length, 0);
  } finally { teardown(state); }
});

for (const readIndex of [1, 2] as const) test(`fresh read ${readIndex} rechecks protected-account coverage`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const safe = basePolicy({ state: "disabled" });
    const reads = [safe, safe, safe];
    reads[readIndex] = basePolicy();
    const f = fixture({ reads });
    await assert.rejects(
      executeArgv(updateArgs(["--session-controls", "{}", "--execute", "--confirm", policyId]), f.overrides),
      { code: "RISK_ACK_REQUIRED" },
    );
    assert.equal(f.mutRequests.length, 0);
  } finally { teardown(state); }
});

test("disabled operation: unreadable conditions keep enforcement changes disabled", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const blind = basePolicy({ state: "disabled", conditions: null });
    const preview = await executeArgv(
      updateArgs(["--state", "enabled"]),
      fixture({ reads: [blind] }).overrides,
    );
    assert.deepEqual(record(record(preview).preview).lockout, {
      available: false,
      reason: "policy conditions are unreadable, so lockout risk cannot be assessed",
    });
    const f = fixture({ reads: [blind] });
    const error = await executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId]), f.overrides)
      .then(() => assert.fail("blind update must stay disabled"), caught => caught);
    assert.equal(error.code, "OPERATION_BLOCKED");
    assert.match(error.message, /stays disabled without lockout analysis/i);
    assert.equal(f.mutRequests.length, 0);
    assert.ok(!existsSync(f.journalPath), "a disabled operation reserves no intent");
  } finally { teardown(state); }
});

test("display-name-only changes need no lockout analysis", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const blind = basePolicy({ conditions: null });
    const f = fixture({ reads: [blind] });
    const result = await executeArgv(updateArgs([
      "--display-name", "Renamed policy", "--execute", "--confirm", policyId,
    ]), f.overrides);
    assert.deepEqual(record(result).policy, { id: policyId });
    assert.equal(f.mutRequests.length, 1);
    assert.equal(f.mutRequests[0]!.body, JSON.stringify({ displayName: "Renamed policy" }));
  } finally { teardown(state); }
});

for (const extra of [["--execute"], ["--execute", "--confirm", "someone-else"]]) test(`confirm ${JSON.stringify(extra)} is refused before reads`, async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    const error = await executeArgv(updateArgs(["--state", "disabled", ...extra]), f.overrides)
      .then(() => assert.fail("confirmation must be required"), caught => caught);
    assert.ok(["CONFIRM_REQUIRED", "CONFIRM_MISMATCH"].includes(error.code));
    assert.equal(f.readRequests.length, 0);
    assert.equal(f.mutRequests.length, 0);
    assert.equal(f.credCalls.length, 0);
  } finally { teardown(state); }
});

test("a profile with allowWrites false is refused with zero sends and zero reads", async () => {
  const state = setupProfiles();
  try {
    const path = join(state.dir, "config.json");
    const config = JSON.parse(readFileSync(path, "utf8"));
    config.profiles.soc.writes = { allowWrites: false };
    writeFileSync(path, JSON.stringify(config));
    const f = fixture();
    await assert.rejects(
      executeArgv(updateArgs(["--state", "disabled", "--execute", "--confirm", policyId]), f.overrides),
      { code: "WRITES_DISABLED" },
    );
    assert.equal(f.mutRequests.length, 0);
    assert.equal(f.readRequests.length, 0);
    assert.equal(f.credCalls.length, 0);
  } finally { teardown(state); }
});

test("forced read-only overrides the hand-enabled profile", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    await withEnv("MG_AXI_READ_ONLY", "1", async () => {
      await assert.rejects(
        executeArgv(updateArgs(["--state", "disabled", "--execute", "--confirm", policyId]), f.overrides),
        { code: "WRITES_DISABLED" },
      );
    });
    assert.equal(f.mutRequests.length, 0);
    assert.equal(f.readRequests.length, 0);
    assert.equal(f.credCalls.length, 0);
  } finally { teardown(state); }
});

test("transport failure records an unknown outcome", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture({ mutation: [new Error("socket timeout")] });
    const error = await executeArgv(updateArgs(["--state", "disabled", "--execute", "--confirm", policyId]), f.overrides)
      .then(() => assert.fail("timeout must throw"), caught => caught);
    assert.equal(error.code, "OUTCOME_UNKNOWN");
    assert.match(error.suggestions.join("\n"), /Never replay this intent/);
    assert.equal(f.mutRequests.length, 1);
    assert.equal(journal(f.journalPath)[1]!.outcome, "OUTCOME_UNKNOWN");
  } finally { teardown(state); }
});

test("denial surfaces the permission pair and administrator roles", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture({ mutation: [{ status: 403, body: { error: { code: "Authorization_RequestDenied", message: "denied" } } }] });
    const error = await executeArgv(updateArgs(["--state", "disabled", "--execute", "--confirm", policyId]), f.overrides)
      .then(() => assert.fail("denial must throw"), caught => caught);
    assert.equal(error.code, "GRAPH_ERROR");
    const guidance = error.suggestions.join("\n");
    assert.match(guidance, /Policy\.ReadWrite\.ConditionalAccess/);
    assert.match(guidance, /Conditional Access Administrator/);
    assert.match(guidance, /never replay/i);
    assert.equal(journal(f.journalPath)[1]!.outcome, "FAILED");
  } finally { teardown(state); }
});

test("a read without a Graph object ID blocks the update", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    f.overrides.transport = async () => json(200, { displayName: "Baseline CA policy" });
    await assert.rejects(
      executeArgv(updateArgs(["--state", "disabled", "--execute", "--confirm", policyId]), f.overrides),
      { code: "GRAPH_ERROR" },
    );
    assert.equal(f.mutRequests.length, 0);
    assert.ok(!existsSync(f.journalPath));
  } finally { teardown(state); }
});

test("failed fresh read journals NOT_SENT and sends nothing", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture({ reads: [basePolicy(), basePolicy(), { status: 500 }] });
    await assert.rejects(
      executeArgv(updateArgs(["--state", "disabled", "--execute", "--confirm", policyId]), f.overrides),
    );
    assert.equal(f.mutRequests.length, 0);
    const records = journal(f.journalPath);
    assert.equal(records.length, 2);
    assert.equal(records[0]!.kind, "intent");
    assert.equal(records[1]!.outcome, "NOT_SENT");
  } finally { teardown(state); }
});

test("beta api-version is refused before credentials", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const f = fixture();
    await assert.rejects(
      executeArgv(["entra", "conditional-access", "policy", "update", "--id", policyId, "--state", "disabled",
        "--profile", "soc", "--api-version", "beta"], f.overrides),
      { code: "VALIDATION_ERROR" },
    );
    assert.equal(f.credCalls.length, 0);
    assert.equal(f.mutRequests.length, 0);
    assert.equal(f.readRequests.length, 0);
  } finally { teardown(state); }
});

test("application mode uses the .default audience and succeeds", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir, "batch");
    const f = fixture();
    const result = await executeArgv(
      ["entra", "conditional-access", "policy", "update", "--id", policyId, "--state", "disabled",
        "--profile", "batch", "--execute", "--confirm", policyId],
      f.overrides,
    );
    assert.deepEqual(record(result).policy, { id: policyId });
    assert.equal(f.mutRequests.length, 1);
    assert.ok(f.credCalls.length > 0);
    for (const [mode, , scopes] of f.credCalls) {
      if (mode === "application") assert.equal(scopes, undefined, "application credentials use the .default audience, never delegated scopes");
    }
  } finally { teardown(state); }
});

const otherTenant = "33333333-3333-4333-8333-333333333333";
for (const [name, other, otherTenantId] of [["tenant", "soc-other-tenant", otherTenant], ["profile", "soc-second", tenant]] as const) {
  test(`a digest from a preview on another ${name} is refused and nothing is sent`, async () => {
    const state = setupProfiles();
    try {
      new Profiles().create(other, otherTenantId, client, "commercial", false);
      enableWrites(state.dir);
      enableWrites(state.dir, other);
      const policy = allUsersPolicy({ state: "enabledForReportingButNotEnforced" });
      const preview = await executeArgv(updateArgs(["--state", "enabled"]), fixture({ reads: [policy] }).overrides);
      const f = fixture({ reads: [policy] });
      const args = ["entra", "conditional-access", "policy", "update", "--id", policyId, "--profile", other, "--state", "enabled", "--execute", "--confirm", policyId, ...ack(preview)];
      await assert.rejects(executeArgv(args, f.overrides), { code: "RISK_ACK_MISMATCH", message: /The change was not sent/ });
      assert.equal(f.mutRequests.length, 0);
    } finally { teardown(state); }
  });
}

for (const [name, change] of [
  ["the break-glass user is removed from excludeUsers", (policy: ReturnType<typeof allUsersPolicy>) => ({ ...policy, conditions: { ...policy.conditions, users: { ...policy.conditions.users, excludeUsers: [] } } })],
  ["mfa changes to block", (policy: ReturnType<typeof allUsersPolicy>) => ({ ...policy, grantControls: { operator: "OR", builtInControls: ["block"] } })],
] as const) {
  for (const readIndex of [0, 1, 2] as const) test(`execute read ${readIndex} refuses the acknowledged digest when ${name}`, async () => {
    const state = setupProfiles();
    try {
      enableWrites(state.dir);
      const scoped = allUsersPolicy({
        state: "disabled",
        conditions: { ...allUsersPolicy().conditions, clientAppTypes: ["exchangeActiveSync", "other"],
          users: { includeUsers: ["All"], excludeUsers: ["99999999-9999-4999-8999-999999999999"], excludeGroups: [] } },
      });
      const preview = await executeArgv(updateArgs(["--state", "enabled"]), fixture({ reads: [scoped] }).overrides);
      const reads: unknown[] = [scoped, scoped, scoped];
      reads[readIndex] = change(scoped);
      const changed = await executeArgv(updateArgs(["--state", "enabled"]), fixture({ reads: [change(scoped)] }).overrides);
      assert.deepEqual(record(record(changed).preview).lockout, record(record(preview).preview).lockout, "the lockout level and findings alone do not change");
      const f = fixture({ reads });
      await assert.rejects(executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId, ...ack(preview)]), f.overrides),
        { code: "RISK_ACK_MISMATCH", message: /The change was not sent/ });
      assert.equal(f.mutRequests.length, 0);
    } finally { teardown(state); }
  });
}

test("an unchanged policy that Graph returns in another order or with other annotations keeps the digest", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    const base = allUsersPolicy();
    const [one, two] = ["99999999-9999-4999-8999-999999999991", "99999999-9999-4999-8999-999999999992"];
    const policy = (excludeUsers: string[], builtInControls: string[], context: string) => allUsersPolicy({
      state: "disabled",
      conditions: { ...base.conditions, users: { includeUsers: ["All"], excludeUsers, excludeGroups: [] } },
      grantControls: { "authenticationStrength@odata.context": context, operator: "OR", builtInControls },
    });
    const preview = await executeArgv(updateArgs(["--state", "enabled"]), fixture({ reads: [policy([one!, two!], ["mfa", "compliantDevice"], "a")] }).overrides);
    const f = fixture({ reads: [policy([two!, one!], ["compliantDevice", "mfa"], "b")] });
    await executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId, ...ack(preview)]), f.overrides);
    assert.equal(f.mutRequests.length, 1);
  } finally { teardown(state); }
});

test("a malformed --acknowledge-risk digest is refused before any read", async () => {
  const state = setupProfiles();
  try {
    enableWrites(state.dir);
    for (const digest of ["ABCDEF0123456789", "abc", "0123456789abcdef0", "0123456789abcdeg", "0123456789abcdef,"]) {
      const f = fixture();
      await assert.rejects(executeArgv(updateArgs(["--state", "enabled", "--execute", "--confirm", policyId, "--acknowledge-risk", digest]), f.overrides),
        { code: "VALIDATION_ERROR", message: /16 lower-case hexadecimal/ });
      assert.equal(f.readRequests.length, 0);
    }
  } finally { teardown(state); }
});

test("generated records name the policy update", async () => {
  assert.ok(skillCommandTable().includes("`mg-axi entra conditional-access policy update` | native | write |"));
  const coverage = capabilityDocument();
  assert.ok(coverage.includes("## Named writes"));
  assert.ok(coverage.includes("`mg-axi entra conditional-access policy update` | `PATCH:/identity/conditionalAccess/policies/{conditionalAccessPolicy-id}` | WRITE-04 |"));
});
