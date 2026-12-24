import assert from "node:assert/strict";
import { test } from "node:test";
import { isHosted, validateApplicationProfile, validateDelegatedProfile, validateProfile } from "../dist/profiles.js";
import { record } from "./fixtures/typed.ts";

const tenant = "11111111-1111-4111-8111-111111111111";
const client = "22222222-2222-4222-8222-222222222222";
const delegated = { mode: "delegated", tenantId: tenant, clientId: client, cloud: "commercial", token: { stored: true } };
const application = { mode: "application", tenantId: tenant, clientId: client, cloud: "commercial", auth: "federated", token: { env: "MG_AXI_TOKEN" } };

test("absent settings allow every pack, area, beta, $batch and write outside Artium", () => {
  for (const profile of [validateDelegatedProfile(delegated), validateApplicationProfile(application)]) {
    assert.deepEqual(profile.enabledPacks, ["entra", "security", "mail"]);
    assert.deepEqual(profile.sensitiveAreas, ["files"]);
    assert.equal(profile.preview, true);
    assert.equal(profile.rawBatch, true);
    assert.deepEqual(profile.writes, { allowWrites: true });
    assert.equal(profile.showSecrets, false);
    assert.equal(profile.rawWrites, undefined);
    assert.equal(isHosted(profile), false);
  }
});

test("present settings keep restricting, including empty lists", () => {
  const settings = { enabledPacks: ["entra"], sensitiveAreas: [], preview: false, rawBatch: false, writes: { allowWrites: true, operations: [] } };
  for (const profile of [validateDelegatedProfile({ ...delegated, ...settings }), validateApplicationProfile({ ...application, ...settings })]) {
    assert.deepEqual(profile.enabledPacks, ["entra"]);
    assert.deepEqual(profile.sensitiveAreas, []);
    assert.equal(profile.preview, false);
    assert.equal(profile.rawBatch, false);
    assert.deepEqual(profile.writes, { allowWrites: true, operations: [] });
  }
});

test("a hosted profile without settings keeps the 0.1 defaults, also when validated again", () => {
  for (const first of [validateDelegatedProfile(delegated, undefined, true), validateApplicationProfile(application, undefined, true)]) {
    for (const profile of [first, validateProfile(first)]) {
      assert.equal(isHosted(profile), true);
      assert.deepEqual(profile.enabledPacks, ["entra"]);
      assert.deepEqual(profile.sensitiveAreas, []);
      assert.equal(profile.preview, false);
      assert.equal(profile.rawBatch, false);
      assert.deepEqual(profile.writes, { allowWrites: false, operations: [] });
      assert.equal(profile.showSecrets, false);
    }
  }
  assert.throws(() => validateApplicationProfile({ ...application, writes: { allowWrites: true } }, undefined, true), { code: "CONFIG_INVALID" });
});

test("showSecrets must be a boolean", () => {
  assert.equal(validateApplicationProfile({ ...application, showSecrets: true }).showSecrets, true);
  assert.throws(() => validateApplicationProfile({ ...application, showSecrets: "yes" }), { code: "CONFIG_INVALID" });
});

test("a host-injected profile carries sensitive areas and rawBatch", () => {
  const injected = { sensitiveAreas: ["files"], rawBatch: true };
  for (const profile of [validateDelegatedProfile({ ...delegated, ...injected }), validateApplicationProfile({ ...application, ...injected })]) {
    assert.deepEqual(profile.sensitiveAreas, ["files"]);
    assert.equal(profile.rawBatch, true);
    assert.throws(() => (profile.sensitiveAreas as string[]).push("x"), TypeError);
  }
});

for (const [name, policy] of Object.entries({
  "unknown sensitive area": { sensitiveAreas: ["calendar"] },
  "mail sensitive area": { sensitiveAreas: ["mail"] },
  "duplicate sensitive area": { sensitiveAreas: ["files", "files"] },
  "non-array sensitive areas": { sensitiveAreas: "files" },
  "non-boolean rawBatch": { rawBatch: "true" },
})) test(`profile validation rejects ${name}`, () => {
  for (const profile of [delegated, application]) {
    const validate = profile.mode === "delegated" ? validateDelegatedProfile : validateApplicationProfile;
    assert.throws(() => validate({ ...profile, ...policy }), error => record(error).code === "CONFIG_INVALID");
  }
});
