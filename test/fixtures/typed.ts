import assert from "node:assert/strict";
import type { Credential, CredentialProvider } from "../../dist/auth.js";
import type { DispatchOverrides } from "../../dist/cli.js";
import type { AnyProfile } from "../../dist/profiles.js";
import type { GraphTransport, TransportRequest, TransportResponse } from "../../dist/graph-session.js";
import { finishRedaction } from "../../dist/redact.js";

export type OutputRecord = Record<string, unknown>;
export type CredentialStub = {
  credential(profile: AnyProfile, scopes?: string[]): Promise<Pick<Credential, "token"> & Partial<Credential>>;
};
export type CredentialArgs = Parameters<CredentialStub["credential"]>;
export type TransportFixture = { requests: TransportRequest[]; send: GraphTransport };
type FixtureResponse = Pick<TransportResponse, "status"> & Partial<Omit<TransportResponse, "status">>;
export type ResponseHandler = (request: TransportRequest) => FixtureResponse | Promise<FixtureResponse>;
export type RawResponseHandler = FixtureResponse | ((request: TransportRequest, count: number) => FixtureResponse | Promise<FixtureResponse>);
export type ProfileConfig = { profiles: Record<string, {
  enabledPacks: readonly string[];
  writes: { allowWrites: boolean; operations: readonly string[] };
}> };

// These fixtures exercise command/session behavior with opaque credentials,
// bypassing the auth service's cache and provider validation as before.
export function authFakes(fake: CredentialStub): Required<Pick<DispatchOverrides, "delegated" | "application">> {
  return {
    delegated: fake as NonNullable<DispatchOverrides["delegated"]>,
    application: fake as NonNullable<DispatchOverrides["application"]>,
  };
}

// Login/refresh fixtures never call logout; preserve their original surface.
export function delegatedProvider(fake: Omit<CredentialProvider, "logout">): CredentialProvider {
  return fake as CredentialProvider;
}

export function record(value: unknown): OutputRecord {
  assert.ok(value !== null && typeof value === "object" && !Array.isArray(value));
  return value as OutputRecord;
}

export function records(value: unknown): OutputRecord[] {
  assert.ok(Array.isArray(value));
  return value.map(record);
}

export function text(value: unknown): string {
  assert.equal(typeof value, "string");
  return value as string;
}

export function strings(value: unknown): string[] {
  assert.ok(Array.isArray(value));
  return value.map(text);
}

/** What the cli prints: a direct call leaves hidden values as marks until the output is finished. */
export function finished<T>(value: T): T {
  return finishRedaction(value).value;
}
