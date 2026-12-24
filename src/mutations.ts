import { closeSync, existsSync, fsyncSync, openSync, unlinkSync } from "node:fs";
import { createHash, randomUUID } from "node:crypto";
import { homedir } from "node:os";
import { dirname, join } from "node:path";
import { AxiError } from "axi-sdk-js";
import { ApplicationAuth } from "./app-auth.js";
import { DelegatedAuth } from "./auth.js";
import { cutBeforeMark, redactRegisteredText, vendorSecretMode } from "./redact.js";
import { assertSecretAllowed, callerSecrets, hideCallerValues, hideCallerWords, encodeGraphPathSegment, GRAPH_HOST, GraphSession, hideGraphText, hideGraphValue, redactGraphValue, redactJournalValue } from "./graph-session.js";
import { booleanEnv, isHosted, movedError, validateApplicationProfile, validateDelegatedProfile, type AnyProfile } from "./profiles.js";
import { statePath } from "./paths.js";
import { PrivateFiles } from "./private-file.js";
import { checkMailCredential, isMailRoute, MAIL_MESSAGE_SCOPE, refuseSharedMailScopes } from "./mail-authorization.js";
import { saveMailBytes, binaryFetchTransport, type BinaryTransport } from "./mail-download.js";

// Shared mutation coordinator for reviewed named mutation families.

// Forced read-only beats every profile, mirroring AZ_AXI_READ_ONLY.
export const READ_ONLY_ENV = "MG_AXI_READ_ONLY";
export const WRITE_LOG_ENV = "MG_AXI_WRITE_LOG";

export function readOnlyForced(env: NodeJS.ProcessEnv = process.env): boolean {
  return booleanEnv(READ_ONLY_ENV, env);
}

// Mutation intents and outcomes are journaled here: MG_AXI_WRITE_LOG when
// set, otherwise the machine-local state directory. A blank override falls back.
export function resolveWriteLogPath(env: NodeJS.ProcessEnv = process.env): string {
  const override = env[WRITE_LOG_ENV]?.trim();
  if (override) return override;
  const target = statePath("writes.log", env);
  const legacy = join(homedir(), ".mg-axi", "writes.log");
  if (!existsSync(target) && existsSync(legacy)) movedError("Write log", legacy, target, "The moved journal keeps its intent and outcome history");
  return target;
}

export type MutationMethod = "POST" | "PUT" | "PATCH" | "DELETE";
export type MutationEffect = "write" | "disruptive";

// Named handlers bind reviewed mutations to this shape; the operation must
// fall inside the profile's configured scope.
export type MutationDefinition = {
  operation: string;
  method: MutationMethod;
  /** Graph version the path is bound to; only v1.0 mutates, beta fails closed. */
  version: string;
  /** Literal server-relative path, already including the version segment. */
  path: string;
  effect: MutationEffect;
  target: string;
  payload?: unknown;
};

export type DownloadDefinition = Omit<MutationDefinition, "method"> & { method: "GET" };

export type MutationPreview = {
  operation: string;
  method: MutationMethod | "GET";
  url: string;
  effect: MutationEffect;
  target: string;
  noop: boolean;
  currentState: string | null;
  proposedChange: string | null;
};

export type MutationExecuteOptions = {
  execute?: boolean;
  confirm?: string;
  ifMatch?: string;
  /** Delegated profiles resolve credentials with these explicit Graph scopes. */
  scopes?: string[];
  readState: () => unknown | Promise<unknown>;
  isNoop?: (current: unknown) => boolean;
  /** Idempotency classifier (WRITE-01): when the send fails with an error
      this recognizes as already-applied (for example a duplicate-reference
      400), the outcome records NOOP and execute returns noop instead of
      failed. Anything else keeps the default 4xx-means-failed mapping. */
  isDuplicate?: (error: unknown) => boolean;
  intentId?: string;
};

export type RawMutationRequest = {
  method: MutationMethod;
  version: string;
  path: string;
  query?: string;
  payload?: unknown;
};

export type RawMutationResult = { kind: "success"; status: number; response: unknown; responseUnreadable?: { code: "RESPONSE_INVALID"; httpStatus: number } };

export type MutationResult =
  | { kind: "dry-run"; preview: MutationPreview }
  | { kind: "noop"; preview: MutationPreview; auditId?: string; duplicate?: boolean }
  | { kind: "success"; preview: MutationPreview; auditId: string; status: number; response: unknown; responseUnreadable?: { code: "RESPONSE_INVALID"; httpStatus: number } }
  | { kind: "failed"; preview: MutationPreview; auditId: string; status: number; graphCode?: string; response?: unknown }
  | { kind: "unknown"; preview: MutationPreview; auditId: string; httpStatus: number; guidance: string; response?: unknown };

// The immutable tenant and operation scope: copied from the hand-edited
// profile when the coordinator is created. Read flags, environment profile
// overrides and later raw-read access never widen it because nothing after
// creation feeds it. Callers see only this frozen snapshot; enforcement
// state stays private to the coordinator and sender.
export type WriteScope = Readonly<{
  tenantId: string;
  allowWrites: boolean;
  /** Restricts named writes when present; absent leaves them to Graph. */
  operations?: readonly string[];
}>;

export type MutationCoordinator = {
  download(definition: DownloadDefinition, options: { execute: boolean; confirm?: string; out: string }): Promise<Record<string, unknown>>;
  readonly scope: WriteScope;
  preview(definition: MutationDefinition, current?: unknown, isNoop?: (current: unknown) => boolean): MutationPreview;
  execute(definition: MutationDefinition, options: MutationExecuteOptions): Promise<MutationResult>;
};

// Mutation-only transport seam: the read GraphTransport carries GET only, so
// mutations travel on this separate type. Tests substitute fixture
// transports.
export interface MutationTransportRequest {
  method: MutationMethod;
  url: string;
  headers: Record<string, string>;
  body?: string;
  signal?: AbortSignal;
}

export interface MutationTransportResponse {
  status: number;
  headers: Record<string, string>;
  body: string;
}

export type MutationTransport = (request: MutationTransportRequest) => Promise<MutationTransportResponse>;

export const mutationFetchTransport: MutationTransport = async request => {
  const response = await fetch(request.url, {
    method: request.method,
    headers: request.headers,
    body: request.body,
    signal: request.signal,
    redirect: "manual",
  });
  const headers: Record<string, string> = {};
  response.headers.forEach((value, key) => {
    headers[key] = value;
  });
  return { status: response.status, headers, body: await response.text() };
};

export type MutationAuthorization = {
  readonly nonce: string;
  readonly method: MutationMethod;
  readonly url: string;
  readonly raw?: boolean;
  /** Mailboxes a raw $batch names, which a hosted run checks against the signed-in account. */
  readonly mailboxes?: readonly string[];
};

export type MutationResponse = { status: number; body: unknown };

const authorizations = new WeakMap<MutationAuthorization, object>();

function consumeMutationAuthorization(authorization: MutationAuthorization, sender: object): boolean {
  if (authorizations.get(authorization) !== sender) return false;
  authorizations.delete(authorization);
  return true;
}

function assertMutationDestination(url: string): void {
  let destination: URL;
  try {
    destination = new URL(url);
  } catch {
    throw new AxiError("Refusing unparseable mutation destination", "DESTINATION_DENIED", [
      "Mutation destinations must be absolute HTTPS URLs on the commercial Graph host; no credential was sent",
    ]);
  }
  if (destination.protocol !== "https:" || destination.hostname.toLowerCase() !== GRAPH_HOST
    || destination.port || destination.username || destination.password
    || !(destination.pathname.startsWith("/v1.0/") || destination.pathname.startsWith("/beta/"))) {
    throw new AxiError("Refusing mutation destination outside the commercial Graph host", "DESTINATION_DENIED", [
      `Mutations must stay under https://${GRAPH_HOST}/v1.0/; no credential was sent`,
    ]);
  }
}

function mutationFailure(
  message: string, code: string, suggestions: string[], details: { httpStatus: number; accepted?: boolean; graphCode?: string; graphMessage?: string },
): AxiError {
  return Object.assign(new AxiError(message, code, suggestions), { details });
}

export function mutationHttpStatus(error: unknown): number {
  if (error && typeof error === "object" && "details" in error) {
    const details = (error as { details?: unknown }).details;
    if (details && typeof details === "object" && "httpStatus" in details) {
      const status = (details as { httpStatus?: unknown }).httpStatus;
      if (typeof status === "number" && Number.isInteger(status) && status > 0) return status;
    }
  }
  return 0;
}

export function mutationAccepted(error: unknown): boolean {
  if (error && typeof error === "object" && "details" in error) {
    const details = (error as { details?: unknown }).details;
    if (details && typeof details === "object" && "accepted" in details) {
      return (details as { accepted?: unknown }).accepted === true;
    }
  }
  return false;
}

export function mutationGraphFault(error: unknown): { code: string; message: string } | null {
  if (error && typeof error === "object" && "details" in error) {
    const details = (error as { details?: unknown }).details;
    if (details && typeof details === "object") {
      const record = details as { graphCode?: unknown; graphMessage?: unknown };
      if (typeof record.graphCode === "string" || typeof record.graphMessage === "string") {
        return { code: typeof record.graphCode === "string" ? record.graphCode : "", message: typeof record.graphMessage === "string" ? record.graphMessage : "" };
      }
    }
  }
  return null;
}
const mutationsNotSent = new WeakSet<object>();

export function mutationNotSent(error: unknown): boolean {
  return error instanceof Error && mutationsNotSent.has(error);
}

// Graph error code/message carried on mutation failures for idempotency
// classifiers (WRITE-01 duplicate detection). Never secrets: only the
// error code and a truncated message, matching the read faultBody shape.
function graphFaultDetail(body: string): { code: string; message: string } | null {
  if (!body) return null;
  try {
    const parsed = JSON.parse(body) as { error?: { code?: unknown; message?: unknown } };
    const code = typeof parsed?.error?.code === "string" ? parsed.error.code : "";
    const message = typeof parsed?.error?.message === "string" ? parsed.error.message : "";
    return code || message ? { code, message } : null;
  } catch {
    return null;
  }
}

// A refused write passes on Graph's reason with its secrets hidden.
function refusalReason(fault: { code: string; message: string } | null, hideReason: (text: string) => string): { text: string; details: Record<string, string> } {
  if (fault === null) return { text: "", details: {} };
  const message = cutReason(hideReason(fault.message));
  return { text: `: ${message || fault.code}`, details: { graphCode: fault.code, graphMessage: message } };
}

function hostedRefusal(status: 401 | 403): AxiError {
  return status === 401 ? mutationFailure("Graph rejected the mutation credential (401)", "AUTH_REQUIRED", [
    "mg-axi login --profile <name> --scopes <comma-separated-Graph-scopes>",
    "For application profiles, ask an administrator to grant application consent for the Graph .default audience",
  ], { httpStatus: status }) : mutationFailure("Graph denied the mutation (403): the grant, role, licence or policy prerequisite is missing and Graph does not say which", "GRAPH_ERROR", [
    "Check the catalogue permission and role guidance for this operation",
    "A 403 never proves which prerequisite is missing; do not retry blindly",
  ], { httpStatus: status });
}

// Graph's reason is hidden before the cut, so no part of a secret is left at the edge.
function cutReason(text: string): string {
  return text.slice(0, cutBeforeMark(text, 300));
}

// Only an answer in Graph's own error shape proves Graph refused the write. Another answer, such as a
// proxy's page, gets the read-back guidance of any other failure. A hosted run without a showSecrets
// setting says what 0.1 said, by the status alone and without Graph's reason.
function decodeMutationBody(response: MutationTransportResponse, ownSecrets: readonly string[]): unknown {
  const hosted = vendorSecretMode() === "hosted";
  const hideReason = (text: string) => hosted ? redactRegisteredText(text) : hideCallerWords(hideGraphText(text), ownSecrets);
  const fault = graphFaultDetail(response.body);
  const faultDetails = fault === null ? {} : { graphCode: fault.code, graphMessage: cutReason(hideReason(fault.message)) };
  if (hosted && (response.status === 401 || response.status === 403)) throw hostedRefusal(response.status);
  if (fault !== null && response.status === 401) {
    const refusal = refusalReason(fault, hideReason);
    throw mutationFailure(`write refused by ${GRAPH_HOST} (HTTP 401), nothing was changed${refusal.text}`, "AUTH_REQUIRED", [
      "mg-axi login --profile <name> --scopes <comma-separated-Graph-scopes>",
      "For application profiles, ask an administrator to grant application consent for the Graph .default audience",
    ], { httpStatus: response.status, ...refusal.details });
  }
  if (fault !== null && response.status === 403) {
    const refusal = refusalReason(fault, hideReason);
    throw mutationFailure(`write refused by ${GRAPH_HOST} (HTTP 403), nothing was changed${refusal.text}`,
      "GRAPH_ERROR", [
        "Check the catalogue permission and role guidance for this operation",
        "A 403 never proves which prerequisite is missing; do not retry blindly",
      ], { httpStatus: response.status, ...refusal.details });
  }
  if (response.status === 404) {
    throw mutationFailure(`Graph reports the mutation target as not found or inaccessible (404); Graph does not distinguish missing from hidden`,
      "GRAPH_ERROR", ["Verify the bound identifier; absence is not proof of nonexistence"], { httpStatus: response.status });
  }
  if (response.status < 200 || response.status > 299) {
    throw mutationFailure(`Graph mutation returned status ${response.status}`, "GRAPH_ERROR", [
      "Read back the target before doing anything else; never replay this intent",
    ], { httpStatus: response.status, ...faultDetails });
  }
  try {
    return response.body ? redactGraphValue(JSON.parse(response.body)) : {};
  } catch {
    // The server accepted the mutation; only its response body was discarded.
    throw mutationFailure("Graph mutation response is not valid JSON", "RESPONSE_INVALID",
      ["The server accepted the mutation but its response body was discarded"],
      { httpStatus: response.status, accepted: true });
  }
}

// The bound profile copy is private; no profile snapshot is exposed.
export function createMutationSender(args: {
  profile: AnyProfile;
  delegated: DelegatedAuth;
  application: ApplicationAuth;
  transport: MutationTransport;
  files?: PrivateFiles;
}): {
  /** callerSecrets are hidden in Graph's error reason before it is cut. */
  send(authorization: MutationAuthorization, options?: { body?: string; ifMatch?: string; signal?: AbortSignal; scopes?: string[]; callerSecrets?: readonly string[] }): Promise<MutationResponse>;
} {
  const { delegated, application, transport, files = new PrivateFiles() } = args;
  const bound = args.profile.mode === "application" ? validateApplicationProfile(args.profile, files) : validateDelegatedProfile(args.profile, files);

  async function credential(scopes: string[] | undefined, signal?: AbortSignal, mailboxes: readonly string[] = []): Promise<string> {
    signal?.throwIfAborted();
    if (bound.mode === "delegated") {
      if (scopes === undefined) {
        throw new AxiError("Delegated mutations require explicit Graph scopes", "VALIDATION_ERROR", [
          "Pass the operation's documented delegated permission using full https://graph.microsoft.com/ scope names",
        ]);
      }
      const acquired = await delegated.credential(bound, scopes);
      for (const mailbox of mailboxes) checkMailCredential(bound, acquired, mailbox === "me" ? undefined : mailbox);
      return acquired.token;
    }
    if (scopes !== undefined) {
      throw new AxiError("Application profiles use the configured Graph .default audience; delegated scopes are unavailable", "VALIDATION_ERROR", [
        "mg-axi profile show --profile <name>",
      ]);
    }
    return (await application.credential(bound)).token;
  }

  async function send(
    authorization: MutationAuthorization,
    options?: { body?: string; ifMatch?: string; signal?: AbortSignal; scopes?: string[]; callerSecrets?: readonly string[] },
  ): Promise<MutationResponse> {
    let handedOff = false;
    try {
      if (!consumeMutationAuthorization(authorization, sender)) {
        throw new AxiError("Refusing mutation without coordinator authorization", "OPERATION_BLOCKED", [
          "Mutations are sent only with a coordinator authorization minted after the write gates pass; no credential was sent",
        ]);
      }
      if (!["POST", "PUT", "PATCH", "DELETE"].includes(authorization.method)) {
        throw new AxiError(`Refusing mutation with method: ${authorization.method}`, "OPERATION_BLOCKED", [
          "Mutations use POST, PUT, PATCH or DELETE only",
        ]);
      }
      // Re-check the bound destination after authorization, before credentials.
      assertMutationDestination(authorization.url);
      if (options?.ifMatch !== undefined && (!options.ifMatch.trim() || /[\x00-\x1f\x7f]/.test(options.ifMatch))) {
        throw new AxiError("Invalid If-Match value", "VALIDATION_ERROR", [
          "Provide the exact entity tag returned by the previewed read",
        ]);
      }
      options?.signal?.throwIfAborted();
      if (readOnlyForced()) {
        throw new AxiError("blocked: forced read-only disables mutations", "WRITES_DISABLED", [
          "MG_AXI_READ_ONLY=1 overrides profile write enablement",
        ]);
      }
      // Provider checks bind the acquired credential to the snapshotted
      // tenant and client; a credential for another identity fails here and
      // nothing is sent.
      const segments = new URL(authorization.url).pathname.split("/").slice(2).map(segment => decodeURIComponent(segment));
      const mail = isMailRoute(segments);
      const mailbox = segments[0]?.toLowerCase() === "me" ? "me" : segments[0]?.toLowerCase() === "users" ? segments[1] ?? "" : "";
      if (authorization.raw && mail) refuseSharedMailScopes(bound, options?.scopes);
      const token = await credential(options?.scopes, options?.signal, [...(mail ? [mailbox] : []), ...(authorization.mailboxes ?? [])]);
      options?.signal?.throwIfAborted();
      assertMutationDestination(authorization.url);
      if (readOnlyForced()) {
        throw new AxiError("blocked: forced read-only disables mutations", "WRITES_DISABLED", [
          "MG_AXI_READ_ONLY=1 overrides profile write enablement",
        ]);
      }
      // The request is handed to the transport here: any later failure is
      // ambiguous (bytes may have gone out) and is never replayed.
      handedOff = true;
      const response = await transport({
        method: authorization.method,
        url: authorization.url,
        headers: {
          Authorization: `Bearer ${token}`,
          Accept: "application/json",
          "client-request-id": randomUUID(),
          ...(options?.body !== undefined ? { "Content-Type": "application/json" } : {}),
          ...(options?.ifMatch !== undefined ? { "If-Match": options.ifMatch } : {}),
        },
        ...(options?.body !== undefined ? { body: options.body } : {}),
        ...(options?.signal ? { signal: options.signal } : {}),
      });
      options?.signal?.throwIfAborted();
      return { status: response.status, body: decodeMutationBody(response, options?.callerSecrets ?? []) };
    } catch (error) {
      if (!handedOff && error instanceof Error) mutationsNotSent.add(error);
      throw error;
    }
  }

  const sender = { send };
  return sender;
}

type AuditRecord = {
  kind: "intent" | "outcome";
  id: string;
  intentKey: string;
  time: string;
  profile: string;
  operation: string;
  method: MutationMethod | "GET";
  url: string;
  target: string;
  effect: MutationEffect;
  ifMatch?: string;
  httpStatus?: number;
  outcome?: string;
};

function flushDirectory(path: string): void {
  // Node cannot open directory handles on Windows; atomic journal writes
  // still fsync the file before replacement.
  if (process.platform === "win32") return;
  const fd = openSync(path, "r");
  try { fsyncSync(fd); } finally { closeSync(fd); }
}

function serialize(value: unknown): string | undefined {
  try {
    const serialized = JSON.stringify(value);
    if (value !== undefined && serialized === undefined) throw new Error("Not JSON");
    return serialized;
  } catch {
    throw new AxiError("Mutation state or payload is not serializable", "VALIDATION_ERROR", [
      "Provide JSON-serializable current state and payload",
    ]);
  }
}

function removeBatchContinuations(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(removeBatchContinuations);
  if (value === null || typeof value !== "object") return value;
  return Object.fromEntries(Object.entries(value).map(([key, child]) => [key,
    key.toLowerCase().endsWith("@odata.nextlink") ? "More results available; continuation omitted" : removeBatchContinuations(child)]));
}

// A hosted run keeps the 0.1 hints.
function writesDisabled(action: string, hosted = false): AxiError {
  return new AxiError(`blocked: writes are disabled for this profile (${action})`, "WRITES_DISABLED", hosted ? [
    "Writes are disabled for this profile",
    "Enable named writes explicitly in the profile configuration; see README.md for the write gates",
  ] : [
    readOnlyForced() ? "MG_AXI_READ_ONLY=1 overrides profile write enablement" : "The profile sets writes.allowWrites to false, or is hosted without write enablement",
    "A human can find the write settings in README.md",
  ]);
}

function isRawBatch(path: string): boolean {
  const parts = path.split("/");
  return parts.length === 3 && decodeURIComponent(parts[2]!).toLowerCase() === "$batch";
}

function rawMutationUrl(request: RawMutationRequest, rawBatch: boolean): string {
  const prefix = `/${request.version}/`;
  const parts = request.path.split("/");
  if (!request.path.startsWith(prefix) || parts.slice(1).some(part => !part || part === "." || part === "..") || /[\s\x00-\x1f\x7f\\?#]/.test(request.path)) throw new AxiError("Invalid raw mutation path", "VALIDATION_ERROR");
  for (const part of parts.slice(2)) {
    let decoded: string;
    try { decoded = decodeURIComponent(part); } catch { throw new AxiError("Invalid mutation path encoding", "VALIDATION_ERROR"); }
    if (decoded === "." || decoded === ".." || /[\/\\\x00-\x1f\x7f]/.test(decoded)) throw new AxiError("Invalid raw mutation path", "VALIDATION_ERROR");
  }
  if (isRawBatch(request.path) && !rawBatch) throw new AxiError("Raw batch requests cannot be authorized", "POLICY_DENIED");
  if (request.query !== undefined && (!request.query || /[\x00-\x1f\x7f]/.test(request.query) || request.query.split("&").some(pair => !pair.includes("=") || pair.startsWith("=")))) throw new AxiError("Invalid raw mutation query", "VALIDATION_ERROR");
  const query = request.query === undefined ? "" : `?${new URLSearchParams(request.query).toString()}`;
  const url = `https://${GRAPH_HOST}${request.path}${query}`;
  assertMutationDestination(url);
  return url;
}

export async function sendRawMutation(args: {
  profile: AnyProfile;
  delegated: DelegatedAuth;
  application: ApplicationAuth;
  transport: MutationTransport;
  files?: PrivateFiles;
  request: RawMutationRequest;
  scopes?: string[];
}): Promise<RawMutationResult> {
  const { delegated, application, transport, request: suppliedRequest, scopes: suppliedScopes, files = new PrivateFiles() } = args;
  const { method, version, path, query, payload } = suppliedRequest;
  const request = { method, version, path, query, payload };
  const scopes = suppliedScopes === undefined ? undefined : [...suppliedScopes];
  const validated = args.profile.mode === "application" ? validateApplicationProfile(args.profile, files) : validateDelegatedProfile(args.profile, files);
  const prefix = `/${request.version}/`;
  if (!request.path.startsWith(prefix)) throw new AxiError("Invalid raw mutation path", "VALIDATION_ERROR");
  const session = new GraphSession({ delegated, application, transport: async () => { throw new Error("Unexpected read"); } }, files);
  // A hosted profile keeps the 0.1 rule, where only MG_AXI_READ_ONLY gates raw writes.
  if (!isHosted(validated) && !validated.writes.allowWrites) throw writesDisabled(`${request.method} ${request.path}`);
  session.authorizeRawWrite(validated, request.version, request.path.slice(prefix.length - 1), scopes);
  assertSecretAllowed(validated, request.method, request.path.slice(prefix.length - 1));
  if (request.version !== "v1.0" && !(request.version === "beta" && validated.preview)) {
    throw new AxiError(`Unsupported mutation version ${request.version}`, "VALIDATION_ERROR", [
      "Raw writes use v1.0, or beta with a preview-enabled profile",
    ]);
  }
  const url = rawMutationUrl(request, validated.rawBatch === true);
  const body = serialize(request.payload);
  const batch = isRawBatch(request.path);
  let mailboxes: string[] = [];
  if (batch) {
    if (request.method !== "POST") throw new AxiError("Batch requests require POST", "POLICY_DENIED");
    mailboxes = session.authorizeBatch(validated, request.version, body === undefined ? undefined : JSON.parse(body), scopes);
  }
  const sender = createMutationSender({ profile: validated, delegated, application, transport, files });
  const ownSecrets = callerSecrets(request.payload);
  const authorization = Object.freeze({ nonce: randomUUID(), method: request.method, url, raw: true, mailboxes });
  authorizations.set(authorization, sender);
  let sent: MutationResponse;
  try {
    sent = await sender.send(authorization, {
      ...(body !== undefined ? { body } : {}),
      ...(scopes !== undefined ? { scopes } : {}),
      callerSecrets: ownSecrets,
    });
  } catch (error) {
    if (mutationNotSent(error)) throw error;
    const httpStatus = mutationHttpStatus(error);
    if (httpStatus === 0) {
      throw new AxiError("The raw mutation may have been applied", "OUTCOME_UNKNOWN", [
        "Read back the target before doing anything else; never replay this request",
      ]);
    }
    if (mutationAccepted(error)) return { kind: "success", status: httpStatus, response: {}, responseUnreadable: { code: "RESPONSE_INVALID", httpStatus } };
    throw error;
  }
  return { kind: "success", status: sent.status, response: hideCallerValues(batch ? removeBatchContinuations(sent.body) : sent.body, ownSecrets) };
}

export function createMutationCoordinator(args: {
  binaryTransport?: BinaryTransport;
  profile: AnyProfile;
  delegated: DelegatedAuth;
  application: ApplicationAuth;
  transport: MutationTransport;
  clock?: () => number;
  journalPath?: string;
  files?: PrivateFiles;
}): MutationCoordinator {
  const { profile, delegated, application, transport, files = new PrivateFiles() } = args;
  const clock = args.clock ?? Date.now;
  const journalPath = args.journalPath ?? resolveWriteLogPath();
  const validated = profile.mode === "application" ? validateApplicationProfile(profile, files) : validateDelegatedProfile(profile, files);
  const scope: WriteScope = Object.freeze({
    tenantId: validated.tenantId,
    allowWrites: validated.writes.allowWrites,
    ...(validated.writes.operations === undefined ? {} : { operations: Object.freeze([...validated.writes.operations]) }),
  });
  const sender = createMutationSender({ profile: validated, delegated, application, transport, files });

  // A download only reads Graph, so outside Artium it follows reading and skips gates 1 and 2.
  function enforceWriteGates(definition: MutationDefinition | DownloadDefinition): void {
    // Gate 1: forced read-only overrides every profile.
    // Gate 2: `writes.allowWrites: false` refuses every write.
    if (readOnlyForced() || !scope.allowWrites) throw writesDisabled(`${definition.method} ${definition.operation}`, isHosted(validated));
    // Classification precedes scope gating, mirroring az-axi: a malformed
    // definition fails as VALIDATION_ERROR before membership is considered.
    if (!definition.operation.trim()) {
      throw new AxiError("Mutation operation must be a non-empty name", "VALIDATION_ERROR", [
        "Name the approved operation the coordinator should authorize",
      ]);
    }
    if (!definition.target.trim()) {
      throw new AxiError("Mutation target must be a non-empty name", "VALIDATION_ERROR", [
        "Name the exact target this mutation would change",
      ]);
    }
    if (definition.version !== "v1.0") {
      throw new AxiError(`Unsupported mutation version ${definition.version}`, "VALIDATION_ERROR", [
        "Mutations are bound to v1.0; beta writes stay blocked",
      ]);
    }
    // Gate 3: the operation must fall inside the profile's own configured scope.
    if (scope.operations !== undefined && !scope.operations.includes(definition.operation)) {
      throw new AxiError(
        `blocked: operation '${definition.operation}' is outside the write scope of this profile (${definition.method} request)`,
        "OPERATION_NOT_WRITABLE",
        [
          "Writes are limited to this profile's configured operations",
          "The named write must be in the profile's writes.operations allowlist; see README.md for configuration",
        ],
      );
    }
  }

  function boundMutationUrl(definition: MutationDefinition | DownloadDefinition): string {
    const prefix = "/v1.0/";
    const segments = definition.path.split("/");
    if (!definition.path.startsWith(prefix) || segments[0] !== ""
      || segments.slice(1).some(segment => !segment || segment === "." || segment === "..")
      || /[\s\x00-\x1f\x7f\\?#{}]/.test(definition.path)) {
      throw new AxiError("Refusing mutation path outside the bound operation scope", "VALIDATION_ERROR", [
        `Mutation paths must stay under ${prefix} without traversal, query strings or fragments`,
      ]);
    }
    for (const segment of segments.slice(1)) {
      if (segment === "$value" && definition.method === "GET"
        && ((definition.operation === "mail.message.export" && /^\/v1\.0\/(?:me|users\/[^/]+)\/messages\/[^/]+\/\$value$/.test(definition.path))
          || (definition.operation === "mail.attachment.save" && /^\/v1\.0\/(?:me|users\/[^/]+)\/messages\/[^/]+\/attachments\/[^/]+\/\$value$/.test(definition.path)))) continue;
      if (segment === "$ref" && definition.operation === "mg.entra.group.member.add" && definition.method === "POST"
        && /^\/v1\.0\/groups\/[^/]+\/members\/\$ref$/.test(definition.path)) continue;
      let decoded: string;
      try {
        decoded = decodeURIComponent(segment);
      } catch {
        throw new AxiError("Invalid mutation path encoding", "VALIDATION_ERROR", [
          "Bind one encoded resource identifier per path segment",
        ]);
      }
      encodeGraphPathSegment(decoded);
    }
    return `https://${GRAPH_HOST}${definition.path}`;
  }

  function preview(definition: MutationDefinition | DownloadDefinition, current?: unknown, isNoop?: (current: unknown) => boolean): MutationPreview {
    enforceWriteGates(definition);
    const url = boundMutationUrl(definition);
    // A preview hides secret values whatever showSecrets says: the payload is the caller's own input.
    const payload = hideGraphValue(definition.payload);
    return Object.freeze({
      operation: definition.operation,
      method: definition.method,
      url,
      effect: definition.effect,
      target: definition.target,
      noop: current === undefined || isNoop === undefined ? false : isNoop(current),
      currentState: current === undefined ? null : serialize(hideGraphValue(current))!,
      proposedChange: definition.payload === undefined ? null : serialize(payload)!,
    });
  }

  // Metadata only: never payloads, headers, secrets or bodies.
  function recordAudit(record: Omit<AuditRecord, "time">): void {
    const safe = redactJournalValue({ ...record, time: new Date(clock()).toISOString() }) as AuditRecord;
    const line = JSON.stringify({ ...safe, intentKey: record.intentKey });
    try {
      const directory = dirname(journalPath);
      const firstCreated = files.directory(directory);
      if (firstCreated) {
        let path = directory;
        const parent = dirname(firstCreated);
        while (path !== parent) {
          flushDirectory(path);
          path = dirname(path);
        }
        flushDirectory(parent);
      }
      const lockPath = `${journalPath}.lock`;
      const lock = openSync(lockPath, "wx", 0o600);
      try {
        files.protect(lockPath);
        const contents = existsSync(journalPath) ? files.read(journalPath) : "";
        if (record.kind === "intent") {
          if (contents && !contents.endsWith("\n")) throw new Error("Incomplete mutation journal");
          const records = contents.split("\n").filter(Boolean)
            .map(entry => JSON.parse(entry) as AuditRecord);
          if (records.some(entry => !entry || !["intent", "outcome"].includes(entry.kind)
            || typeof entry.intentKey !== "string" || !/^[a-f0-9]{64}$/.test(entry.intentKey))) {
            throw new Error("Invalid mutation journal");
          }
          // No automatic replay: a recreated coordinator refuses an intent
          // recorded without a terminal outcome, and a duplicate intent id
          // is never reserved twice.
          if (records.some(entry => entry.kind === "intent" && entry.intentKey === record.intentKey)) {
            throw new AxiError(`blocked: intent '${record.id}' was already reserved`, "ALREADY_EXECUTED", [
              `Intent '${record.id}' requires manual reconciliation; read back its target and never resend it`,
            ]);
          }
        }
        files.write(journalPath, `${contents}${line}\n`);
        flushDirectory(directory);
      } finally {
        closeSync(lock);
        unlinkSync(lockPath);
      }
    } catch (error) {
      if (error instanceof AxiError && (error.code === "ALREADY_EXECUTED" || error.code === "CONFIG_INSECURE")) throw error;
      if (record.kind === "intent") {
        throw new AxiError(`Mutation intent '${record.id}' could not be recorded`, "INTENT_NOT_RECORDED", [
          "The mutation was not sent",
          `Check the audit path ${journalPath}; a remaining lock requires manual reconciliation before removal`,
        ]);
      }
      throw new AxiError(`Mutation outcome '${record.id}' could not be recorded`, "OUTCOME_NOT_RECORDED", [
        "The mutation may have been applied; read back the target before doing anything else",
        `Check the audit path ${journalPath}`,
      ]);
    }
  }

  function metadata(definition: MutationDefinition | DownloadDefinition, seen: MutationPreview, id: string, ifMatch: string | undefined): Omit<AuditRecord, "kind" | "time"> {
    return {
      id,
      intentKey: createHash("sha256").update(id).digest("hex"),
      profile: scope.tenantId,
      operation: definition.operation,
      method: definition.method,
      url: seen.url,
      target: definition.target,
      effect: definition.effect,
      ...(ifMatch !== undefined ? { ifMatch } : {}),
    };
  }

  async function execute(definition: MutationDefinition, options: MutationExecuteOptions): Promise<MutationResult> {
    const body = serialize(definition.payload);
    definition = { ...definition, ...(body === undefined ? {} : { payload: JSON.parse(body) as unknown }) };
    options = { ...options };
    const seen = preview(definition, await options.readState(), options.isNoop);
    // Gate 4: without --execute the caller runs the dry run instead.
    if (options.execute !== true) return { kind: "dry-run", preview: seen };
    // Verified already-desired state is a no-op: nothing is sent.
    if (seen.noop) return { kind: "noop", preview: seen };
    // Gate 5: disruptive mutations need the target name back.
    if (definition.effect === "disruptive") {
      if (options.confirm === undefined) {
        throw new AxiError(
          `blocked: disruptive ${definition.method} needs --confirm '${definition.target}'`,
          "CONFIRM_REQUIRED",
          [`Re-run with --confirm '${definition.target}'`],
        );
      }
      if (options.confirm !== definition.target) {
        throw new AxiError(
          `blocked: --confirm '${options.confirm}' does not match target '${definition.target}'`,
          "CONFIRM_MISMATCH",
          [`Re-run with --confirm '${definition.target}'`],
        );
      }
    }
    const id = options.intentId ?? randomUUID();
    // A re-read alone is not atomic protection; conditional writes travel as
    // If-Match only where the endpoint supports them (WRITE-N evidence).
    const meta = metadata(definition, seen, id, options.ifMatch);
    // Failure to record intent blocks the send.
    recordAudit({ ...meta, kind: "intent" });
    // Re-read before the single send; a failed re-read aborts without sending.
    let fresh: unknown;
    try {
      fresh = await options.readState();
    } catch (error) {
      recordAudit({ ...meta, kind: "outcome", httpStatus: 0, outcome: "NOT_SENT" });
      throw error;
    }
    if (options.isNoop?.(fresh) === true) {
      recordAudit({ ...meta, kind: "outcome", httpStatus: 0, outcome: "NOT_SENT" });
      return { kind: "noop", preview: seen };
    }
    const authorization = Object.freeze({ nonce: randomUUID(), method: definition.method, url: boundMutationUrl(definition) });
    authorizations.set(authorization, sender);
    let sent: MutationResponse;
    try {
      sent = await sender.send(authorization, {
        ...(body !== undefined ? { body } : {}),
        ...(options.ifMatch !== undefined ? { ifMatch: options.ifMatch } : {}),
        ...(options.scopes !== undefined ? { scopes: options.scopes } : {}),
      });
    } catch (error) {
      if (mutationNotSent(error)) {
        recordAudit({ ...meta, kind: "outcome", httpStatus: 0, outcome: "NOT_SENT" });
        throw error;
      }
      const httpStatus = mutationHttpStatus(error);
      if (httpStatus > 0 && mutationAccepted(error)) {
        recordAudit({ ...meta, kind: "outcome", httpStatus, outcome: "SUCCESS" });
        return { kind: "success", preview: seen, auditId: id, status: httpStatus, response: {}, responseUnreadable: { code: "RESPONSE_INVALID", httpStatus } };
      }
      // Idempotent already-applied outcome (WRITE-01 duplicate reference):
      // the desired state holds, so this is a no-op, not a failure. The
      // intent still cannot replay: the recorded intent blocks any resend.
      if (httpStatus > 0 && options.isDuplicate?.(error) === true) {
        recordAudit({ ...meta, kind: "outcome", httpStatus, outcome: "NOOP" });
        return { kind: "noop", preview: seen, auditId: id, duplicate: true };
      }
      if (httpStatus >= 400 && httpStatus < 500 && httpStatus !== 408) {
        recordAudit({ ...meta, kind: "outcome", httpStatus, outcome: "FAILED" });
        // A hosted run without a showSecrets setting prints no Graph code, as 0.1 did: it is free vendor text.
        const graphCode = vendorSecretMode() === "hosted" ? undefined : mutationGraphFault(error)?.code;
        return { kind: "failed", preview: seen, auditId: id, status: httpStatus, ...(graphCode ? { graphCode } : {}) };
      }
      recordAudit({ ...meta, kind: "outcome", httpStatus, outcome: "OUTCOME_UNKNOWN" });
      return {
        kind: "unknown",
        preview: seen,
        auditId: id,
        httpStatus,
        guidance: `Mutation ${definition.operation} may or may not have been applied (audit ${id}); read back target '${definition.target}' before doing anything else; never replay this intent`,
      };
    }
    recordAudit({ ...meta, kind: "outcome", httpStatus: sent.status, outcome: "SUCCESS" });
    return { kind: "success", preview: seen, auditId: id, status: sent.status, response: sent.body };
  }

  async function download(definition: DownloadDefinition, options: { execute: boolean; confirm?: string; out: string }): Promise<Record<string, unknown>> {
    // A download needs --execute and an exact confirmation, so it stays a write.
    enforceWriteGates(definition);
    const attachment = definition.operation === "mail.attachment.save";
    if (definition.method !== "GET" || (!attachment && definition.operation !== "mail.message.export")
      || !(attachment ? /^\/v1\.0\/(?:me|users\/[^/]+)\/messages\/[^/]+\/attachments\/[^/]+\/\$value$/ : /^\/v1\.0\/(?:me|users\/[^/]+)\/messages\/[^/]+\/\$value$/).test(definition.path)) throw new AxiError("Unreviewed download operation", "OPERATION_BLOCKED");
    if (!validated.enabledPacks.includes("mail")) throw new AxiError("Pack mail is not enabled for this profile", "POLICY_DENIED");
    const url = boundMutationUrl(definition);
    const mailbox = decodeURIComponent(definition.path.split("/")[2] === "me" ? "me" : definition.path.split("/")[3]!);
    if (validated.mode === "application" && mailbox === "me") throw new AxiError("Application profiles cannot use me", "POLICY_DENIED");
    if (!options.execute) return { status: "dry-run" };
    if (options.confirm !== definition.target) throw new AxiError("Download requires exact resource confirmation", "CONFIRM_MISMATCH");
    const id = randomUUID();
    // Mailbox and resource IDs are sensitive even when they resemble no secret.
    const safe = { ...definition, target: "[mail resource]" };
    const meta = metadata(safe, { ...preview(definition), url: `https://${GRAPH_HOST}/v1.0/[mail resource]/$value` }, id, undefined);
    recordAudit({ ...meta, kind: "intent" });
    let result: Record<string, unknown>;
    try {
      const credential = validated.mode === "delegated"
        ? await delegated.credential(validated, [MAIL_MESSAGE_SCOPE])
        : await application.credential(validated);
      checkMailCredential(validated, credential, mailbox === "me" ? undefined : mailbox);
      enforceWriteGates(definition);
      result = await saveMailBytes({ path: options.out, url, token: credential.token, attachment, transport: args.binaryTransport ?? binaryFetchTransport });
    } catch (error) {
      recordAudit({ ...meta, kind: "outcome", outcome: "FAILED" });
      throw error;
    }
    recordAudit({ ...meta, kind: "outcome", outcome: "SUCCESS" });
    return result;
  }

  return { scope, preview, execute, download };
}
