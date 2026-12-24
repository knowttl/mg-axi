import { createHash, randomUUID } from "node:crypto";
import { setTimeout as delay } from "node:timers/promises";
import { AxiError } from "axi-sdk-js";
import { alreadyHidden, finishRedaction, hiddenMark, hideAgain, redactRegisteredText, SHOW_SECRETS_HINT, vendorSecretMode } from "./redact.js";
import { ApplicationAuth } from "./app-auth.js";
import { DelegatedAuth } from "./auth.js";
import { PrivateFiles } from "./private-file.js";
import { forRun, isHosted, keepsLegacySecrets, validateProfile, profileName, type AnyProfile, type SensitiveArea } from "./profiles.js";
import { findOperation } from "./runtime-index.js";
import { HUNTING_OPERATION, HUNTING_SCOPE, huntingRequest, huntingServerError } from "./security-hunting.js";
import { checkMailCredential, checkMailScopes, isMailOperation, isMailRoute, refuseSharedMailScopes } from "./mail-authorization.js";
import { ResponseShapeError } from "./response-shape-error.js";

// CORE-01: the single path that owns Graph URL construction, operation
// authorization, credential attachment and response validation. Command
// handlers call execute() with a catalogued inventory operation and bound
// parameters; they never see tokens and never touch a raw fetch.

// Redaction marker and secret shapes follow az-axi's redact.ts conventions;
// Graph error pairs never carry az-axi's keyName/value envelope, so only the
// key-name and secret-value rules are adapted here.
export const REDACTED = "***redacted***";
export const SAFE_CREDENTIAL_FIELDS: readonly string[] = ["keyId", "displayName", "startDateTime", "endDateTime"];
// READ-04 protected values: authentication-method phone numbers are PII the
// server itself masks for the Authentication Administrator role, so the
// session replaces them with the marker for every role before collection
// buffering, execute output and cursor decode.
export const GRAPH_HOST = "graph.microsoft.com";
const READ_SCOPES = new Set([
  "Mail.ReadBasic",
  "Mail.Read",
  "Mail.ReadBasic.Shared",
  "Mail.Read.Shared",
  "MailboxSettings.Read",
  "ThreatHunting.Read.All",
  "Agreement.Read.All",
  "AgreementAcceptance.Read",
  "AgreementAcceptance.Read.All",
  "AccessReview.Read.All",
  "AdministrativeUnit.Read.All",
  "Application.Read.All",
  "AuditLog.Read.All",
  "AuthenticationContext.Read.All",
  "CustomSecAttributeDefinition.Read.All",
  "CrossTenantInformation.ReadBasic.All",
  "DelegatedAdminRelationship.Read.All",
  "Device.Read.All",
  "Directory.Read.All",
  "Domain.Read.All",
  "EntitlementManagement.Read.All",
  "Group.Read.All",
  "GroupMember.Read.All",
  "GroupSettings.Read.All",
  "GroupMember.ReadBasic.All",
  "IdentityProvider.Read.All",
  "IdentityRiskEvent.Read.All",
  "IdentityRiskyServicePrincipal.Read.All",
  "IdentityRiskyUser.Read.All",
  "LicenseAssignment.Read.All",
  "LifecycleWorkflows-Reports.Read.All",
  "LifecycleWorkflows-Workflow.Read.All",
  "LifecycleWorkflows-Workflow.ReadBasic.All",
  "LifecycleWorkflows.Read.All",
  "Member.Read.Hidden",
  "MultiTenantOrganization.Read.All",
  "MultiTenantOrganization.ReadBasic.All",
  "OnPremDirectorySynchronization.Read.All",
  "OrgContact.Read.All",
  "Organization.Read.All",
  "OrganizationalBranding.Read.All",
  "Policy.Read.All",
  "Policy.Read.AuthenticationMethod",
  "Policy.Read.ConditionalAccess",
  "PrivilegedAssignmentSchedule.Read.AzureADGroup",
  "PrivilegedEligibilitySchedule.Read.AzureADGroup",
  "PublicKeyInfrastructure.Read.All",
  "RiskPreventionProviders.Read.All",
  "RoleAssignmentSchedule.Read.Directory",
  "RoleEligibilitySchedule.Read.Directory",
  "RoleManagement.Read.Directory",
  "Synchronization.Read.All",
  "User.Read",
  "User.Export.All",
  "User.Read.All",
  "User.ReadBasic.All",
  "UserAuthenticationMethod.Read",
  "UserAuthenticationMethod.Read.All",
].map(scope => `https://${GRAPH_HOST}/${scope}`));
const HOSTED_READ_SCOPES = new Set([...READ_SCOPES].filter(scope => !/\.Shared$/.test(scope)));
// Conservative read-query allowlist. Per-operation review (READ slices) can
// extend it; unknown keys fail closed here. $search/$count=true need eventual
// consistency (see checkQueryContext); $skiptoken carries paging state.
export const ALLOWED_QUERY_KEYS: readonly string[] = ["$select", "$filter", "$top", "$orderby", "$count", "$skiptoken", "$search", "$expand"];
const ALLOWED_KEYS = new Set(ALLOWED_QUERY_KEYS);
// Discovery alone never grants runtime access.
const EXECUTABLE_DISPOSITIONS = new Set(["named-command", "reviewed-raw-read"]);
const MAX_REDIRECTS = 3;
const MAX_QUERY_VALUE = 1024;
// CORE-02 ceilings: single Retry-After waits above this never retry; the
// collection budget bounds total requests, bytes and wall-clock time.
export const MAX_RETRY_AFTER_MS = 10_000;
export const DEFAULT_MAX_REQUESTS = 20;
export const DEFAULT_MAX_BYTES = 5_000_000;
export const MAX_CURSOR_BYTES = 16_000_000;
export const DEFAULT_DEADLINE_MS = 30_000;
// Bounded digest of visited continuations carried in cursors so cycles
// across resumes end as partial, never complete.
export const MAX_SEEN = 64;

export interface SessionOperation {
  id: string;
  method: string;
  path: string;
  version: string;
  disposition: string;
  owningSlice: string | null;
}

export interface TransportRequest {
  method: "GET" | "POST";
  body?: string;
  url: string;
  headers: Record<string, string>;
  signal?: AbortSignal;
}

export interface TransportResponse {
  status: number;
  headers: Record<string, string>;
  body: string;
  receivedBodyBytes?: number;
}

// True external seam: tests substitute fixture transports, later slices wire
// real HTTPS. The transport sends what it is given; only the session attaches
// credentials, and only after the destination re-authorizes.
export type GraphTransport = (request: TransportRequest) => Promise<TransportResponse>;

// Fake-clock seam: production uses systemClock, tests inject a fake that
// advances instantly and still honors AbortSignal.
export interface Clock {
  now(): number;
  sleep(ms: number, signal?: AbortSignal): Promise<void>;
}

export const systemClock: Clock = {
  now: () => Date.now(),
  sleep: (ms, signal) => (signal ? delay(ms, undefined, { signal }) : delay(ms)) as Promise<void>,
};

export interface ExecuteArgs {
  profile: AnyProfile;
  operation: SessionOperation;
  raw?: true;
  params?: Record<string, string>;
  query?: Record<string, string>;
  hunting?: { query: string; timespan: string; limit: number };
  // Delegated callers declare explicit Graph scopes; application profiles use
  // the configured .default audience and reject caller scopes.
  scopes?: string[];
  // Advanced queries needing eventual consistency declare it explicitly;
  // $search and $count=true fail closed without it.
  consistencyLevel?: "eventual";
  // Scalar reads ($count-style text/plain numeric bodies) declare it
  // explicitly; JSON stays the default and anything else is malformed.
  scalar?: boolean;
  mailBodyType?: "text" | "html";
  signal?: AbortSignal;
  clock?: Clock;
  // Compound reads account for this stage before allocating the next stage.
  usage?: { requests: number; bytes: number };
  // A one-way digest of the part of the answer that `of` picks, taken before
  // redaction, so two different values that both show as redacted still differ.
  rawDigest?: RawDigest;
}

export type ReadonlyJson = string | number | boolean | null | readonly ReadonlyJson[] | { readonly [key: string]: ReadonlyJson };
export interface RawDigest { of(body: ReadonlyJson): unknown; value?: string | undefined }

export interface CollectionBudget {
  maxRequests?: number;
  maxBytes?: number;
  deadlineMs?: number;
}

export interface CollectArgs extends ExecuteArgs {
  // Investigation reads retain earlier pages when a later request fails.
  partialOnError?: boolean;
  singleResource?: boolean;
  // Row cap: the remainder of an already fetched page is buffered into the
  // cursor, never discarded.
  limit?: number;
  budget?: CollectionBudget;
  // Opaque resume from a previous partial result.
  cursor?: string;
}

export interface CollectionResult {
  metadata?: Record<string, unknown>;
  value: unknown[];
  query: Record<string, string>;
  complete: boolean;
  reason?: string;
  cursor?: string;
  requests: number;
  bytes: number;
  // Server-supplied total from the fetched pages (@odata.count), or null
  // when the pages carried no usable total. Never invented and never
  // fetched with an extra request; list commands render it through the
  // shared list-totals helper with an honest fallback when unknown.
  total: number | null;
  singleResource: boolean;
}

export function rawReadOperation(version: string, path: string): SessionOperation {
  return { id: `${version}:GET:${path}`, method: "GET", path, version, disposition: "raw", owningSlice: null };
}

function sessionOperation(args: { operation: SessionOperation; raw?: true }): SessionOperation {
  if (args.raw === true) {
    if (args.operation.disposition !== "raw" || args.operation.method !== "GET" || !["v1.0", "beta"].includes(args.operation.version)) {
      throw new AxiError("Raw reads need a v1.0 or beta GET operation", "VALIDATION_ERROR");
    }
    if (/[?#\\\s\x00-\x1f\x7f]/.test(args.operation.path) || !args.operation.path.startsWith("/") || args.operation.path.slice(1).split("/").some(segment => !segment || segment === "." || segment === "..")) throw new AxiError("Invalid raw path", "VALIDATION_ERROR");
    for (const segment of args.operation.path.slice(1).split("/")) {
      let decoded: string;
      try { decoded = decodeURIComponent(segment); } catch { throw new AxiError("Invalid path encoding", "VALIDATION_ERROR"); }
      if (decoded === "." || decoded === ".." || /[\/\\\x00-\x1f\x7f]/.test(decoded)) throw new AxiError("Invalid raw path", "VALIDATION_ERROR");
    }
    return rawMailOperation(args.operation) ?? args.operation;
  }
  const operation = findOperation(args.operation.id);
  if (!operation) {
    throw new AxiError(`Unknown catalogued Graph operation ${args.operation.id}`, "VALIDATION_ERROR", [
      "Use a shipped named command; discovery alone never grants access",
    ]);
  }
  return operation;
}

export function resolveSessionOperation(version: string, method: string, route: string): SessionOperation {
  const id = `${version}:${method}:${route}`;
  const operation = findOperation(id);
  if (!operation) {
    throw new AxiError(`Unknown catalogued Graph operation ${id}`, "VALIDATION_ERROR", [
      "Use a shipped named command or reviewed api get route; discovery alone never grants access",
    ]);
  }
  return { ...operation };
}

const SECRET_KEY = /(password|passwd|secret|token|credential|sas|authorization|accountkey)/i;
const KEY_SUFFIX = /(?:^|[a-z0-9])(key|keys)$/i;
// Which names hide which values: text under a name that contains a secret word, as in 0.1, an object
// or list under one that ends in a secret word, and a number or flag under one that ends in a
// singular secret word. Names that only describe a secret hide no object, number or flag, so
// passwordSyncEnabled, isAssignableToRole, hasSecrets and maxTokens stay visible.
const DESCRIBES_SECRET = /^(?:is|has|use|uses|require|requires|allow|enable|disable)|(?:id|ids|type|types|name|names|kind|count|enabled|required|mode|state|status|url|uri|expiration|expires|expireson|date|time|length|format|version|thumbprint)$/;
const ENDS_IN_SECRET_WORD = /(password|passwd|secret|token|credential|sas|authorization|accountkey)s?$/;
const ENDS_IN_SINGULAR_SECRET_WORD = /(password|passwd|secret|token|credential|sas|authorization|accountkey)$/;
const NAME_RULES = {
  text: (name: string) => SECRET_KEY.test(name) || KEY_SUFFIX.test(name),
  whole: (name: string) => (ENDS_IN_SECRET_WORD.test(name) || KEY_SUFFIX.test(name)) && !DESCRIBES_SECRET.test(name),
  scalar: (name: string) => (ENDS_IN_SINGULAR_SECRET_WORD.test(name) || /(?:^|[a-z0-9])key$/.test(name)) && !DESCRIBES_SECRET.test(name),
  never: () => false,
} as const;
type NameRule = keyof typeof NAME_RULES;

// A flag or null is never a secret.
function nameRuleFor(value: unknown): NameRule {
  return typeof value === "string" ? "text" : typeof value === "number" ? "scalar" : typeof value === "boolean" || value === null ? "never" : "whole";
}

// A word right before a secret word that says it is a cursor or a fact about one, as in nextToken, sync_token or has_password.
const DESCRIBING_WORDS = new Set(["next", "prev", "previous", "sync", "skip", "delta", "continuation", "page", "has", "is", "no", "use", "uses", "require", "requires", "allow", "enable", "disable"]);
const STARTS_WITH_SECRET_WORD = /^(password|passwd|secret|token|credential|sas|authorization|accountkey)s?/;

// The name as one lower-case word, without the secret words a describing word stands right before.
function undescribedName(key: string): string {
  const words = key.replace(/([a-z0-9])([A-Z])/g, "$1 $2").toLowerCase().split(/[^a-z0-9]+/).filter(Boolean);
  let name = "";
  for (let at = 0; at < words.length; at++) {
    const secretWord = DESCRIBING_WORDS.has(words[at]!) ? STARTS_WITH_SECRET_WORD.exec(words.slice(at + 1).join(""))?.[0] : undefined;
    let covered = 0, next = at + 1;
    while (secretWord !== undefined && next < words.length && covered < secretWord.length) covered += words[next++]!.length;
    if (secretWord !== undefined && covered === secretWord.length) at = next - 1;
    else name += words[at];
  }
  return name;
}
const SECRET_VALUE = [
  /AccountKey=/i,
  /SharedAccessKey/i,
  /SharedAccessSignature/i,
  /[?&]sig=/i,
  /-----BEGIN/,
];
// Outside a hosted run without a setting, text that assigns a value to sig, tempauth or a token is
// hidden too, download URLs included. The name must stand alone, so $skiptoken and next_token stay.
// A value that is exactly a placeholder, optionally quoted, is left alone.
const SECRET_ASSIGNMENT = /(?<![\w$.-])(?:sig|tempauth|(?:access_|id_|refresh_)?token)=([^&\s#;]*)/gi;
// A paging link carries Graph's own cursor, such as the token= of a drive delta link.
const SECRET_IN_PAGING_LINK = /(?<![\w$.-])(?:sig|tempauth|(?:access|id|refresh)_token)=([^&\s#;]*)/gi;

// A placeholder may sit in quotes, or before the closing quote of a quoted flag such as 'password=<placeholder>'.
function isPlaceholder(value: string): boolean {
  const bare = value.replace(/^["']/, "").replace(/["']$/, "");
  return alreadyHidden(bare);
}

function secretText(value: string, legacy: boolean, assignment = SECRET_ASSIGNMENT): boolean {
  if (SECRET_VALUE.some(pattern => pattern.test(value)) || hasJwt(value)) return true;
  if (legacy) return false;
  for (const [, assigned] of value.matchAll(assignment)) if (assigned !== "" && !isPlaceholder(assigned!)) return true;
  return false;
}

/**
 * A Graph reason placed inside a message of the tool's own, such as a refused write: the tool's own
 * credentials are always replaced, and outside showSecrets every secret-looking part is replaced in
 * place, so the rest of the reason stays readable.
 */
export function hideGraphText(text: string): string {
  const own = redactRegisteredText(text);
  if (vendorSecretMode() === "shown") return own;
  const hide = (value: string): string => (isPlaceholder(value) ? value : REDACTED);
  return own
    .replace(/-----BEGIN [A-Z0-9 ]{1,40}-----[\s\S]*?(?:-----END [A-Z0-9 ]{1,40}-----|$)/g, REDACTED)
    .replace(/\beyJ[\w-]+(\.[\w-]+\.[\w-]*)?/g, (match, rest: string | undefined) => (rest === undefined ? match : REDACTED))
    .replace(/\b((?:proxy-)?authorization[ \t]{0,8}[:=][ \t]{0,8})((?:bearer|basic|negotiate|token)[ \t]{1,8})?([^\s,;"'<>]+)/gi,
      (_match, head: string, scheme: string | undefined, value: string) => `${head}${scheme ?? ""}${hide(value)}`)
    .replace(/"([^"\\\n]{1,80})"([ \t]{0,8}:[ \t]{0,8})"((?:[^"\\\n]|\\.)*)"/g,
      (match, name: string, colon: string, value: string) => (secretKey(name) ? `"${name}"${colon}"${hide(value)}"` : match))
    .replace(/(?<![A-Za-z0-9_.-])([A-Za-z0-9_.$-]{1,80})([ \t]{0,8}=[ \t]{0,8})("(?:[^"\\\n]|\\.)*"?|'(?:[^'\\\n]|\\.)*'?|[^\s"'&;,<>]+)/g,
      (match, name: string, separator: string, value: string) => (textSecretName(name) ? `${name}${separator}${hide(value)}` : match));
}

function textSecretName(name: string): boolean {
  if (/^\$?(?:skip|delta)token$/i.test(name)) return false;
  return /^(?:sig|tempauth|pwd|sharedaccesssignature)$/i.test(name) || secretKey(name.replace(/^\$/, ""));
}

// A JWT-shaped run: `eyJ` and two dot-separated parts. Each run is matched once
// and its dots are optional, so no input makes the scan quadratic.
function hasJwt(value: string): boolean {
  for (const match of value.matchAll(/\beyJ[\w-]+(\.[\w-]+\.[\w-]*)?/g)) if (match[1] !== undefined) return true;
  return false;
}


/**
 * Whether Graph answers this request with a secret value: a new application
 * password, a Temporary Access Pass, a generated reset password, a BitLocker
 * recovery key or a device's local administrator password. Setting or
 * removing a credential without getting one back is an ordinary write.
 */
export function returnsSecret(method: string, path: string, query: Readonly<Record<string, string>> = {}): boolean {
  // A key in parentheses, recoveryKeys('k'), counts as its own segment, and a trailing $value changes nothing.
  const segments = policySegments(path).flatMap(segment => /\(\s*[^)\s]/.test(segment) ? [actionName(segment), "(key)"] : [actionName(segment)])
    .filter((segment, at, all) => at < all.length - 1 || segment !== "$value");
  const last = segments.at(-1);
  const select = Object.entries(query).filter(([key]) => key.toLowerCase() === "$select")
    .flatMap(([, value]) => value.toLowerCase().split(",").map(field => field.trim()));
  const selects = (field: string) => select.includes(field) || select.includes("*");
  if (method.toUpperCase() === "POST") return ["addpassword", "resetpassword", "temporaryaccesspassmethods"].includes(actionName(policySegments(path).at(-1) ?? ""));
  if (method.toUpperCase() !== "GET") return false;
  const under = (root: string) => segments.slice(0, root.split("/").length).join("/") === root;
  if (under("informationprotection/bitlocker/recoverykeys")) {
    return (segments.length === 5 && last === "key") || ((segments.length === 3 || segments.length === 4) && selects("key"));
  }
  if (under("directory/devicelocalcredentials")) {
    return (segments.length === 4 && last === "credentials") || ((segments.length === 2 || segments.length === 3) && selects("credentials"));
  }
  return false;
}

/**
 * Refuses a request whose answer is a secret before anything is sent, unless
 * the profile shows secrets. A hosted profile without a showSecrets setting
 * sends what 0.1 sent and hides the answer.
 */
export function assertSecretAllowed(profile: AnyProfile, method: string, path: string, query?: Readonly<Record<string, string>>): void {
  if (profile.showSecrets || keepsLegacySecrets(profile) || !returnsSecret(method, path, query)) return;
  throw new AxiError(`blocked: ${method.toUpperCase()} ${path} returns a secret, and this profile hides secrets`, "SECRETS_HIDDEN", ["Nothing was sent", SHOW_SECRETS_HINT]);
}

function secretKey(key: string, rule: NameRule = "text"): boolean {
  if (key === "customAccountResetCredentialsUrl" || key === "customForgotMyPasswordText") return false;
  const name = vendorSecretMode() === "hosted" ? key.toLowerCase().replace(/[-_]/g, "") : undescribedName(key);
  return name === "sas" || name === "authorization" || name === "contentbytes" || name === "certificatedata" || name === "temporaryaccesspass" || NAME_RULES[rule](name);
}

/**
 * The caller's own secrets in a write body: text under a credential-named field. Graph may echo one,
 * so it is hidden where a value equals it whole and as a whole word in that write's error, never
 * inside other text, never in object keys and without the notice. A hosted run keeps 0.1 output.
 */
export function callerSecrets(payload: unknown): string[] {
  if (vendorSecretMode() === "hosted") return [];
  const found: string[] = [];
  const visit = (value: unknown, key?: string) => {
    if (typeof value === "string") { if (key !== undefined && key.toLowerCase() !== "key" && secretKey(key) && value.trim() && !isPlaceholder(value)) found.push(value); }
    else if (Array.isArray(value)) value.forEach(item => visit(item, key));
    else if (value && typeof value === "object") {
      // In a {key, value} pair the key names the secret and the value holds it.
      const pair = value as { key?: unknown; value?: unknown };
      for (const [name, child] of Object.entries(value)) visit(child, name === "value" && typeof pair.key === "string" && secretKey(pair.key) ? "secret" : name);
    }
  };
  visit(payload);
  return found.sort((a, b) => b.length - a.length);
}
export function hideCallerValues(value: unknown, secrets: readonly string[]): unknown {
  if (!secrets.length) return value;
  if (typeof value === "string") return secrets.includes(value) ? REDACTED : value;
  if (Array.isArray(value)) return value.map(item => hideCallerValues(item, secrets));
  if (value && typeof value === "object") return Object.fromEntries(Object.entries(value).map(([key, child]) => [key, hideCallerValues(child, secrets)]));
  return value;
}
export function hideCallerWords(text: string, secrets: readonly string[]): string {
  for (const secret of secrets) text = text.replace(new RegExp(`(?<![\\p{L}\\p{N}])${secret.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}(?![\\p{L}\\p{N}])`, "gu"), REDACTED);
  return text;
}

// Shared redaction for reads and results: secret key names and sentinel values
// are hidden before buffering or output, following the profile's showSecrets.
// The cli finishes the marks and adds the notice for what is printed.
export function redactGraphValue(value: unknown): unknown {
  return redact(value);
}

/** Redaction for previews and the caller's own input: secret values stay hidden whatever showSecrets says. */
export function hideGraphValue(value: unknown): unknown {
  return redact(value, false, true);
}

/** Redaction for the local write journal, which is a file, so every mark is finished before it is written. */
export function redactJournalValue(value: unknown): unknown {
  return finishRedaction(redact(value)).value;
}

function isEmpty(value: unknown): boolean {
  return value === null || value === undefined || value === "" || (Array.isArray(value) && value.length === 0) ||
    (typeof value === "object" && !Array.isArray(value) && Object.keys(value).length === 0);
}

function redact(value: unknown, projectCredentials = false, preview = false): unknown {
  const mode = vendorSecretMode();
  if (mode === "shown" && !preview) return redactRegistered(value, projectCredentials);
  const legacy = mode === "hosted";
  if (typeof value === "string") return secretText(value, legacy) ? hiddenMark() : redactRegisteredText(value);
  if (Array.isArray(value)) return value.map(child => redact(child, projectCredentials, preview));
  if (value === null || typeof value !== "object") return value;
  const record = value as Record<string, unknown>;
  const pairKey = Object.keys(record).find(key => key.toLowerCase() === "key");
  const pairValue = Object.keys(record).find(key => key.toLowerCase() === "value");
  const secretPair = pairKey !== undefined && pairValue !== undefined && typeof record[pairKey] === "string" && secretKey(record[pairKey]);
  return Object.fromEntries(
    Object.entries(record).map(([key, child]) => {
      if (projectCredentials && (key === "keyCredentials" || key === "passwordCredentials")) {
        const entries = Array.isArray(child) ? child : [];
        return [key, entries.filter(entry => entry !== null && typeof entry === "object" && !Array.isArray(entry))
          .map(entry => redact(Object.fromEntries(SAFE_CREDENTIAL_FIELDS.filter(field => Object.hasOwn(entry, field)).map(field => [field, entry[field]])), true, preview))];
      }
      if (secretPair && key === pairKey) return [key, redact(child, projectCredentials, preview)];
      if (secretPair && key === pairValue) return [key, alreadyHidden(child) ? child : hiddenMark()];
      // A hosted run keeps the 0.1 rule, where a link under a secret-looking name is hidden like any text.
      if (!legacy && typeof child === "string" && /@odata\.(?:next|delta)link$/i.test(key)) return [key, secretText(child, legacy, SECRET_IN_PAGING_LINK) ? hiddenMark() : redactRegisteredText(child)];
      const sensitive = secretKey(key, legacy ? "text" : nameRuleFor(child)) || key === "phoneNumber" || key === "storageLocation";
      // A hosted run without a showSecrets setting keeps the 0.1 rule, which hid only text and two named fields.
      const wholeField = key === "clientSecret" || key === "certificateData";
      const hide = sensitive && (legacy ? typeof child === "string" || wholeField : !isEmpty(child) && (wholeField || !Array.isArray(child)));
      // In a list under a secret-looking name, scalars are hidden and records keep their own field rules.
      if (sensitive && !legacy && Array.isArray(child) && !hide) {
        return [key, child.map(item => isEmpty(item) || typeof item === "object" || typeof item === "boolean" ? redact(item, projectCredentials, preview) : alreadyHidden(item) ? item : hiddenMark())];
      }
      return [key, hide ? alreadyHidden(child) ? child : hiddenMark() : redact(child, projectCredentials, preview)];
    }),
  );
}

// showSecrets: Graph's values pass through, and only registered secrets, the
// tool's own credentials, are replaced. Credential projections still apply.
function redactRegistered(value: unknown, projectCredentials: boolean): unknown {
  if (typeof value === "string") return redactRegisteredText(value);
  if (Array.isArray(value)) return value.map(child => redactRegistered(child, projectCredentials));
  if (value === null || typeof value !== "object") return value;
  return Object.fromEntries(Object.entries(value as Record<string, unknown>).map(([key, child]) => {
    if (projectCredentials && (key === "keyCredentials" || key === "passwordCredentials")) {
      const entries = Array.isArray(child) ? child : [];
      return [key, entries.filter(entry => entry !== null && typeof entry === "object" && !Array.isArray(entry))
        .map(entry => redactRegistered(Object.fromEntries(SAFE_CREDENTIAL_FIELDS.filter(field => Object.hasOwn(entry, field)).map(field => [field, entry[field]])), true))];
    }
    return [key, redactRegistered(child, projectCredentials)];
  }));
}

function splitPath(path: string): string[] {
  return path.split("/").filter(segment => segment.length > 0);
}

function bindingName(segment: string): string | null {
  return /^\{([^{}]+)\}$/.exec(segment)?.[1] ?? null;
}

// Match an authorized path against the operation route template, extracting
// the encoded binding for each placeholder. Literals compare
// case-insensitively, matching Graph routing; bindings stay exact.
// Function-argument segments match only for allowlisted operations: the
// literal head and closing paren compare case-insensitively while the bound
// middle stays exact for the authorizeUrl comparison below.
function matchFunctionSegment(route: string, slot: string, segment: string): Record<string, string> | null {
  const binding = functionBindingFor(route);
  if (!binding || slot !== functionTemplate(binding)) return null;
  const head = `${binding.functionName}(${binding.param}=`;
  if (segment.length <= head.length + 1 || !segment.toLowerCase().startsWith(head.toLowerCase()) || !segment.endsWith(")")) return null;
  return { [binding.placeholder]: segment.slice(head.length, -1) };
}
function matchRoute(route: string, pathname: string): Record<string, string> | null {
  const template = splitPath(route);
  const actual = splitPath(pathname);
  if (template.length !== actual.length) return null;
  const params: Record<string, string> = Object.create(null);
  for (let i = 0; i < template.length; i++) {
    const slot = template[i]!;
    const segment = actual[i]!;
    const name = bindingName(slot);
    if (!name && /[{}]/.test(slot)) {
      const bound = matchFunctionSegment(route, slot, segment);
      if (!bound) return null;
      Object.assign(params, bound);
      continue;
    }
    if (name) params[name] = segment;
    else if (slot.toLowerCase() !== segment.toLowerCase()) return null;
  }
  return params;
}

// Initial sensitive-area map. Mail and file content stay denied unless the
// profile explicitly enables the area; consent and directory metadata are not
// content areas. Later slices refine this table with their reviewed contracts.
function sensitiveArea(route: string): SensitiveArea | "mail" | null {
  const segments = policySegments(route);
  if (isMailRoute(segments)) return "mail";
  if (segments.some(segment => segment === "drive" || segment === "drives" || segment === "file" || segment === "files") || segments[0] === "shares") return "files";
  return null;
}

// The one reading of a route for every rule: decoded once, lower-cased, split
// on encoded slashes, without empty segments, and with dot segments resolved
// as the URL parser resolves them before the request is sent.
function policySegments(route: string): string[] {
  let decoded: string[];
  try {
    decoded = splitPath(route).flatMap(segment => decodeURIComponent(segment).toLowerCase().split("/"));
  } catch {
    throw new AxiError("Invalid path encoding", "VALIDATION_ERROR");
  }
  const segments: string[] = [];
  for (const segment of decoded) {
    if (segment === "..") segments.pop();
    else if (segment !== "." && segment !== "") segments.push(segment);
  }
  return segments;
}

// The action a segment names: without the microsoft.graph. namespace, call
// parentheses, `;` parameters and trailing dots, commas or white space.
function actionName(segment: string): string {
  return segment.replace(/^(?:microsoft\.graph\.)+/, "").replace(/[(;].*$/, "").replace(/[.,\s]+$/, "");
}

/** Query parameters by name. A name given twice, in any letter case unless `exactCase`, is refused, so no check reads a different copy than Graph. */
export function uniqueQuery(params: Iterable<[string, string]>, fail: (key: string) => never, exactCase = false): Record<string, string> {
  const out: Record<string, string> = Object.create(null);
  const seen = new Set<string>();
  for (const [key, value] of params) {
    const name = exactCase ? key : key.toLowerCase();
    if (seen.has(name)) fail(key);
    seen.add(name);
    out[key] = value;
  }
  return out;
}

// The mailbox a raw mail route names: undefined for the signed-in user, "" when it names none.
function rawMailbox(operation: SessionOperation): string | undefined {
  const segments = policySegments(operation.path);
  if (segments[0] === "me") return undefined;
  if (segments[0] === "users" && segments[1]) return segments[1];
  return "";
}

function rawMailOperation(operation: SessionOperation): SessionOperation | undefined {
  if (operation.disposition !== "raw") return undefined;
  const segments = policySegments(operation.path);
  if (!isMailRoute(segments)) return undefined;
  const owningSlice = segments.some(segment => segment === "mailboxsettings" || segment === "outlook") ? "MAIL-04"
    : segments.includes("messages") && segments.indexOf("messages") < segments.length - 1 ? "MAIL-03" : "MAIL-01";
  return { ...operation, owningSlice };
}

function checkOperation(operation: SessionOperation): void {
  if (
    !operation ||
    typeof operation.id !== "string" ||
    typeof operation.method !== "string" ||
    typeof operation.path !== "string" ||
    !operation.path.startsWith("/") ||
    typeof operation.version !== "string" ||
    typeof operation.disposition !== "string" ||
    !(typeof operation.owningSlice === "string" || operation.owningSlice === null)
  ) {
    throw new AxiError("Graph operations must be catalogued inventory rows", "VALIDATION_ERROR", [
      "Resolve a shipped operation from the runtime index before executing it",
    ]);
  }
  const unsupported: Record<string, string[]> = {
    "/domainDnsRecords": ["mg-axi entra domain verification-dns-record list --domain <domain-id>", "mg-axi entra domain service-configuration-record list --domain <domain-id>"],
    "/directoryObjects": ["mg-axi entra directory-object show --id <object-id>", "Use the named user, group, device, application or service-principal list command"],
    "/scopedRoleMemberships": ["mg-axi entra directory-role scoped-member list --role <role-id>"],
    "/scopedRoleMemberships/{scopedRoleMembership-id}": ["mg-axi entra directory-role scoped-member show --role <role-id> --id <scoped-membership-id>"],
  };
  const alternatives = operation.disposition === "raw" ? undefined : unsupported[operation.path];
  if (alternatives) throw new AxiError(`GET ${operation.path} is not supported by Microsoft Graph v1.0`, "VALIDATION_ERROR", alternatives);
}

const UNSAFE_PARAM = /[%/?\\{}()]/;
const CONTROL = /[\s\x00-\x1f\x7f]/;

// EXT-04e: allowlisted function-argument binding. A few singleton reads are
// addressable only through a parenthesised function or alternate-key
// segment, which whole-segment placeholders cannot express. The guard binds
// those shapes only for the exact catalogue operations below, each with its
// exact function/key name, parameter name and value contract. Values arrive
// only as explicit CLI arguments, are OData-quoted (single quotes doubled)
// and then percent-encoded past the RFC3986 unreserved set, so a bound
// value can never close the quotes, the parentheses or the segment.
// Every other template keeps today's refusal byte-for-byte.
export interface FunctionArgumentBinding {
  /** Exact inventory route path this binding belongs to. */
  readonly route: string;
  /** Literal function/key name heading the segment (e.g. findTenantInformationByDomainName, or subscriptions for the alternate key). */
  readonly functionName: string;
  /** Exact OData parameter name inside the parentheses. */
  readonly param: string;
  /** Placeholder name bound from params (without braces). */
  readonly placeholder: string;
  /** Strict value contract; throws VALIDATION_ERROR before any request. */
  validate(value: string): void;
}

function checkFunctionValue(value: unknown, what: string): asserts value is string {
  if (
    typeof value !== "string" ||
    !value.length ||
    value.length > 256 ||
    /[\x00-\x1f\x7f\s]/.test(value) ||
    /[/\\?#$%]/.test(value)
  ) {
    throw new AxiError(`Invalid ${what}`, "VALIDATION_ERROR", [
      "Bind one validated identifier per function argument; control characters, whitespace, separators and reserved characters are rejected",
    ]);
  }
}

function validateDomainName(value: string): void {
  checkFunctionValue(value, "domain name");
  const labels = value.length > 253 ? [] : value.split(".");
  if (!labels.length || labels.some(label => !/^[A-Za-z0-9]([A-Za-z0-9-]{0,61}[A-Za-z0-9])?$/.test(label))) {
    throw new AxiError("Invalid domain name", "VALIDATION_ERROR", [
      "Pass a valid DNS name such as example.invalid; labels bind alphanumerics and hyphens without leading or trailing dots",
    ]);
  }
}

const GUID = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;

function validateTenantId(value: string): void {
  checkFunctionValue(value, "tenant ID");
  if (!GUID.test(value)) {
    throw new AxiError("Invalid tenant ID", "VALIDATION_ERROR", [
      "Pass the tenant GUID (8-4-4-4-12 hexadecimal digits); domain names belong on the domain-name lookup instead",
    ]);
  }
}

function validateCommerceSubscriptionId(value: string): void {
  checkFunctionValue(value, "commerce subscription ID");
  if (!/^[A-Za-z0-9_-]{1,64}$/.test(value)) {
    throw new AxiError("Invalid commerce subscription ID", "VALIDATION_ERROR", [
      "Pass the commerce-system subscription identifier (letters, digits, dash and underscore, up to 64 characters)",
    ]);
  }
}

const FUNCTION_ARGUMENT_BINDINGS: readonly FunctionArgumentBinding[] = [
  {
    route: "/tenantRelationships/findTenantInformationByDomainName(domainName='{domainName}')",
    functionName: "findTenantInformationByDomainName",
    param: "domainName",
    placeholder: "domainName",
    validate: validateDomainName,
  },
  {
    route: "/tenantRelationships/findTenantInformationByTenantId(tenantId='{tenantId}')",
    functionName: "findTenantInformationByTenantId",
    param: "tenantId",
    placeholder: "tenantId",
    validate: validateTenantId,
  },
  {
    route: "/directory/subscriptions(commerceSubscriptionId='{commerceSubscriptionId}')",
    functionName: "subscriptions",
    param: "commerceSubscriptionId",
    placeholder: "commerceSubscriptionId",
    validate: validateCommerceSubscriptionId,
  },
];

export function functionBindingFor(route: string): FunctionArgumentBinding | undefined {
  return FUNCTION_ARGUMENT_BINDINGS.find(entry => entry.route === route);
}

function functionTemplate(binding: FunctionArgumentBinding): string {
  return `${binding.functionName}(${binding.param}='{${binding.placeholder}}')`;
}

function encodeFunctionArgument(value: string): string {
  const literal = `'${value.replaceAll("'", "''")}'`;
  return encodeURIComponent(literal).replace(/[!'()*]/g, char => `%${char.charCodeAt(0).toString(16).toUpperCase()}`);
}

export function encodeGraphPathSegment(value: string): string {
  if (typeof value !== "string" || !value.length || value === "." || value === ".." || UNSAFE_PARAM.test(value) || CONTROL.test(value)) {
    throw new AxiError("Invalid path parameter", "VALIDATION_ERROR", [
      "Bind one resource identifier per placeholder; encoded separators and traversal are rejected",
    ]);
  }
  if (value.startsWith("$")) {
    throw new AxiError("OData reserved segments cannot be resource identifiers", "VALIDATION_ERROR", [
      "Bind a resource identifier that does not start with $; $count, $value and $ref are reserved route segments",
    ]);
  }
  return encodeURIComponent(value);
}

function bindFunctionSegment(route: string, segment: string, params: Record<string, string>, used: Set<string>): string | null {
  const binding = functionBindingFor(route);
  if (!binding || segment !== functionTemplate(binding)) return null;
  if (!Object.hasOwn(params, binding.placeholder)) {
    throw new AxiError(`Missing path parameter {${binding.placeholder}} for ${route}`, "VALIDATION_ERROR", [
      "Bind one resource identifier per placeholder from the catalogued route",
    ]);
  }
  used.add(binding.placeholder);
  const value = params[binding.placeholder]!;
  binding.validate(value);
  return `${binding.functionName}(${binding.param}=${encodeFunctionArgument(value)})`;
}

function buildPath(route: string, params: Record<string, string>, raw = false): string {
  if (raw) return route.slice(1);
  const used = new Set<string>();
  const path = splitPath(route)
    .map(segment => {
      const name = bindingName(segment);
      if (!name) {
        const bound = bindFunctionSegment(route, segment, params, used);
        if (bound !== null) return bound;
        if (/[{}]/.test(segment)) {
          throw new AxiError(`Unsupported path template ${route}`, "VALIDATION_ERROR", [
            "Use a catalogued route with whole-segment placeholders",
          ]);
        }
        return segment;
      }
      if (!Object.hasOwn(params, name)) {
        throw new AxiError(`Missing path parameter {${name}} for ${route}`, "VALIDATION_ERROR", [
          "Bind one resource identifier per placeholder from the catalogued route",
        ]);
      }
      used.add(name);
      const value = params[name]!;
      return encodeGraphPathSegment(value);
    })
    .join("/");
  const extra = Object.keys(params).find(name => !used.has(name) && splitPath(route).every(segment => bindingName(segment) !== name));
  if (extra) throw new AxiError(`Unknown path parameter {${extra}} for ${route}`, "VALIDATION_ERROR", ["Bind only the placeholders in the catalogued route"]);
  return path;
}

function checkQueryEntry(key: string, value: string, raw = false): void {
  if (!raw && !ALLOWED_KEYS.has(key)) {
    throw new AxiError(`Unsupported query key ${key}`, "VALIDATION_ERROR", [
      `Supported query keys: ${ALLOWED_QUERY_KEYS.join(", ")}`,
    ]);
  }
  if (!key || /[\x00-\x1f\x7f]/.test(key) || typeof value !== "string" || !value.length || (!raw && value.length > MAX_QUERY_VALUE) || /[\x00-\x1f\x7f]/.test(value)) {
    throw new AxiError(`Invalid query value for ${key}`, "VALIDATION_ERROR", ["Keep query values short printable strings"]);
  }
}

function buildQuery(query: Record<string, string>, raw = false): string {
  const pairs = Object.entries(query).map(([key, value]) => {
    checkQueryEntry(key, value, raw);
    return `${encodeURIComponent(key)}=${encodeURIComponent(value)}`;
  });
  pairs.sort();
  return pairs.length ? `?${pairs.join("&")}` : "";
}

function denied(operation: SessionOperation, reason: string): AxiError {
  return new AxiError(`Graph continuation for ${operation.id} is denied: ${reason}`, "POLICY_DENIED", [
    "Redirects and continuations re-authorize as the same catalogued operation before credentials are attached",
    `Expected route ${operation.path} on https://${GRAPH_HOST}/${operation.version} with the bound resource and supported query keys`,
  ]);
}

// Re-authorize a redirect or nextLink target as the same catalogued operation:
// same commercial host, same version, same route template, identical bound
// resource values and only allowed query keys. Returns the canonical URL.
// CORE-02 reuses this when following @odata.nextLink pages.
export function authorizeUrl(operation: SessionOperation, params: Record<string, string>, raw: string, base?: string, consistencyLevel?: "eventual", expandable: ExpandableAreas = NO_AREA): string {
  let url: URL;
  try {
    url = new URL(raw, base ?? `https://${GRAPH_HOST}/${operation.version}/`);
  } catch {
    throw denied(operation, "the target is not a parsable URL");
  }
  if (url.protocol !== "https:" || url.hostname.toLowerCase() !== GRAPH_HOST || url.port || url.username || url.password) {
    throw denied(operation, "the target leaves the commercial Graph host");
  }
  const prefix = `/${operation.version}/`;
  if (!url.pathname.startsWith(prefix)) throw denied(operation, `the target leaves version ${operation.version}`);
  const bindings = operation.disposition === "raw"
    ? (url.pathname === new URL(`https://${GRAPH_HOST}/${operation.version}${operation.path}`).pathname ? {} : null)
    : matchRoute(operation.path, url.pathname.slice(prefix.length));
  if (!bindings) throw denied(operation, `the target leaves the catalogued route ${operation.path}`);
  const functionBinding = functionBindingFor(operation.path);
  for (const [name, actual] of Object.entries(bindings)) {
    const expected = params[name];
    if (typeof expected !== "string") {
      throw denied(operation, `the target changes the bound resource {${name}}`);
    }
    const binding = functionBinding?.placeholder === name ? functionBinding : undefined;
    if (binding) binding.validate(expected);
    const encoded = binding ? encodeFunctionArgument(expected) : encodeGraphPathSegment(expected);
    if (actual.toLowerCase() !== encoded.toLowerCase()) {
      throw denied(operation, `the target changes the bound resource {${name}}`);
    }
  }
  if (operation.disposition === "raw") {
    checkQueryContext(Object.fromEntries(url.searchParams), consistencyLevel, isMailOperation(operation), true, expandable);
    url.hash = "";
    return url.toString();
  }
  const queryKeys = new Set<string>();
  for (const [key, value] of url.searchParams) {
    if (queryKeys.has(key)) throw denied(operation, `the target repeats query ${key}`);
    queryKeys.add(key);
    if (isMailOperation(operation) && key === "$skip" && /^\d+$/.test(value)) continue;
    try {
      checkQueryEntry(key, value);
    } catch {
      throw denied(operation, `the target carries unsupported query ${key}`);
    }
  }
  checkQueryContext(Object.fromEntries(url.searchParams), consistencyLevel, isMailOperation(operation), false, expandable);
  url.hash = "";
  return url.toString();
}

function header(headers: Record<string, string>, name: string): string | undefined {
  for (const [key, value] of Object.entries(headers)) if (key.toLowerCase() === name.toLowerCase()) return value;
  return undefined;
}

function faultBody(body: string): string {
  if (!body) return "";
  try {
    const parsed = redact(JSON.parse(body)) as { error?: { code?: unknown; message?: unknown } };
    const code = typeof parsed?.error?.code === "string" ? parsed.error.code : null;
    const message = typeof parsed?.error?.message === "string" ? parsed.error.message.slice(0, 300) : "";
    if (!code && !message) return "";
    return `: graph${code ? ` ${code}` : ""}${message ? ` ${message}` : ""}`;
  } catch {
    return "";
  }
}

// $expand reaches mail or file relationships only when the profile enables
// that area; Graph then decides with the token's scopes. A hosted run keeps
// the 0.1 rule, where no profile setting enables either.
type ExpandArea = "mail" | "files";
type ExpandableAreas = Readonly<{ areas: ReadonlySet<ExpandArea>; refuse(area: ExpandArea, raw: boolean): AxiError }>;
const expandWith = (...areas: ExpandArea[]): ExpandableAreas => ({ areas: new Set(areas),
  refuse: area => new AxiError(`Expanding ${area} relationships needs the ${area} area enabled for this profile`, "POLICY_DENIED", [expandHelp(area)]) });
const EVERY_AREA = expandWith("mail", "files");
const NO_AREA = expandWith();
const HOSTED_AREAS: ExpandableAreas = { areas: new Set(),
  refuse: (_area, raw) => new AxiError("Sensitive relationships cannot be expanded", "POLICY_DENIED", raw ? [] : ["Mail and file content stay disabled for this profile"]) };
function expandableAreas(profile: AnyProfile): ExpandableAreas {
  return forRun(profile, { hosted: HOSTED_AREAS,
    standalone: expandWith(...(profile.enabledPacks.includes("mail") ? ["mail" as const] : []), ...(profile.sensitiveAreas.includes("files") ? ["files" as const] : [])) });
}

function checkQueryContext(query: Record<string, string>, consistencyLevel: "eventual" | undefined, mail: boolean, raw: boolean, expandable: ExpandableAreas): void {
  if (consistencyLevel !== undefined && consistencyLevel !== "eventual") {
    throw new AxiError(`Unsupported consistency ${consistencyLevel}`, "VALIDATION_ERROR", [
      "Advanced queries use ConsistencyLevel eventual or no header",
    ]);
  }
  const needsEventual = (!mail && Object.hasOwn(query, "$search")) || String(query["$count"] ?? "").toLowerCase() === "true";
  if (Object.hasOwn(query, "$expand")) {
    if (needsEventual && !raw) {
      throw new AxiError("Advanced queries cannot use $expand", "VALIDATION_ERROR", ["Use $expand separately from $search and $count=true"]);
    }
    if (raw) {
      const identifiers = query["$expand"]!.replace(/'(?:''|[^'])*'/g, "").replace(/%([0-9a-f]{2})/gi, (_match, hex: string) => String.fromCharCode(parseInt(hex, 16))).match(/[a-zA-Z][a-zA-Z0-9.]*/g) ?? [];
      const area = identifiers.map(identifier => sensitiveArea(identifier)).find(found => found !== null && !expandable.areas.has(found));
      if (area) throw expandable.refuse(area, true);
    } else for (const relationship of query["$expand"]!.split(",")) {
      const path = relationship.trim();
      if (!/^[a-zA-Z][a-zA-Z0-9]*(\/[a-zA-Z][a-zA-Z0-9]*)*$/.test(path)) {
        throw new AxiError("Unsupported $expand relationship", "VALIDATION_ERROR", ["Expand explicit relationship paths without nested query options"]);
      }
      const area = sensitiveArea(path);
      if (area && !expandable.areas.has(area)) throw expandable.refuse(area, false);
    }
  }
  if (needsEventual && consistencyLevel !== "eventual") {
    throw new AxiError("Advanced query needs ConsistencyLevel eventual", "VALIDATION_ERROR", [
      "Pass consistencyLevel eventual with $search or $count=true; unsupported combinations fail before credentials",
    ]);
  }
}

function expandHelp(area: "mail" | "files"): string {
  return area === "mail" ? "An administrator adds \"mail\" to the profile's enabledPacks; Graph then checks the token's mail scope"
    : "An administrator adds \"files\" to the profile's sensitiveAreas; Graph then checks the token's file scope";
}

function checkLimit(limit: number | undefined): void {
  if (limit !== undefined && (!Number.isSafeInteger(limit) || limit <= 0)) {
    throw new AxiError(`Invalid row limit ${limit}`, "VALIDATION_ERROR", ["Pass a positive safe integer limit; the remainder of a fetched page is buffered, never discarded"]);
  }
}

function checkBudget(budget: CollectionBudget | undefined): { maxRequests: number; maxBytes: number; deadlineMs: number } {
  const maxRequests = budget?.maxRequests ?? DEFAULT_MAX_REQUESTS;
  const maxBytes = budget?.maxBytes ?? DEFAULT_MAX_BYTES;
  const deadlineMs = budget?.deadlineMs ?? DEFAULT_DEADLINE_MS;
  for (const [name, value] of [["maxRequests", maxRequests], ["maxBytes", maxBytes], ["deadlineMs", deadlineMs]] as const) {
    if (!Number.isSafeInteger(value) || value <= 0) throw new AxiError(`Invalid budget ${name} ${value}`, "VALIDATION_ERROR", ["Declare positive request/byte/deadline ceilings"]);
  }
  return { maxRequests, maxBytes, deadlineMs };
}

// Retry-After is seconds or an HTTP date; absent or unparseable means the
// caller decides (bounded backoff). Dates resolve through the fake clock.
function parseRetryAfter(raw: string | undefined, now: number): number | undefined {
  if (!raw) return undefined;
  const text = raw.trim();
  if (!text) return undefined;
  const seconds = Number(text);
  if (Number.isFinite(seconds)) return Math.max(0, seconds) * 1000;
  const at = Date.parse(text);
  if (Number.isNaN(at)) return undefined;
  return Math.max(0, at - now);
}

function backoffMs(attempt: number): number {
  return Math.min(1000 * 2 ** attempt, MAX_RETRY_AFTER_MS);
}

function digestUrl(url: string): string {
  return createHash("sha256").update(url).digest("hex").slice(0, 16);
}

class DeadlineExceeded extends Error {}

async function beforeDeadline<T>(action: (signal: AbortSignal) => Promise<T>, clock: Clock, deadline: number, callerSignal?: AbortSignal): Promise<T> {
  callerSignal?.throwIfAborted();
  const remaining = deadline - clock.now();
  if (remaining <= 0) throw new DeadlineExceeded();
  const controller = new AbortController();
  const timer = new AbortController();
  const signal = callerSignal ? AbortSignal.any([callerSignal, controller.signal]) : controller.signal;
  let onAbort: () => void;
  const aborted = new Promise<never>((_, reject) => {
    onAbort = () => reject(signal.reason);
    signal.addEventListener("abort", onAbort, { once: true });
  });
  const timeout = clock.sleep(remaining, timer.signal).then(() => {
    controller.abort(new DeadlineExceeded());
    throw signal.reason;
  });
  try {
    const result = await Promise.race([Promise.resolve().then(() => {
      signal.throwIfAborted();
      return action(signal);
    }), timeout, aborted]);
    signal.throwIfAborted();
    if (clock.now() >= deadline) throw new DeadlineExceeded();
    return result;
  } finally {
    timer.abort();
    signal.removeEventListener("abort", onAbort!);
  }
}

function bodyBytes(body: string): number {
  return Buffer.byteLength(body, "utf8");
}

interface CursorState {
  metadata?: Record<string, unknown>;
  singleResource?: boolean;
  searchRows?: number;
  next?: string;
  buffered: unknown[];
  seen: string[];
  query: Record<string, string>;
  consistencyLevel?: "eventual";
  context: string;
  identity: string | null;
  // Last known server total, so a resumed read keeps a known total even
  // when later pages carry no count of their own. Absent on cursors
  // issued before totals were captured, which resume as unknown.
  total: number | null;
}

function encodeCursor(operation: SessionOperation, state: CursorState): string {
  // A cursor outlives this process, so it carries finished markers and the rows that had a hidden value.
  const rows = state.buffered.map(row => finishRedaction(row));
  const hiddenRows = rows.flatMap((row, index) => row.hidden ? [index] : []);
  const payload = { v: 3, op: operation.id, next: state.next ?? null, buffered: rows.map(row => row.value), ...(hiddenRows.length ? { hiddenRows } : {}), seen: state.seen.slice(-MAX_SEEN), query: state.query, consistencyLevel: state.consistencyLevel ?? null, context: state.context, identity: state.identity, total: state.total, searchRows: state.searchRows, singleResource: state.singleResource, metadata: finishRedaction(state.metadata).value };
  return Buffer.from(JSON.stringify(payload), "utf8").toString("base64url");
}

function decodeCursor(operation: SessionOperation, cursor: string, expandable: ExpandableAreas): CursorState {
  if (Buffer.byteLength(cursor, "utf8") > MAX_CURSOR_BYTES) {
    throw new AxiError(`Collection cursor exceeds ${MAX_CURSOR_BYTES} bytes`, "VALIDATION_ERROR", ["Use a cursor within the supported size ceiling"]);
  }
  let payload: unknown;
  try {
    payload = JSON.parse(Buffer.from(cursor, "base64url").toString("utf8"));
  } catch {
    throw new AxiError("Invalid collection cursor", "VALIDATION_ERROR", ["Resume with the cursor from a partial result of the same operation"]);
  }
  const record = payload as { v?: unknown; op?: unknown; next?: unknown; buffered?: unknown; hiddenRows?: unknown; seen?: unknown; query?: unknown; consistencyLevel?: unknown; context?: unknown; identity?: unknown; total?: unknown; searchRows?: unknown; singleResource?: unknown; metadata?: unknown };
  if (!record || typeof record !== "object" || record.v !== 3 || record.op !== operation.id || !(record.next === null || typeof record.next === "string") || !Array.isArray(record.buffered) || !Array.isArray(record.seen) || !record.query || typeof record.query !== "object" || Array.isArray(record.query) || !(record.consistencyLevel === null || record.consistencyLevel === "eventual") || typeof record.context !== "string" || !/^[0-9a-f]{64}$/.test(record.context) || !(record.identity === null || (typeof record.identity === "string" && /^[0-9a-f]{64}$/.test(record.identity)))) {
    throw new AxiError("Invalid collection cursor", "VALIDATION_ERROR", ["Resume with the cursor from a partial result of the same operation"]);
  }
  if (record.seen.length > MAX_SEEN || record.seen.some(entry => typeof entry !== "string" || !/^[0-9a-f]{16}$/.test(entry))) {
    throw new AxiError("Invalid collection cursor", "VALIDATION_ERROR", ["Resume with the cursor from a partial result of the same operation"]);
  }
  if (record.buffered.length > 5000) throw new AxiError("Invalid collection cursor", "VALIDATION_ERROR", ["The cursor buffers at most one fetched page"]);
  const buffered = record.buffered;
  const hiddenRows = record.hiddenRows ?? [];
  if (!Array.isArray(hiddenRows) || hiddenRows.some(index => !Number.isSafeInteger(index) || index < 0 || index >= buffered.length)) throw new AxiError("Invalid collection cursor", "VALIDATION_ERROR");
  if (record.singleResource !== undefined && typeof record.singleResource !== "boolean") throw new AxiError("Invalid collection cursor", "VALIDATION_ERROR");
  if (record.metadata !== undefined && (!record.metadata || typeof record.metadata !== "object" || Array.isArray(record.metadata))) throw new AxiError("Invalid collection cursor", "VALIDATION_ERROR");
  const total = record.total === undefined ? null : record.total;
  if (!(total === null || (typeof total === "number" && Number.isSafeInteger(total) && total >= 0))) {
    throw new AxiError("Invalid collection cursor", "VALIDATION_ERROR", ["Resume with the cursor from a partial result of the same operation"]);
  }
  if (record.identity === null && (record.buffered.length > 0 || record.seen.length > 0)) throw new AxiError("Invalid collection cursor", "VALIDATION_ERROR", ["Fetched rows and consumed pages require a bound credential identity"]);
  const query = record.query as Record<string, string>;
  const consistencyLevel = record.consistencyLevel ?? undefined;
  buildQuery(query, operation.disposition === "raw");
  // collect re-checks a resumed query against the profile before sending.
  checkQueryContext(query, consistencyLevel, isMailOperation(operation), operation.disposition === "raw", expandable);
  if (record.searchRows !== undefined && (typeof record.searchRows !== "number" || !Number.isSafeInteger(record.searchRows) || record.searchRows < 0 || record.searchRows >= 1000)) throw new AxiError("Invalid search cursor count", "VALIDATION_ERROR");
  return { next: record.next ?? undefined, buffered: buffered.map((row, index) => {
    const shown = redact(row, operation.disposition !== "raw");
    return hiddenRows.includes(index) ? hideAgain(shown) : shown;
  }), seen: [...record.seen], query, consistencyLevel, context: record.context, identity: record.identity, total, searchRows: record.searchRows as number | undefined, singleResource: record.singleResource as boolean | undefined, metadata: redact(record.metadata) as Record<string, unknown> | undefined };
}

function nextLinkOf(body: unknown): string | undefined {
  if (!body || typeof body !== "object" || Array.isArray(body)) return undefined;
  const value = (body as Record<string, unknown>)["@odata.nextLink"];
  return typeof value === "string" && value ? value : undefined;
}

// The total Graph already supplies on collection pages when the query
// carries $count=true. Only a valid non-negative integer becomes a total;
// anything else stays unknown rather than failing the read or inventing
// a number.
function countOf(body: unknown): number | null {
  if (!body || typeof body !== "object" || Array.isArray(body)) return null;
  const count = (body as Record<string, unknown>)["@odata.count"];
  return typeof count === "number" && Number.isSafeInteger(count) && count >= 0 ? count : null;
}

function isCollectionEnvelope(body: unknown): boolean {
  if (!body || typeof body !== "object" || Array.isArray(body)) return false;
  const record = body as Record<string, unknown>;
  if (!Array.isArray(record.value) || Object.hasOwn(record, "id") || (typeof record["@odata.context"] === "string" && record["@odata.context"].endsWith("/$entity"))) return false;
  return Object.keys(record).every(key => key === "value" || key.startsWith("@odata."))
    || ["@odata.nextLink", "@odata.deltaLink", "@odata.count"].some(key => Object.hasOwn(record, key));
}

function valuesOf(operation: SessionOperation, response: TransportResponse, body: unknown): unknown[] {
  if (!body || typeof body !== "object" || Array.isArray(body) || !Object.hasOwn(body, "value")) {
    throw new ResponseShapeError(`Graph returned a malformed collection body for ${operation.id}`, operation, response, body, [{ path: ["value"], expected: "array" }]);
  }
  const value = (body as { value?: unknown }).value;
  if (!Array.isArray(value)) throw new ResponseShapeError(`Graph returned a malformed collection body for ${operation.id}`, operation, response, body, [{ path: ["value"], expected: "array" }]);
  return value;
}

function decodeReadBody(operation: SessionOperation, response: TransportResponse, rawDigest?: RawDigest): unknown {
  if (!response.body) throw new ResponseShapeError(`Graph returned an empty success body for ${operation.id}`, operation, response);
  let body: ReadonlyJson;
  try {
    body = JSON.parse(response.body) as ReadonlyJson;
  } catch {
    throw new ResponseShapeError(`Graph returned a non-JSON success body for ${operation.id}`, operation, response);
  }
  if (rawDigest) {
    // A failing pick may quote the raw body, so its error never leaves here.
    try {
      rawDigest.value = createHash("sha256").update(JSON.stringify(rawDigest.of(body)) ?? "").digest("hex");
    } catch {
      throw new ResponseShapeError(`Graph returned a success body for ${operation.id} without the reviewed fields`, operation, response);
    }
  }
  return redact(body, operation.disposition !== "raw");
}

export class GraphSession {
  constructor(
    private deps: {
      delegated: DelegatedAuth;
      application: ApplicationAuth;
      transport: GraphTransport;
    },
    private files = new PrivateFiles(),
  ) {}

  /** Checks every request of a raw $batch and returns the mailbox each mail request names, "me" for the signed-in user. */
  authorizeBatch(profile: AnyProfile, version: string, payload: unknown, scopes: string[] | undefined): string[] {
    const requests = (payload as { requests?: unknown } | null)?.requests;
    if (!Array.isArray(requests) || requests.length < 1 || requests.length > 20) throw new AxiError("Invalid batch requests", "POLICY_DENIED");
    const ids = new Set<string>();
    const mailboxes: string[] = [];
    for (const request of requests) {
      if (!request || typeof request !== "object" || typeof request.id !== "string" || !request.id || ids.has(request.id.toLowerCase())
        || typeof request.method !== "string" || !["GET", "POST", "PUT", "PATCH", "DELETE"].includes(request.method)
        || typeof request.url !== "string" || !request.url.startsWith("/") || request.url.startsWith("//") || request.url.includes("#")
        || (request.headers && (typeof request.headers !== "object" || Array.isArray(request.headers) || Object.keys(request.headers).some(key => /^(authorization|host)$/i.test(key))))) {
        throw new AxiError("Invalid batch request", "POLICY_DENIED");
      }
      ids.add(request.id.toLowerCase());
      const [path, ...queryParts] = request.url.split("?");
      if (queryParts.length > 1) throw new AxiError("Invalid batch query", "POLICY_DENIED");
      let operation: SessionOperation;
      try {
        operation = sessionOperation({ operation: rawReadOperation(version, path!), raw: true });
        if (policySegments(path!).includes("$batch")) throw new AxiError("Nested batches are unsupported", "POLICY_DENIED");
        const params = new URLSearchParams(queryParts[0] ?? "");
        // A hosted run keeps the 0.1 rule, which sent a name given twice.
        const query = isHosted(profile) ? Object.fromEntries(params) : uniqueQuery(params, key => { throw new AxiError(`Duplicate batch query key ${key}`, "POLICY_DENIED"); });
        checkQueryContext(query, request.headers && header(request.headers, "ConsistencyLevel") === "eventual" ? "eventual" : undefined, isMailOperation(operation), true, expandableAreas(profile));
        this.authorizePolicy(profile, operation);
        if (isMailOperation(operation)) {
          if (request.method === "GET") checkMailScopes(profile, scopes, operation);
          else refuseSharedMailScopes(profile, scopes);
          mailboxes.push(rawMailbox(operation) ?? "me");
        }
        assertSecretAllowed(profile, request.method, path!, query);
      } catch (error) {
        if (error instanceof AxiError && error.code === "SECRETS_HIDDEN") throw error;
        throw new AxiError(error instanceof Error ? error.message : "Batch request denied", "POLICY_DENIED");
      }
    }
    return mailboxes;
  }

  authorizeRawWrite(profile: AnyProfile, version: string, path: string, scopes: string[] | undefined): void {
    const operation = rawReadOperation(version, path);
    const validated = validateProfile(profile, this.files);
    const checked = sessionOperation({ operation, raw: true });
    const segments = policySegments(checked.path);
    this.authorizePolicy(validated, checked, segments.length === 1 && segments[0] === "$batch");
    if (validated.mode === "delegated" && (!scopes?.length || scopes.some(scope => !scope.startsWith(`https://${GRAPH_HOST}/`)))) throw new AxiError("Raw writes need explicit Graph scopes", "VALIDATION_ERROR");
    if (validated.mode === "application" && scopes !== undefined) throw new AxiError("Application profiles cannot specify delegated scopes", "VALIDATION_ERROR");
  }

  async rawWrite(args: { profile: AnyProfile; method: import("./mutations.js").MutationMethod; version: string; path: string; query?: string; payload?: unknown; scopes?: string[]; transport: import("./mutations.js").MutationTransport }): Promise<import("./mutations.js").RawMutationResult> {
    const { sendRawMutation } = await import("./mutations.js");
    return sendRawMutation({ profile: args.profile, delegated: this.deps.delegated, application: this.deps.application, transport: args.transport, files: this.files, scopes: args.scopes, request: { method: args.method, version: args.version, path: `/${args.version}${args.path}`, query: args.query, payload: args.payload } });
  }

  cursorQuery(operation: SessionOperation, cursor: string): Readonly<Record<string, string>> {
    checkOperation(operation);
    return decodeCursor(operation, cursor, EVERY_AREA).query;
  }

  async execute(args: ExecuteArgs): Promise<unknown> {
    if (args.rawDigest) args.rawDigest.value = undefined;
    checkOperation(args.operation);
    const operation = sessionOperation(args);
    const profile = validateProfile(args.profile, this.files);
    this.authorizePolicy(profile, operation);
    const rawMail = rawMailOperation(operation);
    if (isMailOperation(operation)) checkMailScopes(profile, args.scopes, operation);
    if (args.mailBodyType !== undefined && (operation.owningSlice !== "MAIL-03" || !["text", "html"].includes(args.mailBodyType))) throw new AxiError("Body format is only supported for message show", "VALIDATION_ERROR");
    if (operation.id === HUNTING_OPERATION) {
      if (!args.hunting || args.query || args.params || args.scalar || args.consistencyLevel) {
        throw new AxiError("Hunting requires a validated bounded KQL request", "VALIDATION_ERROR", ["mg-axi security hunting query --help"]);
      }
      const body = JSON.stringify(await huntingRequest(profile, args.hunting.query, args.hunting.timespan, args.hunting.limit));
      const scopes = profile.mode === "delegated" ? this.readScopes(profile, args.scopes) : this.applicationScopes(args.scopes);
      if (profile.mode === "delegated" && (scopes?.length !== 1 || scopes[0] !== HUNTING_SCOPE)) {
        throw new AxiError("Hunting requires ThreatHunting.Read.All", "VALIDATION_ERROR", ["Grant admin consent for ThreatHunting.Read.All"]);
      }
      const clock = args.clock ?? systemClock;
      const deadline = clock.now() + DEFAULT_DEADLINE_MS;
      let response: TransportResponse;
      try {
        response = await beforeDeadline(async signal => {
          const credential = profile.mode === "delegated"
            ? await this.deps.delegated.credential(profile, scopes!)
            : await this.deps.application.credential(profile, scopes);
          return this.deps.transport({ method: "POST", url: `https://${GRAPH_HOST}/v1.0/security/runHuntingQuery`,
            headers: { Authorization: `Bearer ${credential.token}`, Accept: "application/json", "Content-Type": "application/json; charset=utf-8", "client-request-id": randomUUID() },
            body, signal });
        }, clock, deadline, args.signal);
      } catch (error) {
        args.signal?.throwIfAborted();
        if (error instanceof AxiError) throw error;
        throw new AxiError("Hunting request failed or exceeded the 30-second deadline", "GRAPH_ERROR", ["Narrow the query and time window before retrying"]);
      }
      if (bodyBytes(response.body) > DEFAULT_MAX_BYTES) throw new AxiError("Hunting response exceeds the 5 MB client budget", "GRAPH_ERROR", ["Reduce --limit or project fewer columns"]);
      // No redirect or retry can replay a query body to another destination.
      return this.translate(operation, response);
    }
    if (args.hunting) throw new AxiError("Hunting input is only allowed for the reviewed hunting action", "VALIDATION_ERROR");
    const query = args.query ?? {};
    assertSecretAllowed(profile, operation.method, operation.path, query);
    checkQueryContext(query, args.consistencyLevel, isMailOperation(operation), operation.disposition === "raw", expandableAreas(profile));
    const params = args.params ?? {};
    const url = `https://${GRAPH_HOST}/${operation.version}/${buildPath(operation.path, params, args.raw)}${buildQuery(query, args.raw)}`;
    const clock = args.clock ?? systemClock;
    const signal = args.signal;
    const deadline = clock.now() + DEFAULT_DEADLINE_MS;
    let token: string;
    try {
      token = await beforeDeadline(async () => {
        const credential = profile.mode === "delegated"
          ? await this.deps.delegated.credential(profile, this.scopesFor(profile, args))
          : await this.deps.application.credential(profile, this.applicationScopes(args.scopes));
        if (isMailOperation(operation)) checkMailCredential(profile, credential, rawMail ? rawMailbox(operation) : params["user-id"]);
        return credential.token;
      }, clock, deadline, signal);
    } catch (error) {
      signal?.throwIfAborted();
      if (error instanceof DeadlineExceeded) throw new AxiError(`Graph deadline for ${operation.id} is exceeded`, "GRAPH_ERROR", ["Narrow the query before retrying"]);
      throw error;
    }
    return this.send(operation, params, url, token, { signal, clock, deadline, consistencyLevel: args.consistencyLevel, scalar: args.scalar, mailBodyType: args.mailBodyType, usage: args.usage, rawDigest: args.rawDigest, expandable: expandableAreas(profile) });
  }

  // CORE-02: follow @odata.nextLink continuations through the same
  // operation re-authorization and shared success redaction. Row caps never
  // discard fetched rows: overflow stays buffered in the opaque cursor.
  // Request/byte/deadline ceilings and continuation cycles end as truthful
  // partial results (complete:false), never as complete. Throttle waits and
  // deadlines resolve through the fake clock; signal aborts between
  // requests and while waiting.
  async collect(args: CollectArgs): Promise<CollectionResult> {
    checkOperation(args.operation);
    if (args.operation.method !== "GET" || args.operation.id === HUNTING_OPERATION) {
      throw new AxiError("Graph collections require GET; hunting uses a bounded single response without a cursor", "VALIDATION_ERROR", ["mg-axi security hunting query --help"]);
    }
    const operation = sessionOperation(args);
    const profile = validateProfile(args.profile, this.files);
    this.authorizePolicy(profile, operation);
    const rawMail = rawMailOperation(operation);
    if (isMailOperation(operation)) checkMailScopes(profile, args.scopes, operation);
    checkLimit(args.limit);
    const budget = checkBudget(args.budget);
    if (args.cursor !== undefined && (typeof args.cursor !== "string" || !args.cursor)) {
      throw new AxiError("Invalid collection cursor", "VALIDATION_ERROR", ["Resume with the cursor from a partial result of the same operation"]);
    }
    const resumed = args.cursor === undefined ? undefined : decodeCursor(operation, args.cursor, expandableAreas(profile));
    if (isMailOperation(operation) && resumed?.buffered.length) throw new AxiError("Mail cursors cannot contain buffered rows", "VALIDATION_ERROR");
    const query = { ...resumed?.query, ...args.query };
    assertSecretAllowed(profile, operation.method, operation.path, query);
    if (rawMail && query.$top === undefined) query.$top = String(args.limit ?? 100);
    if (isMailOperation(operation) && query.$top !== undefined) {
      if (!/^[1-9]\d*$/.test(query.$top)) throw new AxiError("Invalid mail page size", "VALIDATION_ERROR");
      checkLimit(Number(query.$top));
    }
    const consistencyLevel = args.consistencyLevel ?? resumed?.consistencyLevel;
    checkQueryContext(query, consistencyLevel, isMailOperation(operation), operation.disposition === "raw", expandableAreas(profile));
    if (resumed && ((args.query !== undefined && buildQuery(query, args.raw) !== buildQuery(resumed.query, args.raw)) || (args.consistencyLevel !== undefined && args.consistencyLevel !== resumed.consistencyLevel))) {
      throw new AxiError("Resume arguments conflict with collection cursor context", "VALIDATION_ERROR", ["Resume with the cursor's original query and consistency level, or omit those arguments"]);
    }
    const params = args.params ?? {};
    const clock = args.clock ?? systemClock;
    const signal = args.signal;
    const path = buildPath(operation.path, params, args.raw);
    const context = createHash("sha256").update(JSON.stringify([
      path, profileName(profile), profile.mode, profile.tenantId.toLowerCase(), profile.clientId.toLowerCase(), profile.cloud,
      profile.mode === "delegated" ? profile.token : profile.auth === "certificate" ? [profile.privateKey, profile.thumbprintSha256] : profile.auth === "client-secret" ? profile.clientSecret : profile.token, [...new Set(args.scopes ?? [])].sort(),
    ])).digest("hex");
    if (resumed && resumed.context !== context) throw new AxiError("Collection cursor resource or authentication context does not match", "VALIDATION_ERROR", ["Resume under the original resource bindings, profile identity, credential reference and scopes"]);
    const startUrl = `https://${GRAPH_HOST}/${operation.version}/${path}${buildQuery(query, args.raw)}`;
    const resumeUrl = resumed?.next === undefined ? undefined : authorizeUrl(operation, params, resumed.next, undefined, consistencyLevel, expandableAreas(profile));
    const deadline = clock.now() + budget.deadlineMs;
    let pending: unknown[] = resumed ? [...resumed.buffered] : [];
    let current: string | undefined = resumed ? resumeUrl : startUrl;
    const seenList: string[] = resumed ? [...resumed.seen] : [];
    const seen = new Set(seenList);
    const remember = (url: string): void => {
      const key = digestUrl(url);
      if (seen.has(key)) return;
      seen.add(key);
      seenList.push(key);
      if (seenList.length > MAX_SEEN) {
        for (const dropped of seenList.splice(0, seenList.length - MAX_SEEN)) seen.delete(dropped);
      }
    };
    const results: unknown[] = [];
    const mailSearch = isMailOperation(operation) && query.$search !== undefined;
    const searchRows = resumed?.searchRows ?? 0;
    let requests = 0;
    let bytes = 0;
    let identity = resumed?.identity ?? null;
    // First known server total wins across pages and resumes; later pages
    // repeat the same query total, so disagreement keeps the first.
    let total: number | null = resumed?.total ?? null;
    let singleResource = resumed?.singleResource ?? false;
    let metadata = resumed?.metadata ?? {};
    if (operation.disposition === "raw") delete metadata["@odata.nextLink"];
    const partial = (reason: string, next: string | undefined, buffered: unknown[]): CollectionResult => ({
      value: results,
      query,
      complete: false,
      reason,
      cursor: encodeCursor(operation, { next, buffered, seen: [...seenList], query, consistencyLevel, context, identity, total, singleResource, metadata, ...(mailSearch ? { searchRows: searchRows + results.length } : {}) }),
      requests,
      bytes,
      total,
      singleResource,
      metadata,
    });
    let token: string;
    try {
      const credential = await beforeDeadline(async () => profile.mode === "delegated"
        ? this.deps.delegated.credential(profile, this.scopesFor(profile, args))
        : this.deps.application.credential(profile, this.applicationScopes(args.scopes)), clock, deadline, signal);
      if (isMailOperation(operation)) checkMailCredential(profile, credential, rawMail ? rawMailbox(operation) : params["user-id"]);
      const acquiredIdentity = createHash("sha256").update(JSON.stringify([
        profile.mode, credential.tenantId.toLowerCase(), credential.clientId.toLowerCase(),
        profile.mode === "delegated" && "accountId" in credential ? credential.accountId : null,
      ])).digest("hex");
      if (identity !== null && identity !== acquiredIdentity) throw new AxiError("Collection cursor credential identity does not match", "VALIDATION_ERROR", ["Resume with the original delegated account or application identity"]);
      identity = acquiredIdentity;
      token = credential.token;
    } catch (error) {
      signal?.throwIfAborted();
      if (error instanceof DeadlineExceeded) return partial("deadline exceeded", current, pending);
      throw error;
    }
    const headersFor = (): Record<string, string> => ({
      Authorization: `Bearer ${token}`,
      Accept: "application/json",
      "Accept-Language": "en-US",
      "client-request-id": randomUUID(),
      ...(consistencyLevel === "eventual" ? { ConsistencyLevel: "eventual" } : {}),
    });
    for (;;) {
      signal?.throwIfAborted();
      if (clock.now() >= deadline) return partial("deadline exceeded", current, pending);
      while (pending.length > 0 && (args.limit === undefined || results.length < args.limit)) results.push(pending.shift()!);
      if (mailSearch && searchRows + results.length >= 1000) return { value: results, query, complete: false, reason: "search-cap", requests, bytes, total, singleResource, metadata };
      if (clock.now() >= deadline) return partial("deadline exceeded", current, pending);
      if (args.limit !== undefined && results.length >= args.limit) {
        if (pending.length === 0 && !current) return { value: results, query, complete: true, requests, bytes, total, singleResource, metadata };
        return partial(isMailOperation(operation) ? "row limit reached" : "row limit reached; buffered remainder is preserved in the cursor", current, pending);
      }
      if (!current) return { value: results, query, complete: true, requests, bytes, total, singleResource, metadata };
      if (requests >= budget.maxRequests) return partial(`request budget exhausted after ${requests} requests`, current, pending);
      const cycleKey = digestUrl(current);
      if (seen.has(cycleKey)) return partial("continuation cycle detected; result is partial, never complete", current, pending);
      let fetchUrl = current;
      const redirects = new Set([digestUrl(fetchUrl)]);
      let hops = 0;
      let throttleAttempt = 0;
      for (;;) {
        signal?.throwIfAborted();
        if (requests >= budget.maxRequests) return partial(`request budget exhausted after ${requests} requests`, fetchUrl, pending);
        if (clock.now() >= deadline) return partial("deadline exceeded", fetchUrl, pending);
        let response: TransportResponse;
        try {
          requests += 1;
          const requestUrl = new URL(fetchUrl);
          if (isMailOperation(operation)) {
            const top = Math.min(query.$top === undefined ? Infinity : Number(query.$top), args.limit === undefined ? Infinity : args.limit - results.length, mailSearch ? 1000 - searchRows - results.length : Infinity);
            if (Number.isFinite(top)) requestUrl.searchParams.set("$top", String(top));
          }
          if (operation.path === "/users/{user-id}/authentication/methods") requestUrl.searchParams.delete("$select");
          response = await beforeDeadline(signal => this.deps.transport({ method: "GET", url: requestUrl.toString(), headers: headersFor(), signal }), clock, deadline, signal);
        } catch (error) {
          signal?.throwIfAborted();
          if (error instanceof DeadlineExceeded) return partial("deadline exceeded", fetchUrl, pending);
          if (args.partialOnError) return partial(`Graph request for ${operation.id} failed before a response was received`, fetchUrl, pending);
          throw new AxiError(`Graph request for ${operation.id} failed before a response was received`, "GRAPH_ERROR", [
            `Check network access to https://${GRAPH_HOST}`,
            "Transport failures carry no Graph diagnosis; do not retry blindly",
          ]);
        }
        try {
          bytes += response.receivedBodyBytes ?? bodyBytes(response.body ?? "");
          const status = response.status;
          if (status === 301 || status === 302 || status === 303 || status === 307 || status === 308) {
            const location = header(response.headers, "location");
            if (!location) throw new AxiError(`Graph redirect for ${operation.id} is missing its target`, "GRAPH_ERROR", ["A redirect without a target cannot be re-authorized"]);
            if (hops >= MAX_REDIRECTS) throw denied(operation, `the redirect exceeds ${MAX_REDIRECTS} hops`);
            const target = authorizeUrl(operation, params, location, fetchUrl, consistencyLevel, expandableAreas(profile));
            if (seen.has(digestUrl(target)) || redirects.has(digestUrl(target))) return partial("continuation cycle detected; result is partial, never complete", target, pending);
            redirects.add(digestUrl(target));
            fetchUrl = target;
            hops += 1;
            if (bytes > budget.maxBytes) return partial(`byte budget exceeded after ${bytes} bytes`, fetchUrl, pending);
            continue;
          }
          if (status === 429 || status === 503) {
            if (bytes > budget.maxBytes) return partial(`byte budget exceeded after ${bytes} bytes`, fetchUrl, pending);
            const raw = header(response.headers, "retry-after");
            let wait = parseRetryAfter(raw, clock.now());
            if (wait === undefined) wait = backoffMs(throttleAttempt);
            throttleAttempt += 1;
            const detail = raw ? `; retry after ${raw}` : "";
            if (requests >= budget.maxRequests) return partial(`request budget exhausted after ${requests} requests`, fetchUrl, pending);
            if (clock.now() + wait > deadline) return partial(`deadline exceeded; throttled (${status})${detail} would overrun the budget`, fetchUrl, pending);
            if (wait > MAX_RETRY_AFTER_MS) return partial(`throttled (${status})${detail}; budget preserves ${results.length + pending.length} rows`, fetchUrl, pending);
            await clock.sleep(wait, signal);
            continue;
          }
          if (status < 200 || status >= 300) throw this.translateError(operation, response);
          if (status === 204 || status === 205) {
            remember(current);
            remember(fetchUrl);
            current = undefined;
            if (bytes > budget.maxBytes) return partial(`byte budget exceeded after ${bytes} bytes`, current, pending);
            break;
          }
          const parsed = decodeReadBody(operation, response);
          singleResource = args.singleResource === true && !isCollectionEnvelope(parsed);
          if (operation.disposition === "raw" && isCollectionEnvelope(parsed)) {
            const { value: _value, "@odata.nextLink": _nextLink, ...fields } = parsed as Record<string, unknown>;
            metadata = { ...metadata, ...fields };
          }
          const rows = singleResource ? [parsed] : valuesOf(operation, response, parsed);
          if (isMailOperation(operation) && (rows.length > Math.min(query.$top === undefined ? Infinity : Number(query.$top), args.limit === undefined ? Infinity : args.limit - results.length, mailSearch ? 1000 - searchRows - results.length : Infinity) || bytes > budget.maxBytes)) {
            throw new AxiError("Mail page exceeds the requested row or byte budget", "GRAPH_ERROR", ["Reduce --limit; oversized mail pages are never buffered into cursors"]);
          }
          const pageTotal = countOf(parsed);
          if (total === null && pageTotal !== null) total = pageTotal;
          const rawNext = singleResource ? undefined : nextLinkOf(parsed);
          const nextUrl = rawNext ? authorizeUrl(operation, params, rawNext, fetchUrl, consistencyLevel, expandableAreas(profile)) : undefined;
          remember(current);
          remember(fetchUrl);
          current = nextUrl;
          pending = [...pending, ...rows];
          if (bytes > budget.maxBytes) return partial(`byte budget exceeded after ${bytes} bytes`, current, pending);
          break;
        } catch (error) {
          signal?.throwIfAborted();
          if (args.partialOnError && error instanceof AxiError) return partial(error.message, fetchUrl, pending);
          throw error;
        }
      }
    }
  }

  private authorizePolicy(profile: AnyProfile, operation: SessionOperation, batchEnvelope = false): void {
    if (operation.owningSlice === "MAIL-09") throw new AxiError("Mail downloads require the guarded download coordinator", "POLICY_DENIED");
    if (operation.method !== "GET" && operation.id !== HUNTING_OPERATION) {
      throw new AxiError(`Graph session executes reads; ${operation.id} is not a read`, "VALIDATION_ERROR", [
        "Named mutations ship with their own coordinator slice; the session never sends them",
      ]);
    }
    // Profile-scoped gates run before the catalogued verdict, so a route that
    // is both sensitive and excluded reports the sensitive denial.
    // Security is a separate explicit opt-in; existing Entra profiles do not
    // acquire Defender access merely by installing this command.
    const segments = policySegments(operation.path);
    const pack = operation.id === HUNTING_OPERATION || (operation.disposition === "raw" && segments[0] === "security") ? "security" : isMailOperation(operation) ? "mail" : "entra";
    if (!batchEnvelope && !profile.enabledPacks.includes(pack)) {
      throw new AxiError(`Pack ${pack} is not enabled for this profile`, "POLICY_DENIED", ["mg-axi profile show --profile <name>"]);
    }
    if (operation.version === "beta" && !profile.preview) {
      throw new AxiError(`Beta Graph reads require a preview-enabled profile (${operation.id})`, "POLICY_DENIED", [
        isHosted(profile) ? "Enable preview explicitly for beta reads; v1.0 stays the default with no fallback" : "The profile sets preview to false, so beta reads are refused; v1.0 has no fallback",
      ]);
    }
    const route = `/${policySegments(operation.path).join("/")}`;
    if (profile.mode === "application" && (route === "/me" || route.startsWith("/me/"))) {
      throw new AxiError("Application profiles cannot use /me; bind an explicit /users/{id} route", "POLICY_DENIED", [
        "App-only calls address the resource directly; /me needs a signed-in user",
      ]);
    }
    const area = sensitiveArea(operation.path);
    if (operation.disposition === "raw" && area === "mail" && segments.includes("$value") && (segments.includes("messages") || segments.includes("attachments"))) {
      throw new AxiError("Mail downloads require the guarded download coordinator", "POLICY_DENIED");
    }
    if (area === "files" && !profile.sensitiveAreas.includes(area)) {
      throw new AxiError(`Sensitive area ${area} is not enabled for this profile (${operation.id})`, "POLICY_DENIED", [
        isHosted(profile) ? "Mail and file content stay disabled unless explicitly enabled for the profile" : "The profile lists sensitiveAreas without this area",
      ]);
    }
    if (operation.disposition !== "raw" && !EXECUTABLE_DISPOSITIONS.has(operation.disposition)) {
      throw new AxiError(`Graph operation ${operation.id} is ${operation.disposition}; it cannot be executed`, "POLICY_DENIED", [
        "Blocked, deprecated and unavailable operations stay denied even when reached by redirect",
      ]);
    }
  }

  private scopesFor(profile: AnyProfile, args: ExecuteArgs): string[] {
    if (args.raw !== true) return this.readScopes(profile, args.scopes);
    if (!args.scopes?.length || args.scopes.some(scope => !scope.startsWith(`https://${GRAPH_HOST}/`))) {
      throw new AxiError("Raw reads need explicit delegated scopes as full https://graph.microsoft.com/ names", "VALIDATION_ERROR", ["mg-axi api get --help"]);
    }
    return args.scopes;
  }

  private readScopes(profile: AnyProfile, scopes: string[] | undefined): string[] {
    const supported = forRun(profile, { hosted: HOSTED_READ_SCOPES, standalone: READ_SCOPES });
    if (!scopes?.length || scopes.some(scope => !supported.has(scope))) {
      throw new AxiError("Graph reads require supported read scopes", "VALIDATION_ERROR", [
        `Supported read scopes: ${[...supported].join(", ")}`,
      ]);
    }
    return scopes;
  }

  private applicationScopes(scopes: string[] | undefined): string[] | undefined {
    if (scopes !== undefined) {
      throw new AxiError("Application profiles use the configured Graph .default audience; delegated scopes are unavailable", "VALIDATION_ERROR", [
        "mg-axi profile show --profile <name>",
      ]);
    }
    return undefined;
  }

  private async send(operation: SessionOperation, params: Record<string, string>, url: string, token: string, opts: { signal?: AbortSignal; clock: Clock; deadline: number; consistencyLevel?: "eventual"; scalar?: boolean; mailBodyType?: "text" | "html"; usage?: { requests: number; bytes: number }; rawDigest?: RawDigest; expandable: ExpandableAreas }): Promise<unknown> {
    const clock = opts.clock;
    const signal = opts.signal;
    const deadline = opts.deadline;
    let requests = 0;
    let current = url;
    let hops = 0;
    let throttleAttempt = 0;
    const visited = new Set([current]);
    const headersFor = (): Record<string, string> => ({
      Authorization: `Bearer ${token}`,
      Accept: "application/json",
      "Accept-Language": "en-US",
      "client-request-id": randomUUID(),
      ...(opts.mailBodyType ? { Prefer: `outlook.body-content-type="${opts.mailBodyType}"` } : {}),
      ...(opts.consistencyLevel === "eventual" ? { ConsistencyLevel: "eventual" } : {}),
      // The branding GET documents Accept-Language as required; 0 selects
      // the default branding object. Locale variants come from the
      // localizations collection instead of this header.
      ...(operation.path === "/organization/{organization-id}/branding" ? { "Accept-Language": "0" } : {}),
    });
    for (;;) {
      signal?.throwIfAborted();
      if (requests >= DEFAULT_MAX_REQUESTS) throw new AxiError(`Graph request budget for ${operation.id} is exhausted after ${requests} requests`, "GRAPH_ERROR", ["Narrow the query before retrying"]);
      if (clock.now() >= deadline) throw new AxiError(`Graph deadline for ${operation.id} is exceeded`, "GRAPH_ERROR", ["Narrow the query before retrying"]);
      let response: TransportResponse;
      try {
        response = await beforeDeadline(signal => this.deps.transport({ method: "GET", url: current, headers: headersFor(), signal }), clock, deadline, signal);
      } catch (error) {
        signal?.throwIfAborted();
        if (error instanceof DeadlineExceeded) throw new AxiError(`Graph deadline for ${operation.id} is exceeded`, "GRAPH_ERROR", ["Narrow the query before retrying"]);
        throw new AxiError(`Graph request for ${operation.id} failed before a response was received`, "GRAPH_ERROR", [
          `Check network access to https://${GRAPH_HOST}`,
          "Transport failures carry no Graph diagnosis; do not retry blindly",
        ]);
      }
      requests += 1;
      if (opts.usage) {
        opts.usage.requests += 1;
        opts.usage.bytes += Math.max(bodyBytes(response.body), response.receivedBodyBytes ?? 0);
        if (opts.usage.bytes > DEFAULT_MAX_BYTES) throw new AxiError("Compound read byte budget exceeded", "GRAPH_ERROR", ["Retry a narrower read"]);
      }
      if (response.status === 301 || response.status === 302 || response.status === 303 || response.status === 307 || response.status === 308) {
        const location = header(response.headers, "location");
        if (!location) throw new AxiError(`Graph redirect for ${operation.id} is missing its target`, "GRAPH_ERROR", ["A redirect without a target cannot be re-authorized"]);
        if (hops >= MAX_REDIRECTS) throw denied(operation, `the redirect exceeds ${MAX_REDIRECTS} hops`);
        const target = authorizeUrl(operation, params, location, current, opts.consistencyLevel, opts.expandable);
        if (visited.has(target)) throw denied(operation, "the redirect loops");
        visited.add(target);
        current = target;
        hops += 1;
        throttleAttempt = 0;
        continue;
      }
      if (response.status === 429 || response.status === 503) {
        const raw = header(response.headers, "retry-after");
        let wait = parseRetryAfter(raw, clock.now());
        if (wait === undefined) wait = backoffMs(throttleAttempt);
        throttleAttempt += 1;
        if (wait > MAX_RETRY_AFTER_MS || requests >= DEFAULT_MAX_REQUESTS || clock.now() + wait > deadline) throw this.translateError(operation, response);
        await clock.sleep(wait, signal);
        continue;
      }
      // The digest reaches the caller only for an answer that met the deadline.
      const digest: RawDigest | undefined = opts.rawDigest && { of: opts.rawDigest.of };
      const result = opts.scalar === true ? this.translateScalar(operation, response) : this.translate(operation, response, digest);
      signal?.throwIfAborted();
      if (clock.now() >= deadline) throw new AxiError(`Graph deadline for ${operation.id} is exceeded`, "GRAPH_ERROR", ["Narrow the query before retrying"]);
      if (opts.rawDigest) opts.rawDigest.value = digest!.value;
      return result;
    }
  }

  private translate(operation: SessionOperation, response: TransportResponse, rawDigest?: RawDigest): unknown {
    const status = response.status;
    if (status === 204 || status === 205) return null;
    if (status >= 200 && status < 300) {
      return decodeReadBody(operation, response, rawDigest);
    }
    throw this.translateError(operation, response);
  }

  // $count-style scalar reads carry a plain-text number, not JSON. Anything
  // else is malformed; errors still translate through the shared mapping.
  private translateScalar(operation: SessionOperation, response: TransportResponse): number {
    const status = response.status;
    if (status >= 200 && status < 300) {
      const text = (response.body ?? "").trim();
      if (/^\d+$/.test(text)) return Number(text);
      throw new ResponseShapeError(`Graph returned a non-numeric success body for ${operation.id}`, operation, response);
    }
    throw this.translateError(operation, response);
  }

  private translateError(operation: SessionOperation, response: TransportResponse): AxiError {
    const status = response.status;
    if (operation.id === HUNTING_OPERATION && status === 400) {
      const error = huntingServerError(response.body);
      if (error) return error;
    }
    // Hunting errors can echo arbitrary query literals, including secrets.
    const fault = operation.id === HUNTING_OPERATION || isMailOperation(operation) ? "" : faultBody(response.body);
    if (status === 401) {
      return new AxiError(`Graph rejected the credential for ${operation.id} (401)${fault}`, "AUTH_REQUIRED", [
        "mg-axi login --profile <name> --scopes <comma-separated-Graph-scopes>",
        "For application profiles, ask an administrator to grant application consent for the Graph .default audience",
      ]);
    }
    if (status === 403) {
      return new AxiError(
        `Graph denied ${operation.id} (403)${fault}: the grant, role, licence or policy prerequisite is missing and Graph does not say which`,
        "GRAPH_ERROR",
        [
          ...(operation.id === HUNTING_OPERATION ? ["Hunting requires admin-consented ThreatHunting.Read.All in the profile's authentication mode; existing Entra grants do not supply it"] : []),
          "Check the catalogue permission and role guidance for this operation",
          "Confirm tenant licensing for the generating feature",
          "A 403 never proves which prerequisite is missing; do not retry blindly",
        ],
      );
    }
    if (status === 404) {
      return new AxiError(`Graph reports ${operation.id} as not found or inaccessible (404)${fault}; Graph does not distinguish missing from hidden`, "GRAPH_ERROR", [
        "Verify the bound identifier; absence is not proof of nonexistence",
      ]);
    }
    if (status === 429 || status === 503) {
      const retryAfter = header(response.headers, "retry-after");
      return new AxiError(`Graph throttled ${operation.id} (${status})${retryAfter ? `; retry after ${retryAfter}` : ""}${fault}`, "GRAPH_ERROR", [
        "Bounded safe-read retries honor Retry-After within request and deadline budgets",
        "Narrow the query when throttling persists",
      ]);
    }
    return new AxiError(`Graph failed ${operation.id} (${status})${fault}`, "GRAPH_ERROR", status >= 500 && status < 600
      ? ["Server failures may be transient; retry safe reads within a bounded budget"]
      : []);
  }
}
