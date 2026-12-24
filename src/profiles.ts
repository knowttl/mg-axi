import { existsSync } from "node:fs";
import { homedir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { AxiError } from "axi-sdk-js";
import { configPath, toolDirectory } from "./paths.js";
import { PrivateFiles } from "./private-file.js";
import { validateSecretRef, type SecretRef } from "./secrets.js";
import { setVendorSecretMode, type VendorSecretMode } from "./redact.js";

/** `operations` restricts named writes when present; absent leaves them to Graph. */
export type WritePolicy = Readonly<{ allowWrites: boolean; operations?: readonly string[] }>;
export type SensitiveArea = "files";
const sensitiveAreaNames: readonly string[] = ["files"];
type SharedProfile = Readonly<{
  tenantId: string; clientId: string; cloud: "commercial";
  enabledPacks: readonly ("entra" | "security" | "mail")[]; preview: boolean; sensitiveAreas: readonly SensitiveArea[];
  // Validation always sets these; they stay optional so callers can pass profile input.
  writes?: WritePolicy;
  rawWrites?: boolean;
  rawBatch?: boolean;
  showSecrets?: boolean;
}>;
export type DelegatedProfile = SharedProfile & Readonly<{ mode: "delegated"; token: SecretRef; allowDeviceCode: boolean }>;
export type ApplicationProfile = SharedProfile & Readonly<{ mode: "application"; allowDeviceCode: false }> & (
  | Readonly<{ auth: "certificate"; privateKey: SecretRef; thumbprintSha256: string }>
  | Readonly<{ auth: "client-secret"; clientSecret: SecretRef }>
  | Readonly<{ auth: "federated"; token: SecretRef }>
);
export type AnyProfile = DelegatedProfile | ApplicationProfile;
/** A validated profile, where every policy setting is resolved. */
export type Resolved<T extends AnyProfile> = T & Readonly<{ writes: WritePolicy; rawBatch: boolean; showSecrets: boolean }>;
export type ResolvedProfile = Resolved<DelegatedProfile> | Resolved<ApplicationProfile>;
export type AppCredential = { token: string; expiresAt: number; tenantId: string; clientId: string };
type Config = { version: 1; defaultProfile?: string; profiles: Record<string, ResolvedProfile>; stored: Record<string, unknown> };
const names = new WeakMap<object, string>();
const hostedProfiles = new WeakSet<object>();
const legacySecretProfiles = new WeakSet<object>();
// The settings 0.1 left out of a profile when they were absent.
const absentSettings = new WeakMap<object, readonly string[]>();
const POLICY_FIELDS = ["enabledPacks", "preview", "sensitiveAreas", "writes", "rawWrites", "rawBatch", "showSecrets"] as const;
const guid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const namePattern = /^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$/;
const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === "object" && !Array.isArray(value);
const exact = (value: Record<string, unknown>, keys: string[]) => Object.keys(value).every(key => keys.includes(key));
function invalid(message: string): never {
  throw new AxiError(message, "CONFIG_INVALID", ["mg-axi profile create --help", "Correct the version-1 profile configuration; no automatic migration is performed"]);
}

export function booleanEnv(name: string, env: NodeJS.ProcessEnv = process.env): boolean {
  const value = env[name]?.toLowerCase();
  if (value === undefined || value === "0" || value === "false") return false;
  if (value === "1" || value === "true") return true;
  return invalid(`Invalid boolean for ${name}; use 1, true, 0 or false`);
}

// Names belong to the selected configuration, never to its serialized profile schema.
export function profileName(profile: AnyProfile) { return names.get(profile); }
function validated<T extends AnyProfile>(source: object, profile: T, hosted: boolean): T {
  const name = names.get(source);
  if (name !== undefined) names.set(profile, name);
  if (hosted) {
    hostedProfiles.add(profile);
    absentSettings.set(profile, ["writes", "rawBatch", "showSecrets"].filter(field => (source as Record<string, unknown>)[field] === undefined));
  }
  if (hosted && ((source as { showSecrets?: unknown }).showSecrets === undefined || legacySecretProfiles.has(source))) legacySecretProfiles.add(profile);
  return Object.freeze(profile);
}

/** MG_AXI_HOSTED, which Artium sets on every run it hosts, keeps the 0.1 defaults while a setting is absent. */
export function hostedByArtium(env: NodeJS.ProcessEnv = process.env): boolean {
  return switchEnv("MG_AXI_HOSTED", env);
}
// A new switch set to the empty string is unset.
function switchEnv(name: string, env: NodeJS.ProcessEnv): boolean {
  return env[name] !== "" && booleanEnv(name, env);
}
export function isHosted(profile: AnyProfile): boolean { return hostedProfiles.has(profile); }
/** One rule, for a run Artium hosts, which keeps what 0.1 did, and for every other run. The type asks for both, so neither can be forgotten. */
export type RunRule<T> = Readonly<{ hosted: T; standalone: T }>;
export function forRun<T>(profile: AnyProfile, rule: RunRule<T>): T { return isHosted(profile) ? rule.hosted : rule.standalone; }
/** A hosted profile without a showSecrets setting keeps the 0.1 redaction and sends what 0.1 sent. */
export function keepsLegacySecrets(profile: AnyProfile): boolean { return legacySecretProfiles.has(profile); }
/** The redaction mode before a profile is selected: a hosted run keeps 0.1 output. */
export function defaultSecretMode(): VendorSecretMode {
  // An invalid switch fails every command, also one that uses a file profile.
  switchEnv("MG_AXI_SHOW_SECRETS", process.env);
  return hostedByArtium() ? "hosted" : "hidden";
}
function selectSecretMode(profile: AnyProfile) { setVendorSecretMode(profile.showSecrets ? "shown" : keepsLegacySecrets(profile) ? "hosted" : "hidden"); }

// Outside Artium an absent setting allows: every pack and area, beta, $batch and
// every write, so Graph and the caller's role decide. A present setting restricts.
function shared(value: Record<string, unknown>, hosted: boolean): SharedProfile & Readonly<{ writes: WritePolicy; rawBatch: boolean; showSecrets: boolean }> {
  if (typeof value.tenantId !== "string" || !guid.test(value.tenantId) || typeof value.clientId !== "string" || !guid.test(value.clientId)) invalid("Explicit tenant and client UUIDs are required");
  if (value.cloud !== undefined && value.cloud !== "commercial") invalid("Only commercial cloud is supported");
  const packs = value.enabledPacks === undefined ? hosted ? ["entra"] : ["entra", "security", "mail"] : value.enabledPacks;
  const sensitive = value.sensitiveAreas === undefined ? hosted ? [] : [...sensitiveAreaNames] : value.sensitiveAreas;
  const preview = value.preview === undefined ? !hosted : value.preview;
  if (value.rawWrites !== undefined && typeof value.rawWrites !== "boolean") invalid("Invalid rawWrites policy");
  if (value.rawBatch !== undefined && typeof value.rawBatch !== "boolean") invalid("Invalid rawBatch policy");
  if (value.showSecrets !== undefined && typeof value.showSecrets !== "boolean") invalid("Invalid showSecrets setting; use true or false");
  if (!Array.isArray(packs) || packs.some(pack => pack !== "entra" && pack !== "security" && pack !== "mail") || new Set(packs).size !== packs.length ||
    !Array.isArray(sensitive) || sensitive.some(area => !sensitiveAreaNames.includes(area)) || new Set(sensitive).size !== sensitive.length ||
    typeof preview !== "boolean") invalid("Invalid profile policy");
  let writes: WritePolicy = Object.freeze(hosted ? { allowWrites: false, operations: Object.freeze([]) } : { allowWrites: true });
  if (value.writes !== undefined) {
    const policy = value.writes;
    if (!object(policy) || !exact(policy, ["allowWrites", "operations"]) || typeof policy.allowWrites !== "boolean" ||
      (hosted && policy.operations === undefined && value.rawWrites !== true) || (policy.operations !== undefined && (!Array.isArray(policy.operations) || policy.operations.length > 64 ||
      policy.operations.some(entry => typeof entry !== "string" || !entry.length || entry.length > 256)))) invalid(hosted ? "Invalid write policy; use boolean allowWrites and an operations array" : "Invalid write policy; use boolean allowWrites and an optional operations array");
    const operations = policy.operations === undefined ? hosted ? [] : undefined : policy.operations as string[];
    writes = Object.freeze({ allowWrites: policy.allowWrites, ...(operations === undefined ? {} : { operations: Object.freeze([...operations]) }) });
  }
  return { tenantId: value.tenantId as string, clientId: value.clientId as string, cloud: "commercial", enabledPacks: Object.freeze([...packs] as ("entra" | "security" | "mail")[]),
    preview: preview as boolean, sensitiveAreas: Object.freeze([...sensitive] as SensitiveArea[]), writes,
    ...(value.rawWrites === undefined ? {} : { rawWrites: value.rawWrites as boolean }), rawBatch: value.rawBatch === undefined ? !hosted : value.rawBatch as boolean,
    showSecrets: value.showSecrets === true };
}
const sharedKeys = ["mode", "tenantId", "clientId", "cloud", "allowDeviceCode", ...POLICY_FIELDS];
// A profile validated again keeps the hosted defaults it was first resolved with.
const hostedSource = (value: unknown, hosted?: boolean) => hosted ?? (object(value) && hostedProfiles.has(value));

export function validateDelegatedProfile(value: unknown, files?: PrivateFiles, hostedOption?: boolean): Resolved<DelegatedProfile> {
  const hosted = hostedSource(value, hostedOption);
  if (!object(value) || value.mode !== "delegated" || !exact(value, [...sharedKeys, "token"]) ||
    (value.allowDeviceCode !== undefined && typeof value.allowDeviceCode !== "boolean")) invalid("Invalid delegated profile; token must be a SecretRef");
  return validated(value, { ...shared(value, hosted), mode: "delegated", allowDeviceCode: value.allowDeviceCode === true, token: validateSecretRef(value.token, "token", true, files) }, hosted);
}

export function validateApplicationProfile(value: unknown, files?: PrivateFiles, hostedOption?: boolean): Resolved<ApplicationProfile> {
  const hosted = hostedSource(value, hostedOption);
  if (!object(value) || value.mode !== "application" || (value.allowDeviceCode !== undefined && value.allowDeviceCode !== false)) invalid("Invalid application profile; device code is unavailable");
  const keys = value.auth === "certificate" ? ["privateKey", "thumbprintSha256"] : value.auth === "client-secret" ? ["clientSecret"] : value.auth === "federated" ? ["token"] : [];
  if (!keys.length || !exact(value, [...sharedKeys, "auth", ...keys])) invalid("Invalid application profile; auth must be certificate, client-secret or federated with only its credential fields");
  const base = { ...shared(value, hosted), mode: "application" as const, allowDeviceCode: false as const };
  if (value.auth === "certificate") {
    if (typeof value.thumbprintSha256 !== "string" || !/^[0-9a-f]{64}$/i.test(value.thumbprintSha256)) invalid("thumbprintSha256 must contain 64 hex digits");
    return validated(value, { ...base, auth: "certificate", thumbprintSha256: (value.thumbprintSha256 as string).toLowerCase(), privateKey: validateSecretRef(value.privateKey, "privateKey", false, files) }, hosted);
  }
  if (value.auth === "client-secret") return validated(value, { ...base, auth: "client-secret", clientSecret: validateSecretRef(value.clientSecret, "clientSecret", false, files) }, hosted);
  return validated(value, { ...base, auth: "federated", token: validateSecretRef(value.token, "token", false, files) }, hosted);
}

export function validateProfile(value: unknown, files?: PrivateFiles, hosted?: boolean): ResolvedProfile {
  return object(value) && value.mode === "application" ? validateApplicationProfile(value, files, hosted) : validateDelegatedProfile(value, files, hosted);
}

function envProfile(env: NodeJS.ProcessEnv): ResolvedProfile | undefined {
  const fields = ["MODE", "TENANT_ID", "CLIENT_ID", "AUTH", "CLOUD", "PREVIEW", "ALLOW_DEVICE_CODE", "ENABLED_PACKS", "SENSITIVE_AREAS", "WRITES", "SHOW_SECRETS"];
  if (!fields.some(field => env[`MG_AXI_${field}`] !== undefined && !(field === "SHOW_SECRETS" && env.MG_AXI_SHOW_SECRETS === ""))) return undefined;
  if (!env.MG_AXI_MODE || !env.MG_AXI_TENANT_ID || !env.MG_AXI_CLIENT_ID) invalid("Partial env profile; MG_AXI_MODE, MG_AXI_TENANT_ID and MG_AXI_CLIENT_ID are required");
  const json = (name: string) => {
    if (env[name] === undefined) return undefined;
    try { return JSON.parse(env[name]!); } catch { return invalid(`Invalid JSON field ${name}`); }
  };
  const base = { mode: env.MG_AXI_MODE, tenantId: env.MG_AXI_TENANT_ID, clientId: env.MG_AXI_CLIENT_ID, cloud: env.MG_AXI_CLOUD,
    ...(env.MG_AXI_PREVIEW === undefined ? {} : { preview: booleanEnv("MG_AXI_PREVIEW", env) }), allowDeviceCode: booleanEnv("MG_AXI_ALLOW_DEVICE_CODE", env),
    ...(env.MG_AXI_SHOW_SECRETS === undefined || env.MG_AXI_SHOW_SECRETS === "" ? {} : { showSecrets: booleanEnv("MG_AXI_SHOW_SECRETS", env) }),
    enabledPacks: json("MG_AXI_ENABLED_PACKS"), sensitiveAreas: json("MG_AXI_SENSITIVE_AREAS"), writes: json("MG_AXI_WRITES"),
    ...(env.MG_AXI_AUTH === undefined ? {} : { auth: env.MG_AXI_AUTH }),
    ...(env.MG_AXI_THUMBPRINT_SHA256 === undefined ? {} : { thumbprintSha256: env.MG_AXI_THUMBPRINT_SHA256 }),
    ...(env.MG_AXI_CLIENT_SECRET === undefined ? {} : { clientSecret: { env: "MG_AXI_CLIENT_SECRET" } }),
    ...(env.MG_AXI_PRIVATE_KEY === undefined ? {} : { privateKey: { env: "MG_AXI_PRIVATE_KEY" } }),
    ...(env.MG_AXI_TOKEN === undefined ? {} : { token: { env: "MG_AXI_TOKEN" } }) };
  if (base.mode === "delegated") {
    if (!env.MG_AXI_TOKEN) invalid("Partial env profile; MG_AXI_TOKEN must supply a delegated cache");
    return validateDelegatedProfile(base, undefined, hostedByArtium(env));
  }
  const auth = env.MG_AXI_AUTH;
  const required = auth === "certificate" ? ["PRIVATE_KEY", "THUMBPRINT_SHA256"] : auth === "client-secret" ? ["CLIENT_SECRET"] : auth === "federated" ? ["TOKEN"] : [];
  if (!required.length || required.some(field => !env[`MG_AXI_${field}`])) invalid("Partial env profile; MG_AXI_AUTH and its required credential fields must be set");
  return validateApplicationProfile(base, undefined, hostedByArtium(env));
}

export function movedError(kind: string, legacy: string, target: string, guidance: string): never {
  const quote = (path: string) => `'${path.replace(/'/g, "'\\''")}'`;
  const move = process.platform === "win32"
    ? `New-Item -ItemType Directory -Force -Path '${dirname(target).replace(/'/g, "''")}'; Move-Item -LiteralPath '${legacy.replace(/'/g, "''")}' -Destination '${target.replace(/'/g, "''")}'`
    : `mkdir -p ${quote(dirname(target))} && mv ${quote(legacy)} ${quote(target)}`;
  throw new AxiError(`${kind} moved from ${legacy} to ${target}`, "CONFIG_MOVED", [move, guidance]);
}

export class Profiles {
  readonly path: string;
  constructor(path?: string, private files = new PrivateFiles()) {
    this.path = path?.trim() ? path.trim() : configPath();
  }
  private moved(): never {
    const legacy = join(homedir(), ".mg-axi", "config.json");
    const target = resolve(this.path) === resolve(legacy) ? join(toolDirectory("config"), "config.json") : this.path;
    movedError("Configuration", legacy, target, "Update credentialRef to the flattened SecretRef format described in the AXI credential standard");
  }
  private load(): Config {
    const legacy = join(homedir(), ".mg-axi", "config.json");
    if (resolve(this.path) === resolve(legacy) && existsSync(legacy)) this.moved();
    let text: string;
    try { text = this.files.read(this.path, false); }
    catch (error) {
      if (error instanceof AxiError) throw error;
      if ((error as NodeJS.ErrnoException).code === "ENOENT") {
        if (existsSync(legacy)) this.moved();
        return { version: 1, profiles: {}, stored: {} };
      }
      throw error;
    }
    let value: unknown;
    try { value = JSON.parse(text); }
    catch { invalid("Unable to read profile configuration; check the version-1 JSON schema"); }
    if (!object(value) || value.version !== 1 || !exact(value, ["version", "defaultProfile", "profiles"]) || !object(value.profiles)) invalid("Unsupported profile configuration; explicitly migrate to version 1");
    const profiles: Record<string, ResolvedProfile> = Object.create(null);
    for (const [name, profile] of Object.entries(value.profiles)) {
      if (!namePattern.test(name)) invalid("Invalid profile name");
      profiles[name] = validateProfile(profile, this.files, hostedByArtium());
      names.set(profiles[name], name);
    }
    if (value.defaultProfile !== undefined && (typeof value.defaultProfile !== "string" || !Object.hasOwn(profiles, value.defaultProfile))) invalid("Default profile does not exist");
    return { version: 1, profiles, stored: value.profiles, defaultProfile: value.defaultProfile as string | undefined };
  }
  list() { return Object.entries(this.load().profiles).map(([name, profile]) => ({ name, mode: profile.mode, tenant: profile.tenantId, cloud: profile.cloud })); }
  resolve(name?: string) {
    const flag = name !== undefined && name.trim() !== "" ? name.trim() : undefined;
    const envName = process.env.MG_AXI_PROFILE !== undefined && process.env.MG_AXI_PROFILE.trim() !== "" ? process.env.MG_AXI_PROFILE.trim() : undefined;
    const explicit = flag ?? envName;
    if (explicit === undefined) {
      const profile = envProfile(process.env);
      if (profile) { names.set(profile, "env"); selectSecretMode(profile); return { name: "env", profile, source: "environment" as const }; }
    }
    const config = this.load();
    const configured = Object.keys(config.profiles);
    const selected = explicit ?? config.defaultProfile ?? (configured.length === 1 ? configured[0] : undefined);
    if (!selected) throw new AxiError("No configured profile selected", configured.length ? "PROFILE_AMBIGUOUS" : "PROFILE_REQUIRED", ["mg-axi profile list", "mg-axi profile create --help"]);
    if (!Object.hasOwn(config.profiles, selected)) throw new AxiError(`Profile ${selected} does not exist`, "PROFILE_NOT_FOUND", ["mg-axi profile list"]);
    selectSecretMode(config.profiles[selected]!);
    return { name: selected, profile: config.profiles[selected]!, source: "config" as const };
  }
  /** The selected profile for printing. A hosted run leaves absent settings out, as 0.1 did. */
  show(name?: string) {
    const selected = this.resolve(name);
    const absent = absentSettings.get(selected.profile) ?? [];
    return { ...selected, profile: Object.fromEntries(Object.entries(selected.profile).filter(([field]) => !absent.includes(field))) };
  }
  verifyPermissions() {
    try { this.files.check(this.path, false, true); }
    catch (error) { if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error; }
  }
  create(name: string, tenantId: string, clientId: string, cloud: string, allowDeviceCode: boolean, application?: { certificateThumbprint?: string; federated?: boolean; clientSecretEnv?: string; clientSecretFile?: string; certificateKeyFile?: string; certificateKeyEnv?: string; federatedTokenFile?: string }) {
    if (!namePattern.test(name)) invalid("Profile name must contain only letters, digits, underscores or hyphens");
    const base = { tenantId, clientId, cloud, allowDeviceCode };
    let profile: AnyProfile;
    if (!application) profile = validateDelegatedProfile({ ...base, mode: "delegated", token: { stored: true } }, this.files);
    else {
      const { certificateThumbprint, federated, clientSecretEnv, clientSecretFile, certificateKeyFile, certificateKeyEnv, federatedTokenFile } = application;
      if (clientSecretEnv !== undefined && clientSecretFile !== undefined || certificateKeyEnv !== undefined && certificateKeyFile !== undefined) invalid("Use exactly one env or file reference for each credential");
      if ([certificateThumbprint !== undefined, federated === true, clientSecretEnv !== undefined || clientSecretFile !== undefined].filter(Boolean).length !== 1) invalid("Select exactly one application credential kind");
      if ((certificateKeyEnv !== undefined || certificateKeyFile !== undefined) && certificateThumbprint === undefined || federatedTokenFile !== undefined && !federated) invalid("Credential holder does not match the selected application auth kind");
      profile = validateApplicationProfile({ ...base, mode: "application",
        ...(certificateThumbprint !== undefined ? { auth: "certificate", thumbprintSha256: certificateThumbprint, privateKey: certificateKeyFile !== undefined ? { file: certificateKeyFile } : { env: certificateKeyEnv ?? "MG_AXI_PRIVATE_KEY" } }
          : federated ? { auth: "federated", ...(federatedTokenFile === undefined ? {} : { token: { file: federatedTokenFile } }) }
            : { auth: "client-secret", clientSecret: clientSecretFile !== undefined ? { file: clientSecretFile } : { env: clientSecretEnv } }) }, this.files);
    }
    const config = this.load();
    if (Object.hasOwn(config.profiles, name)) invalid("Profile already exists; creation never replaces identity");
    // Policy settings stay out of a new profile, so absent keeps meaning "allowed",
    // and existing profiles are written back exactly as stored.
    const stored = Object.fromEntries(Object.entries(profile).filter(([key]) => !(POLICY_FIELDS as readonly string[]).includes(key)));
    this.files.write(this.path, `${JSON.stringify({ version: 1, defaultProfile: config.defaultProfile ?? name, profiles: { ...config.stored, [name]: stored } }, null, 2)}\n`);
    return { name, mode: profile.mode, tenant: profile.tenantId, cloud: profile.cloud };
  }
}
