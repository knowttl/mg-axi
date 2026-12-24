import { randomUUID } from "node:crypto";

const REDACTED = "***redacted***";
// A Graph value the redactor hid is first written as this per-process mark.
// finishRedaction turns each surviving mark into the marker, so an answer says
// values are hidden only when one is still visible in what is printed.
const HIDDEN_MARK = `***hidden-${randomUUID()}***`;
const MIN_ENCODED_SECRET = 8;
const secrets = new Set<string>();
let sorted: string[] | undefined;

/** Registers one of the tool's own secrets in every form output could carry it, base64 included. */
export function registerSecret(value: string) {
  if (!value) return value;
  // A JSON writer may also escape / as \/.
  for (const form of [value, JSON.stringify(value).slice(1, -1)]) secrets.add(form).add(form.replaceAll("/", "\\/"));
  // A lone surrogate has no URI form: encodeURIComponent throws on it.
  if (!/\p{Surrogate}/u.test(value)) {
    secrets.add(encodeURIComponent(value));
    // RFC 3986 escapes the characters encodeURIComponent leaves alone.
    secrets.add(encodeURIComponent(value).replace(/[!'()*]/g, (character) => `%${character.charCodeAt(0).toString(16).toUpperCase()}`));
    secrets.add(new URLSearchParams({ value }).toString().slice("value=".length));
  }
  if (Buffer.byteLength(value) >= MIN_ENCODED_SECRET) {
    const bytes = Buffer.from(value);
    // Each of the three byte alignments gives a stable core inside longer base64 text.
    for (const offset of [0, 1, 2]) {
      const core = Buffer.concat([Buffer.alloc(offset), bytes]).toString("base64")
        .slice(Math.ceil(offset * 8 / 6), Math.floor((offset + bytes.length) * 8 / 6));
      secrets.add(core);
      secrets.add(core.replaceAll("+", "-").replaceAll("/", "_"));
      secrets.add(encodeURIComponent(core));
      secrets.add(core.replaceAll("/", "\\/"));
    }
  }
  sorted = undefined;
  return value;
}

/** The tool's own secrets only, for the redactor's walk. */
export function redactRegisteredText(value: string): string {
  sorted ??= [...secrets].sort((a, b) => b.length - a.length);
  for (const secret of sorted) value = replaceForm(value, secret, REDACTED);
  return value;
}

// A form to find in text. Its percent escapes match with their hex digits in
// any case, every other character exactly. The search looks for the longest
// part without such digits, so the text itself is never rewritten to match.
type Form = { text: string; anyCase: Set<number>; anchor: string; offset: number };
const compiled = new Map<string, Form>();
function compileForm(text: string): Form {
  const known = compiled.get(text);
  if (known) return known;
  const anyCase = new Set<number>();
  for (const { index } of text.matchAll(/%[0-9a-f]{2}/gi)) {
    for (const at of [index + 1, index + 2]) if (/[a-f]/i.test(text[at]!)) anyCase.add(at);
  }
  let offset = 0, length = 0;
  for (let start = 0, at = 0; at <= text.length; at++) {
    if (at < text.length && !anyCase.has(at)) continue;
    if (at - start > length) { offset = start; length = at - start; }
    start = at + 1;
  }
  const form = { text, anyCase, anchor: text.slice(offset, offset + length), offset };
  compiled.set(text, form);
  return form;
}
function formAt(text: string, at: number, form: Form): boolean {
  const size = form.text.length;
  if (at < 0 || at + size > text.length) return false;
  for (let index = 0; index < size; index++) {
    const found = text[at + index]!, wanted = form.text[index]!;
    if (found !== wanted && !(form.anyCase.has(index) && found.toLowerCase() === wanted.toLowerCase())) return false;
  }
  return true;
}
function indexOfForm(text: string, form: Form, from: number): number {
  for (let at = text.indexOf(form.anchor, from + form.offset); at !== -1; at = text.indexOf(form.anchor, at + 1)) {
    if (formAt(text, at - form.offset, form)) return at - form.offset;
  }
  return -1;
}
// Replaces one form, left to right. A random credential fails the comparison
// within a few characters, so only a form that repeats itself costs more time.
function replaceForm(text: string, form: string, replacement: string): string {
  if (!form.includes("%")) return text.split(form).join(replacement);
  const wanted = compileForm(form);
  let result = "", from = 0;
  for (let at = indexOfForm(text, wanted, 0); at !== -1; at = indexOfForm(text, wanted, from)) {
    result += text.slice(from, at) + replacement;
    from = at + form.length;
  }
  return result + text.slice(from);
}

/** Text redaction for anything printed, stored or journaled: the tool's own secrets, and any unfinished mark. */
export function redactSecrets(value: string): string {
  return redactRegisteredText(value).split(HIDDEN_MARK).join(REDACTED);
}

// MSAL caches contain opaque refresh, access and ID tokens under secret fields.
export function registerCache(value: string) {
  // The cache text itself is no credential, so only its literal form is kept.
  secrets.add(value);
  sorted = undefined;
  const visit = (entry: unknown, key = "") => {
    if (typeof entry === "string" && /^(secret|accessToken|refreshToken|idToken)$/i.test(key)) registerSecret(entry);
    else if (entry && typeof entry === "object") for (const [name, child] of Object.entries(entry)) visit(child, name);
  };
  visit(JSON.parse(value));
  return value;
}

/**
 * How output treats secret values Graph returns, set from the selected profile.
 * `hidden` hides them and says so, `shown` keeps them outside previews, and
 * `hosted`, for a hosted run without a showSecrets setting, keeps the 0.1
 * redaction exactly. Registered secrets, the tool's own credentials and
 * tokens, are replaced in every mode.
 */
export type VendorSecretMode = "hidden" | "shown" | "hosted";
let vendorMode: VendorSecretMode = "hidden";
export const SHOW_SECRETS_HINT = "A human can set showSecrets: true in the profile, or MG_AXI_SHOW_SECRETS=1 for an environment profile, to show them";
export const SECRETS_HIDDEN_NOTICE = `Secret values in this answer are hidden as ${REDACTED}. ${SHOW_SECRETS_HINT}`;
export function setVendorSecretMode(mode: VendorSecretMode) { vendorMode = mode; }
export function vendorSecretMode(): VendorSecretMode { return vendorMode; }

/** The value the redactor writes for a Graph value it hides. A hosted run prints no notice, so it writes the marker at once, as 0.1 did. */
export function hiddenMark(): string { return vendorMode === "hosted" ? REDACTED : HIDDEN_MARK; }
/** Whether a value is already hidden, by this redactor or as the marker text. */
export function alreadyHidden(value: unknown): boolean { return value === REDACTED || value === HIDDEN_MARK; }

function mapStrings(value: unknown, map: (text: string) => string): unknown {
  if (typeof value === "string") return map(value);
  if (Array.isArray(value)) return value.map(child => mapStrings(child, map));
  if (value === null || typeof value !== "object") return value;
  return Object.fromEntries(Object.entries(value).map(([key, child]) => [key, mapStrings(child, map)]));
}

/** Replaces every surviving mark with the marker and reports whether there was one. */
export function finishRedaction<T>(value: T): { value: T; hidden: boolean } {
  let hidden = false;
  const finished = mapStrings(value, text => {
    if (!text.includes(HIDDEN_MARK)) return text;
    hidden = true;
    return text.split(HIDDEN_MARK).join(REDACTED);
  });
  return { value: finished as T, hidden };
}

/** Marks the hidden values again in rows this process hid before storing them, such as a cursor's buffered rows. */
export function hideAgain<T>(value: T): T {
  return mapStrings(value, text => text === REDACTED ? HIDDEN_MARK : text) as T;
}

/**
 * Adds the hidden-values notice once when a hidden value is still visible in
 * `output`. With secrets shown only a preview or the caller's input can hide
 * one, and the notice's setting would not show it, and a hosted run without a
 * setting prints what 0.1 printed, so neither gets the notice.
 */
export function withSecretsNotice<T>(output: T): T {
  const finished = finishRedaction(output);
  if (!finished.hidden || vendorMode !== "hidden" || !finished.value || typeof finished.value !== "object" || Array.isArray(finished.value)) return finished.value;
  return { ...finished.value, secretsHidden: SECRETS_HIDDEN_NOTICE };
}

/** Where to cut `value` at `limit` without splitting a mark. A hosted run cuts at the limit, as 0.1 did. */
export function cutBeforeMark(value: string, limit: number): number {
  if (vendorMode === "hosted") return limit;
  for (const mark of [HIDDEN_MARK, REDACTED]) {
    for (let at = Math.max(0, limit - mark.length + 1); at < limit; at++) {
      if (value.startsWith(mark, at)) return at;
    }
  }
  return limit;
}
