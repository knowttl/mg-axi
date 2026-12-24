import { AxiError } from "axi-sdk-js";
import type { Credential } from "./auth.js";
import { forRun, isHosted, type AnyProfile, type AppCredential } from "./profiles.js";

export const MAIL_FOLDER_SCOPE = "https://graph.microsoft.com/Mail.ReadBasic";
export const MAIL_MESSAGE_SCOPE = "https://graph.microsoft.com/Mail.Read";
export const MAIL_SETTINGS_SCOPE = "https://graph.microsoft.com/MailboxSettings.Read";
export function validateMailbox(mailbox: string, help: string): void {
  const uuid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
  const upn = /^[A-Za-z0-9.!_+#^~'-]{1,64}@[A-Za-z0-9.-]{1,48}$/;
  const domain = mailbox.split("@")[1];
  if (mailbox !== "me" && !uuid.test(mailbox) && (!upn.test(mailbox) || mailbox.includes(".@")
    || domain!.split(".").some(label => !/^[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?$/.test(label)))) {
    throw new AxiError("--mailbox must be a user UUID, UPN or me", "VALIDATION_ERROR", [help]);
  }
}
export function isMailOperation(operation: { owningSlice: string | null }) {
  return operation.owningSlice?.startsWith("MAIL-") === true;
}

export function isMailRoute(segments: readonly string[]): boolean {
  return segments.some(segment => ["messages", "mailfolders", "mailboxsettings", "outlook", "sendmail", "microsoft.graph.sendmail"].includes(segment.toLowerCase()));
}

// A delegated mail read names one scope: the read's own scope, a broader mail
// scope, or for Mail.* scopes the .Shared variant for another user's or a shared mailbox.
// Graph has no MailboxSettings.Read.Shared, so settings, rules and categories take MailboxSettings.Read.
// Graph and the administrator's Exchange permissions decide which mailboxes it reaches.
// A hosted run keeps the 0.1 rule: the signed-in user's own mailbox and no .Shared scope.
export function checkMailScopes(profile: AnyProfile, scopes: string[] | undefined, operation: { owningSlice: string | null; path: string }) {
  const scope = operation.owningSlice === "MAIL-03" || operation.path.endsWith("/attachments") ? MAIL_MESSAGE_SCOPE : operation.owningSlice === "MAIL-04" ? MAIL_SETTINGS_SCOPE : MAIL_FOLDER_SCOPE;
  const accepted = scope === MAIL_FOLDER_SCOPE ? [MAIL_FOLDER_SCOPE, MAIL_MESSAGE_SCOPE] : [scope];
  const requested = scopes?.length !== 1 ? undefined : isHosted(profile) ? scopes[0] : scopes[0]!.replace(/^(https:\/\/graph\.microsoft\.com\/Mail\.Read(?:Basic)?)\.Shared$/i, "$1");
  if (profile.mode === "delegated" && (requested === undefined || !accepted.includes(requested))) {
    throw new AxiError(`Mail reads require the delegated ${scope} scope`, "VALIDATION_ERROR", [forRun(profile, {
      hosted: "Use Mail.Read for message show and attachments, MailboxSettings.Read for settings, rules and categories, and Mail.ReadBasic for message lists and folders; shared mailbox scopes are unsupported",
      standalone: "Use Mail.Read for message show and attachments, MailboxSettings.Read for settings, rules and categories, and Mail.ReadBasic for message lists and folders. Add .Shared to Mail.Read or Mail.ReadBasic, for example Mail.Read.Shared, for another user's or a shared mailbox. MailboxSettings.Read has no .Shared variant",
    })]);
  }
}

export function refuseSharedMailScopes(profile: AnyProfile, scopes: readonly string[] | undefined) {
  if (isHosted(profile) && scopes?.some(scope => /\.shared$/i.test(scope))) throw new AxiError("Shared mailbox scopes are unsupported", "POLICY_DENIED");
}

// In a hosted run, match only authenticated MSAL account metadata; access tokens stay opaque.
export function checkMailCredential(profile: AnyProfile, credential: Credential | AppCredential, mailbox: string | undefined) {
  if (!isHosted(profile) || profile.mode === "application" || mailbox === undefined) return;
  const account = credential as Partial<Credential>;
  if (![account.localAccountId, account.username].some(value => typeof value === "string" && value.toLowerCase() === mailbox.toLowerCase())) {
    throw new AxiError("Delegated mail access is limited to the signed-in user's own mailbox", "POLICY_DENIED", ["Use --mailbox me or the signed-in user's ID or UPN"]);
  }
}
