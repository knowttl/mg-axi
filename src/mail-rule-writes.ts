import { open } from "node:fs/promises";
import { constants } from "node:fs";
import { AxiError } from "axi-sdk-js";
import { encodeGraphPathSegment, hideGraphValue, redactGraphValue, resolveSessionOperation, type GraphSession, type RawDigest } from "./graph-session.js";
import { MAIL_SETTINGS_SCOPE, validateMailbox } from "./mail-authorization.js";
import { mailText } from "./mail-output.js";
import { mailWriteTargets, runMailWrites } from "./mail-write-runner.js";
import type { MutationCoordinator, MutationDefinition } from "./mutations.js";
import { forRun, type AnyProfile } from "./profiles.js";
import { ACKNOWLEDGE_RISK_FLAG, riskAcknowledgement as acknowledgeRisk, type RiskFacts } from "./risk-acknowledgement.js";

export const MAIL_RULE_WRITE_ALTERNATES: Readonly<Record<string, string>> = {
  "POST:/users/{user-id}/mailFolders/{mailFolder-id}/messageRules": "POST:/me/mailFolders/{mailFolder-id}/messageRules",
  "PATCH:/users/{user-id}/mailFolders/{mailFolder-id}/messageRules/{messageRule-id}": "PATCH:/me/mailFolders/{mailFolder-id}/messageRules/{messageRule-id}",
  "DELETE:/users/{user-id}/mailFolders/{mailFolder-id}/messageRules/{messageRule-id}": "DELETE:/me/mailFolders/{mailFolder-id}/messageRules/{messageRule-id}",
};
type ObjectValue = Record<string, unknown>;
const object = (value: unknown): value is ObjectValue => value !== null && typeof value === "object" && !Array.isArray(value);
const text = (value: unknown): boolean => typeof value === "string" && value.length > 0 && !/[\x00-\x1f\x7f]/.test(value);
const strings = (value: unknown): boolean => Array.isArray(value) && value.length <= 100 && value.every(text);
const integer = (value: unknown): boolean => Number.isInteger(value) && Number(value) >= 0 && Number(value) <= 2147483647;
const enumeration = (...values: string[]) => (value: unknown): boolean => values.includes(String(value)) && typeof value === "string";
const boolean = (value: unknown): boolean => typeof value === "boolean";
const recipients = (value: unknown): boolean => Array.isArray(value) && value.length <= 100 && value.every(row =>
  object(row) && Object.keys(row).every(key => key === "emailAddress") && object(row.emailAddress)
  && Object.keys(row.emailAddress).every(key => key === "name" || key === "address")
  && text(row.emailAddress.address) && (row.emailAddress.name === undefined || text(row.emailAddress.name)));
const HIGH_RISK_ACTIONS = ["forwardTo", "forwardAsAttachmentTo", "redirectTo", "permanentDelete"];
// A hosted run keeps the 0.1 rule: no high-risk action in a rule file, and no update of a rule that has one.
const hostedActions: Record<string, (value: unknown) => boolean> = {
  assignCategories: strings, copyToFolder: text, moveToFolder: text, delete: boolean,
  markAsRead: boolean, markImportance: enumeration("low", "normal", "high"), stopProcessingRules: boolean,
};
const actions: Record<string, (value: unknown) => boolean> = {
  ...hostedActions,
  forwardTo: recipients, forwardAsAttachmentTo: recipients, redirectTo: recipients, permanentDelete: boolean,
};
function refuseHighRiskRule(current: unknown): void {
  if (object(current) && HIGH_RISK_ACTIONS.some(key => {
    const value = current[key];
    return value !== undefined && value !== false && (!Array.isArray(value) || value.length > 0);
  })) {
    throw new AxiError("Rules with forwarding, redirect or permanent-delete actions cannot be updated; inspect or delete the rule instead", "POLICY_DENIED");
  }
}
// Risk facts per action: recipients as sorted lower-case addresses, permanentDelete as true.
// A recipient without an address, or a recipient action that is not a list, reads as "unknown".
function recipientAddress(row: unknown, shown: boolean, preview: boolean): string {
  const address = object(row) && object(row.emailAddress) ? row.emailAddress.address : undefined;
  if (typeof address !== "string" || !address.trim()) return "unknown";
  // Secret patterns depend on case, so redaction comes before lower-casing.
  return (shown ? String((preview ? hideGraphValue : redactGraphValue)(address)) : address).toLowerCase();
}
function highRiskFacts(value: unknown, shown = false, preview = false): RiskFacts {
  if (!object(value)) return {};
  const facts: RiskFacts = {};
  for (const key of HIGH_RISK_ACTIONS) {
    const item = value[key];
    if (item === undefined || item === null || (key === "permanentDelete" && item === false) || (Array.isArray(item) && item.length === 0)) continue;
    facts[key] = key === "permanentDelete" ? item === true ? true : "unknown"
      : Array.isArray(item) ? item.map(row => recipientAddress(row, shown, preview)).sort() : ["unknown"];
  }
  return facts;
}
// The rule file as the digest sees it: recipients in the same form as Graph's,
// so case and order compare alike. The file itself is sent as written.
function digestPayload(payload: ObjectValue | undefined): unknown {
  if (!payload || !object(payload.actions)) return payload;
  return { ...payload, actions: { ...payload.actions, ...highRiskFacts(payload.actions) } };
}
// A preview hides secret-shaped addresses whatever showSecrets says.
function highRiskWarning(where: string, actions: unknown, preview: boolean): string | undefined {
  const facts = Object.entries(highRiskFacts(actions, true, preview));
  if (!facts.length) return undefined;
  const listed = facts.map(([key, item]) => Array.isArray(item) ? `${key} ${item.join(" ")}` : item === "unknown" ? `${key} unknown` : key);
  return `${where} ${listed.join(", ")}: forwarding and redirect send mail outside this mailbox and permanentDelete removes mail with no recovery. Check every recipient before acknowledging the risk`;
}
const predicates: Record<string, (value: unknown) => boolean> = {
  ...Object.fromEntries("bodyContains bodyOrSubjectContains categories headerContains recipientContains senderContains subjectContains".split(" ").map(key => [key, strings])),
  ...Object.fromEntries("hasAttachments isApprovalRequest isAutomaticForward isAutomaticReply isEncrypted isMeetingRequest isMeetingResponse isNonDeliveryReport isPermissionControlled isReadReceipt isSigned isVoicemail notSentToMe sentCcMe sentOnlyToMe sentToMe sentToOrCcMe".split(" ").map(key => [key, boolean])),
  fromAddresses: recipients, sentToAddresses: recipients, importance: enumeration("low", "normal", "high"),
  sensitivity: enumeration("normal", "personal", "private", "confidential"),
  messageActionFlag: enumeration("any", "call", "doNotForward", "followUp", "fyi", "forward", "noResponseNecessary", "read", "reply", "replyToAll", "review"),
  withinSizeRange: value => object(value) && Object.keys(value).length > 0
    && Object.keys(value).every(key => ["minimumSize", "maximumSize"].includes(key) && integer(value[key]))
    && (value.minimumSize === undefined || value.maximumSize === undefined || Number(value.minimumSize) <= Number(value.maximumSize)),
};
function validateFields(value: unknown, fields: Record<string, (value: unknown) => boolean>): boolean {
  return object(value) && Object.entries(value).every(([key, item]) => Object.hasOwn(fields, key) && fields[key]!(item));
}
async function readRuleFile(path: string, creating: boolean, profile: AnyProfile, help: string): Promise<ObjectValue> {
  let value: unknown;
  try {
    const file = await open(path, constants.O_RDONLY | constants.O_NONBLOCK);
    try {
      const stat = await file.stat();
      if (!stat.isFile() || stat.size > 65536) throw new Error();
      const buffer = Buffer.alloc(65537);
      const { bytesRead } = await file.read(buffer, 0, buffer.length, 0);
      if (bytesRead > 65536) throw new Error();
      value = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(buffer.subarray(0, bytesRead)));
    } finally { await file.close(); }
  } catch { throw new AxiError("--file must be a readable UTF-8 JSON object in a regular file, at most 64 KiB", "VALIDATION_ERROR", [help]); }
  const allowed = forRun(profile, { hosted: hostedActions, standalone: actions });
  const fields = { displayName: text, sequence: integer, isEnabled: boolean,
    conditions: (item: unknown) => validateFields(item, predicates), exceptions: (item: unknown) => validateFields(item, predicates),
    actions: (item: unknown) => validateFields(item, allowed) && Object.keys(item as ObjectValue).length > 0 };
  if (!validateFields(value, fields) || !object(value) || Object.keys(value).length === 0
    || (creating && ["displayName", "sequence", "isEnabled", "conditions", "actions"].some(key => value[key] === undefined))) {
    throw new AxiError(`Rule file contains missing, unknown or invalid fields${forRun(profile, { hosted: "; forwarding, redirect and permanentDelete actions are forbidden", standalone: "" })}`, "VALIDATION_ERROR", [help]);
  }
  if (value.displayName !== undefined && (String(value.displayName).trim() !== value.displayName || !String(value.displayName).trim() || String(value.displayName).includes(","))) {
    throw new AxiError("Rule displayName must be nonempty, trimmed text without commas", "VALIDATION_ERROR", [help]);
  }
  return value;
}

export async function writeMailRules(args: {
  session: GraphSession; coordinator: MutationCoordinator; profile: AnyProfile; profileName: string;
  flags: Record<string, string | boolean>; command: string; help: string;
}): Promise<Record<string, unknown>> {
  const { session, coordinator, profile, profileName, flags, command, help } = args;
  const mailbox = String(flags.mailbox), creating = command === "mail rule create", deleting = command === "mail rule delete";
  validateMailbox(mailbox, help);
  if (!profile.enabledPacks.includes("mail")) throw new AxiError("Mail pack is not enabled", "POLICY_DENIED", [help]);
  if (mailbox === "me" && profile.mode === "application") throw new AxiError("me requires delegated authentication", "POLICY_DENIED", [help]);
  const payload = deleting ? undefined : await readRuleFile(String(flags.file), creating, profile, help);
  const ids = creating ? [String(payload!.displayName)] : mailWriteTargets(flags, help);
  if (flags.execute === true && flags.confirm !== ids.join(",")) throw new AxiError("--execute requires --confirm repeating the exact rule displayName or ordered --ids list", flags.confirm === undefined ? "CONFIRM_REQUIRED" : "CONFIRM_MISMATCH", [help]);
  const root = mailbox === "me" ? "/me" : "/users/{user-id}";
  const params: Record<string, string> = mailbox === "me" ? {} : { "user-id": mailbox };
  const scopes = profile.mode === "delegated" ? [MAIL_SETTINGS_SCOPE] : undefined;
  const warnings: string[] = [];
  const acknowledgement = acknowledgeRisk(profile, profileName, flags);
  const execute = acknowledgement.execute;
  const digests = new Map<string, string>();
  const payloadRisk = highRiskFacts(payload?.actions);
  const payloadWarning = highRiskWarning("The rule file sets", payload?.actions, !execute);
  if (payloadWarning) warnings.push(payloadWarning);
  const operation = command.replaceAll(" ", ".");
  // Deleting a rule removes its forwarding, so a delete carries no risk to acknowledge.
  // The session redacts secrets in Graph's answer, so the digest of the unredacted
  // recipients tells two recipients apart that both show as redacted.
  const assess = (id: string, actions?: unknown, currentDigest?: string): void => {
    if (deleting) return;
    const digest = acknowledgement.check({ hosted: () => refuseHighRiskRule(actions), standalone: () => {
      const current = highRiskFacts(actions), currentWarning = highRiskWarning(`Rule ${id} currently has`, actions, !execute);
      if (Object.keys(current).length && !currentDigest) throw new AxiError("Graph returned rule actions that could not be compared", "GRAPH_ERROR");
      if (currentWarning && !warnings.includes(currentWarning)) warnings.push(currentWarning);
      const risk = Object.keys(payloadRisk).length || Object.keys(current).length ? { proposed: payloadRisk, current, currentDigest } : null;
      const summary = [payloadWarning, currentWarning].filter(Boolean).join(". ");
      return { operation, target: `${mailbox}/${id}`, payload: digestPayload(payload), risk, summary };
    } });
    if (digest !== undefined) digests.set(id, digest);
  };
  // A hosted run keeps the 0.1 read, which refuses to delete a rule Graph does not fully describe.
  const needsActions = forRun(profile, { hosted: true, standalone: !deleting });
  const definition = (id: string): MutationDefinition => ({ operation, method: creating ? "POST" : deleting ? "DELETE" : "PATCH", version: "v1.0", effect: "disruptive", target: id,
    path: `/v1.0${mailbox === "me" ? "/me" : `/users/${encodeGraphPathSegment(mailbox)}`}/mailFolders/inbox/messageRules${creating ? "" : `/${encodeGraphPathSegment(id)}`}` });
  const result = await runMailWrites({ profile, ids, coordinator, definition, includeNewId: creating, prepare: async id => ({ payload, options: {
    execute, confirm: id,
    ...(profile.mode === "delegated" ? { scopes: ["https://graph.microsoft.com/MailboxSettings.ReadWrite"] } : {}),
    readState: async () => {
      if (creating) {
        const rules = await session.collect({ profile, operation: resolveSessionOperation("v1.0", "GET", `${root}/mailFolders/{mailFolder-id}/messageRules`), params: { ...params, "mailFolder-id": "inbox" },
          scopes, query: { $select: "id", $top: "1" }, limit: 1, budget: { maxRequests: 1 } });
        assess(id);
        return { ruleCount: rules.value.length, complete: rules.complete };
      }
      const rawDigest: RawDigest = { of: body => highRiskFacts(object(body) ? body.actions : undefined) };
      const row = await session.execute({ profile, rawDigest, operation: resolveSessionOperation("v1.0", "GET", `${root}/mailFolders/{mailFolder-id}/messageRules/{messageRule-id}`), params: { ...params, "mailFolder-id": "inbox", "messageRule-id": id }, scopes,
        query: { $select: needsActions ? "id,isReadOnly,actions" : "id,isReadOnly" } });
      if (!object(row) || row.id !== id || typeof row.isReadOnly !== "boolean" || (needsActions && !object(row.actions))) throw new AxiError("Graph returned malformed rule metadata", "GRAPH_ERROR");
      if (row.isReadOnly) throw new AxiError("Read-only rules cannot be changed", "POLICY_DENIED");
      assess(id, row.actions, rawDigest.value);
      return { id: row.id, isReadOnly: row.isReadOnly };
    },
  } }) });
  const output = mailText(flags.full === true);
  // A preview hides secret values whatever showSecrets says, an executed result follows it.
  const shown = execute ? redactGraphValue : hideGraphValue;
  for (const row of result.results) {
    for (const [key, value] of Object.entries(row)) {
      if (typeof value === "string") row[key] = output.text(String(shown(value)));
      else if (Array.isArray(value) && value.every(item => typeof item === "string")) row[key] = value.map(item => output.text(String(shown(item))));
    }
    if (object(row.preview)) for (const [key, value] of Object.entries(row.preview)) if (typeof value === "string") row.preview[key] = output.text(String(hideGraphValue(value)));
  }
  const riskAcknowledgement = [...digests.values()].join(",");
  return { ...result, ...(warnings.length ? { warnings: warnings.map(line => output.text(String(shown(line)))) } : {}),
    ...(!execute && riskAcknowledgement ? { riskAcknowledgement } : {}), help: [...output.help(), "Rule writes require delegated MailboxSettings.Read for safety reads and MailboxSettings.ReadWrite for writes; application mode requires scoped Exchange Application MailboxSettings.ReadWrite, with no MailboxSettings.* application grant in Entra",
    ...(execute ? [] : ["Repeat with --execute and --confirm repeating the file displayName or every --ids target in identical order"]),
    ...(!execute && riskAcknowledgement ? [`The risk above needs --${ACKNOWLEDGE_RISK_FLAG} ${riskAcknowledgement} on the --execute run. A new preview is needed when the rule, the file or the risk changes`] : []),
  ] };
}
