import { createHash } from "node:crypto";
import { AxiError } from "axi-sdk-js";
import { isHosted, type AnyProfile } from "./profiles.js";

// One way to acknowledge a risky write. The preview prints a short digest over
// the profile it ran on, the operation, the target, the normalized payload and
// the risk facts. The execute run recomputes it from its fresh reads, so a risk
// that appears, grows or changes after the preview, or a digest from another
// tenant or profile, needs a new preview before anything is sent.
export const ACKNOWLEDGE_RISK_FLAG = "acknowledge-risk";
const DIGEST = /^[0-9a-f]{16}$/;

export type RiskFacts = Record<string, unknown>;

export type RiskCheck = {
  operation: string; target: string; payload: unknown; risk: RiskFacts | null; summary: string;
};

export type RiskAcknowledgement = {
  readonly execute: boolean;
  /**
   * The digest when a risk exists, or undefined when none does. On an execute run a risk the caller did not acknowledge exactly is refused before the send.
   * A hosted run has no digest: it applies the 0.1 rule, which throws its own refusal.
   */
  check(rule: Readonly<{ hosted: () => void; standalone: () => RiskCheck }>): string | undefined;
};

function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (value !== null && typeof value === "object") {
    return Object.fromEntries(Object.keys(value as Record<string, unknown>).sort()
      .map(key => [key, canonical((value as Record<string, unknown>)[key])]));
  }
  return value;
}

function acknowledgedDigests(flags: Record<string, string | boolean>): string[] {
  const value = flags[ACKNOWLEDGE_RISK_FLAG];
  if (value === undefined) return [];
  const digests = typeof value === "string" ? value.split(",") : [];
  if (!digests.length || digests.some(digest => !DIGEST.test(digest))) {
    throw new AxiError(`--${ACKNOWLEDGE_RISK_FLAG} needs the digest the preview printed: 16 lower-case hexadecimal characters, comma-separated for several targets`, "VALIDATION_ERROR",
      ["Preview without --execute and copy its riskAcknowledgement value"]);
  }
  return digests;
}

// The only way to check a risk. It binds every digest to the profile the
// preview ran on, so a caller cannot leave the tenant, client, cloud, mode or
// profile name out.
export function riskAcknowledgement(profile: AnyProfile, profileName: string, flags: Record<string, string | boolean>): RiskAcknowledgement {
  const execute = flags.execute === true;
  const acknowledged = execute ? acknowledgedDigests(flags) : [];
  const scope = { tenantId: profile.tenantId.toLowerCase(), clientId: profile.clientId.toLowerCase(), cloud: profile.cloud, mode: profile.mode, profile: profileName };
  return {
    execute,
    check(rule) {
      if (isHosted(profile)) { rule.hosted(); return undefined; }
      const input = rule.standalone();
      if (input.risk === null) return undefined;
      const body = JSON.stringify(canonical({ scope, operation: input.operation, target: input.target, payload: input.payload ?? null, risk: input.risk }));
      const digest = createHash("sha256").update(body).digest("hex").slice(0, 16);
      if (execute && !acknowledged.includes(digest)) {
        const missing = acknowledged.length === 0;
        throw new AxiError(
          missing
            ? `${input.target} carries a risk that needs --${ACKNOWLEDGE_RISK_FLAG} with the preview digest. ${input.summary}. The change was not sent`
            : `--${ACKNOWLEDGE_RISK_FLAG} does not match the current risk of ${input.target}, because the profile, target, payload or risk changed after the preview. ${input.summary}. The change was not sent`,
          missing ? "RISK_ACK_REQUIRED" : "RISK_ACK_MISMATCH",
          ["Preview again without --execute on this profile, check the warnings, and repeat --execute with the riskAcknowledgement value it prints"],
        );
      }
      return digest;
    },
  };
}
