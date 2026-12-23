import { createHash } from "node:crypto";
import { AxiError } from "axi-sdk-js";

// One way to acknowledge a risky write. The preview prints a short digest over
// the operation, the target, the normalized payload and the risk facts. The
// execute run recomputes it from its fresh reads, so a risk that appears, grows
// or changes after the preview needs a new preview before anything is sent.
export const ACKNOWLEDGE_RISK_FLAG = "acknowledge-risk";

export type RiskFacts = Record<string, unknown>;

function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (value !== null && typeof value === "object") {
    return Object.fromEntries(Object.keys(value as Record<string, unknown>).sort()
      .map(key => [key, canonical((value as Record<string, unknown>)[key])]));
  }
  return value;
}

export function riskDigest(input: { operation: string; target: string; payload: unknown; risk: RiskFacts }): string {
  const body = JSON.stringify(canonical({ operation: input.operation, target: input.target, payload: input.payload ?? null, risk: input.risk }));
  return createHash("sha256").update(body).digest("hex").slice(0, 16);
}

export function acknowledgedDigests(flags: Record<string, string | boolean>): string[] {
  const value = flags[ACKNOWLEDGE_RISK_FLAG];
  if (value === undefined) return [];
  if (typeof value !== "string" || !value) {
    throw new AxiError(`--${ACKNOWLEDGE_RISK_FLAG} needs the digest the preview printed`, "VALIDATION_ERROR", ["Preview without --execute and copy its riskAcknowledgement value"]);
  }
  return value.split(",");
}

// Returns the digest when a risk exists, or undefined when none does. On an
// execute run a risk that the caller did not acknowledge exactly is refused
// before the send.
export function checkRiskAcknowledged(args: {
  execute: boolean; acknowledged: readonly string[];
  operation: string; target: string; payload: unknown; risk: RiskFacts | null; summary: string;
}): string | undefined {
  if (args.risk === null) return undefined;
  const digest = riskDigest({ operation: args.operation, target: args.target, payload: args.payload, risk: args.risk });
  if (args.execute && !args.acknowledged.includes(digest)) {
    const missing = args.acknowledged.length === 0;
    throw new AxiError(
      missing
        ? `${args.target} carries a risk that needs --${ACKNOWLEDGE_RISK_FLAG} with the preview digest. ${args.summary}. Nothing was sent`
        : `--${ACKNOWLEDGE_RISK_FLAG} does not match the current risk of ${args.target}, because the target, payload or risk changed after the preview. ${args.summary}. Nothing was sent`,
      missing ? "RISK_ACK_REQUIRED" : "RISK_ACK_MISMATCH",
      ["Preview again without --execute, check the warnings, and repeat --execute with the riskAcknowledgement value it prints"],
    );
  }
  return digest;
}
