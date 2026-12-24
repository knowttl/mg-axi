import { readFile } from "node:fs/promises";
import { AxiError } from "axi-sdk-js";
import { readOnlyPipeline } from "./hunting-grammar.js";
import { assertNoManagementCommand, validateSyntax } from "./kql.js";
import type { GraphSession } from "./graph-session.js";
import { forRun, type AnyProfile } from "./profiles.js";
import { cutBeforeMark } from "./redact.js";

export const HUNTING_OPERATION = "v1.0:POST:/security/microsoft.graph.security.runHuntingQuery";
export const HUNTING_SCOPE = "https://graph.microsoft.com/ThreatHunting.Read.All";
const HELP = "mg-axi security hunting query --help";

function invalid(message: string): never {
  throw new AxiError(message, "VALIDATION_ERROR", [HELP]);
}

// The hunting 400 body is undocumented. Extract only known classes and numeric
// positions; never return server prose, identifiers or quoted query literals.
export function huntingServerError(body: string | undefined): AxiError | undefined {
  let parsed: unknown;
  try {
    parsed = JSON.parse(body ?? "");
  } catch {
    return undefined;
  }
  const message = (parsed as { error?: { message?: unknown } } | null)?.error?.message;
  if (typeof message !== "string") return undefined;
  const stripped = message.replace(/'[^']*'|"[^"]*"|`[^`]*`/g, "");
  const match = /\b(Semantic|Syntax) error\b[^\r\n]*?\bline\s+(\d{1,6})\s*,?\s*(?:column|position)\s+(\d{1,6})\b/i.exec(stripped);
  if (!match || Number(match[2]) < 1 || Number(match[3]) < 1) return undefined;
  return new AxiError(`The server rejected the query (${match[1]!.toLowerCase()} error): line ${Number(match[2])}, column ${Number(match[3])}`, "GRAPH_ERROR", [
    "Check table and column names, types and permissions against the current Defender schema; local parsing checks syntax only",
  ]);
}

// Microsoft documents runHuntingQuery as a read needing only ThreatHunting.Read.All,
// so the query goes as written and Defender decides what it may run. Only a
// management command, the size, the time window and the appended row cap are checked here.
// A hosted run keeps the 0.1 read-only grammar and sends only the text that grammar returns.
export async function huntingRequest(profile: AnyProfile, query: string, timespan: string, limit: number): Promise<{ Query: string; Timespan: string }> {
  if (!Number.isInteger(limit) || limit < 1 || limit > 10_000) invalid("--limit must be between 1 and 10000");
  const duration = /^(?:P(\d+)D|PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)$/.exec(timespan);
  const seconds = duration ? Number(duration[1] ?? 0) * 86400 + Number(duration[2] ?? 0) * 3600 + Number(duration[3] ?? 0) * 60 + Number(duration[4] ?? 0) : 0;
  if (!Number.isSafeInteger(seconds) || seconds < 1 || seconds > 30 * 86400) invalid("--timespan must be an ISO duration of 1 second to 30 days (for example P1D or PT6H)");
  if (!query.trim() || Buffer.byteLength(query, "utf8") > 100_000) invalid(`KQL file must contain 1-100000 bytes of ${forRun(profile, { hosted: "one read-only table pipeline", standalone: "KQL" })}`);
  const checked = await forRun(profile, { hosted: hostedQuery, standalone: queryAsWritten })(query, limit + 1);
  return { Query: checked, Timespan: timespan };
}

async function hostedQuery(query: string, rows: number): Promise<string> {
  await validateSyntax(query);
  // Use a fresh line so the appended cap cannot be swallowed.
  return `${readOnlyPipeline(query, [HELP])}\n| take ${rows}`;
}

async function queryAsWritten(query: string, rows: number): Promise<string> {
  await assertNoManagementCommand(query, [HELP]);
  await validateSyntax(query);
  const capped = `${query.replace(/[\s;]+$/, "")}\n| take ${rows}`;
  try {
    await validateSyntax(capped);
  } catch {
    invalid("The row cap cannot be appended to this query: end it with one tabular expression, with no trailing statement or open comment");
  }
  return capped;
}

export async function queryHunting(session: GraphSession, flags: Record<string, string | boolean>, profile: AnyProfile): Promise<Record<string, unknown>> {
  let query: string;
  try {
    query = await readFile(String(flags.file), "utf8");
  } catch {
    throw new AxiError("Cannot read the KQL file", "VALIDATION_ERROR", ["Pass --file with a readable UTF-8 KQL file", HELP]);
  }
  const timespan = String(flags.timespan ?? "P1D");
  const limit = flags.limit === undefined ? 100 : Number(flags.limit);
  // The session validates this input before credentials and constructs the
  // only permitted POST body itself.
  const raw = await session.execute({ profile, operation: {
    id: HUNTING_OPERATION, method: "POST", path: "/security/microsoft.graph.security.runHuntingQuery", version: "v1.0", disposition: "named-command", owningSlice: "SECURITY-01",
  }, hunting: { query, timespan, limit }, scopes: profile.mode === "delegated" ? [HUNTING_SCOPE] : undefined });
  const body = raw as { schema?: unknown; results?: unknown } | null;
  if (!body || !Array.isArray(body.schema) || !Array.isArray(body.results) ||
    body.schema.some(field => !field || typeof field !== "object" || typeof field.name !== "string" || typeof field.type !== "string") ||
    body.results.some(row => !row || typeof row !== "object" || Array.isArray(row))) {
    throw new AxiError("Graph returned a malformed hunting response", "GRAPH_ERROR", ["Expected schema and results arrays; treat the result as unknown"]);
  }
  let truncated = false;
  const truncate = (value: unknown): unknown => {
    if (typeof value === "string" && flags.full !== true && value.length > 500) {
      truncated = true;
      return `${value.slice(0, cutBeforeMark(value, 500))}... (truncated, ${value.length} chars total)`;
    }
    if (Array.isArray(value)) return value.map(truncate);
    if (value && typeof value === "object") return Object.fromEntries(Object.entries(value).map(([key, child]) => [key, truncate(child)]));
    return value;
  };
  const results = truncate(body.results.slice(0, limit));
  const capped = body.results.length > limit;
  return {
    schema: truncate(body.schema), results, returned: Math.min(body.results.length, limit), timespan, complete: !capped,
    ...(capped ? { reason: "row-limit" } : {}),
    help: [
      ...(body.results.length === 0 ? ["0 hunting rows matched in the requested time window"] : []),
      ...(capped ? ["Row cap reached; no server cursor exists. Narrow --timespan or the query filters and run again"] : []),
      ...(truncated ? ["Repeat the same command with --full for complete text values; redaction and bounds remain"] : []),
    ],
  };
}
