import { AxiError } from "axi-sdk-js";
import { redactGraphValue } from "./graph-session.js";
import { isHosted, type AnyProfile } from "./profiles.js";
import type { MutationCoordinator, MutationDefinition, MutationExecuteOptions, MutationResult } from "./mutations.js";

const RISK_REFUSALS = new Set(["RISK_ACK_REQUIRED", "RISK_ACK_MISMATCH"]);

// Validate the entire selection before the first credential or request.
export function mailWriteTargets(flags: Record<string, string | boolean>, help: string): string[] {
  const ids = String(flags.ids ?? "").split(",");
  if (ids.length > 20 || ids.some(id => !id || id.trim() !== id || /[\x00-\x20\x7f/\\?#%$]/.test(id) || id === "." || id === "..") || new Set(ids).size !== ids.length) {
    throw new AxiError("--ids requires 1 to 20 distinct IDs, comma-separated without whitespace or path syntax", "VALIDATION_ERROR", [help]);
  }
  if (flags.execute === true && flags.confirm !== ids.join(",")) {
    throw new AxiError("--execute requires --confirm listing every ID in exactly the same order as --ids", flags.confirm === undefined ? "CONFIRM_REQUIRED" : "CONFIRM_MISMATCH", [help]);
  }
  return ids;
}

export async function runMailWrites(args: {
  profile: AnyProfile;
  ids: string[];
  coordinator: MutationCoordinator;
  definition: (id: string) => MutationDefinition;
  includeNewId?: boolean;
  prepare: (id: string) => Promise<{ payload: unknown; options: MutationExecuteOptions }>;
}): Promise<{ results: Record<string, unknown>[]; complete: boolean }> {
  const { profile, ids, coordinator, definition, prepare } = args;
  for (const id of ids) coordinator.preview(definition(id));
  const results: Record<string, unknown>[] = [];
  let stopped = false;
  for (const id of ids) {
    if (stopped) {
      results.push({ id, status: "not-attempted" });
      continue;
    }
    let prepared = false;
    try {
      const preparation = await prepare(id);
      prepared = true;
      const result: MutationResult = await coordinator.execute({ ...definition(id), payload: preparation.payload }, preparation.options);
      const newId = args.includeNewId && result.kind === "success" && result.response && typeof result.response === "object" && !Array.isArray(result.response)
        ? (result.response as Record<string, unknown>).id : undefined;
      const missingId = args.includeNewId && result.kind === "success" && (typeof newId !== "string" || !newId.trim());
      results.push({ id, status: result.kind, ...("auditId" in result && result.auditId ? { auditId: result.auditId } : {}),
        ...(result.kind === "success" && result.responseUnreadable ? { responseUnreadable: result.responseUnreadable } : {}),
        ...(args.includeNewId && result.kind === "success" ? missingId
          ? { status: "unknown", guidance: "Graph accepted the change but did not return a resource ID; read back the destination before continuing and never replay this intent" }
          : { newId: redactGraphValue(newId) } : {}),
        ...(result.kind === "dry-run" ? { preview: { ...result.preview } } : {}),
        ...(result.kind === "unknown" ? { guidance: result.guidance } : {}),
        ...(result.kind === "failed" ? { httpStatus: result.status, ...(result.graphCode ? { graphCode: result.graphCode } : {}) } : {}) });
      stopped = result.kind === "failed" || result.kind === "unknown" || missingId === true;
    } catch (error) {
      // Preserve earlier outcomes even if a read or journal failed. In
      // particular, an outcome-journal failure can follow a successful send.
      const code = error instanceof AxiError ? error.code : "GRAPH_ERROR";
      // A hosted run keeps the one 0.1 guidance for every refusal.
      // Elsewhere a risk refusal comes before the send, so its own message and
      // suggestions say what to do. Anything else may follow a send or a journal error.
      if (error instanceof AxiError && !prepared && !isHosted(profile)) {
        // Preparation reads and checks only, so a refusal there sent nothing.
        results.push({ id, status: "failed", code, guidance: `${String(redactGraphValue(error.message))}. The change was not sent` });
      } else if (error instanceof AxiError && RISK_REFUSALS.has(code)) {
        results.push({ id, status: "failed", code, guidance: String(redactGraphValue(error.message)),
          suggestions: (error.suggestions ?? []).map(line => String(redactGraphValue(line))) });
      } else {
        results.push({ id, status: ["OUTCOME_NOT_RECORDED", "CONFIG_INSECURE"].includes(code) ? "unknown" : "failed", code,
          guidance: "Read back this target before continuing; never replay an uncertain intent" });
      }
      stopped = true;
    }
  }
  return { results, complete: !stopped };
}
