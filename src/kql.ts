/// <reference types="@kusto/language-service-next" />
import { AxiError } from "axi-sdk-js";

export interface KqlDiagnostic {
  line: number;
  column: number;
  code: string;
  token: string;
  message: string;
}

export class KqlValidationError extends AxiError {
  constructor(message: string, public readonly diagnostics: KqlDiagnostic[], help: string[]) {
    super(message, "VALIDATION_ERROR", help);
  }
}

export function position(query: string, offset: number): { line: number; column: number } {
  const lines = query.slice(0, offset).split(/\r\n|\r|\n/);
  return { line: lines.length, column: lines.at(-1)!.length + 1 };
}

// Never render source excerpts or string literals, even for local failures.
export function diagnosticToken(token: string): string {
  return /^(?:[A-Za-z_][A-Za-z_0-9-]{0,63}|[|(),.\[\]+*/%<>=!~:-])$/.test(token) ? token : "<redacted>";
}

async function loadParser(): Promise<void> {
  await import("@kusto/language-service-next/bridge.min.js");
  await import("@kusto/language-service-next/Kusto.Language.Bridge.min.js");
}

// A management command (a statement that starts with a dot) is not a query.
// The parser classifies every block of the text, and each statement start is
// checked too, so a command after a semicolon or a blank line is refused.
export async function assertNoManagementCommand(query: string, help: string[]): Promise<void> {
  await loadParser();
  const bridge = Bridge as unknown as { toArray<T>(value: unknown): T[] };
  type Block = { Start: number; Service: { Kind: string } };
  // The runtime spells the one-argument overload From$1.
  const script = Kusto.Language.Editor.CodeScript as unknown as { From$1(text: string): { Blocks: unknown } };
  const blocks = bridge.toArray<Block>(script.From$1(query).Blocks);
  type Token = { Text: string; TextStart: number; GetNextToken(): Token | null };
  const code = Kusto.Language.KustoCode.Parse(query)! as unknown as { Syntax: { GetFirstToken(): Token | null } };
  let offset: number | undefined;
  let previous: Token | null = null;
  for (let token = code.Syntax.GetFirstToken(); token; previous = token, token = token.GetNextToken()) {
    if (token.Text === "." && (previous === null || previous.Text === ";")) { offset = token.TextStart; break; }
  }
  offset ??= blocks.find(block => block.Service.Kind === "Command")?.Start;
  if (offset === undefined) return;
  const location = position(query, offset);
  const message = "Kusto management commands (a statement that starts with a dot) are not queries and are refused";
  throw new KqlValidationError(`${message} at line ${location.line}, column ${location.column}. The query was not sent.`, [
    { ...location, code: "MANAGEMENT_COMMAND", token: ".", message },
  ], help);
}

export async function validateSyntax(query: string): Promise<void> {
  await loadParser();
  const parsed = Kusto.Language.KustoCode.Parse(query)!;
  // The runtime spells this toArray; the published declarations say ToArray.
  const bridge = Bridge as unknown as { toArray(value: unknown): Kusto.Language.Diagnostic[] };
  const diagnostics = bridge.toArray(parsed.GetDiagnostics()!).map((item): KqlDiagnostic => ({
    ...position(query, item.Start), code: item.Code!,
    token: diagnosticToken(query.slice(item.Start, item.Start + item.Length)),
    message: item.Message!.replace(/'[^']*'|"[^"]*"|`[^`]*`/g, "<redacted>"),
  }));
  if (!diagnostics.length) return;
  const first = diagnostics[0]!;
  throw new KqlValidationError(`KQL syntax error at line ${first.line}, column ${first.column}: ${first.message} The query was not sent.`, diagnostics.slice(0, 5), [
    ...(diagnostics.length > 5 ? [`Showing 5 of ${diagnostics.length} syntax diagnostics; fix these and retry`] : []),
    "Fix the query and retry; KQL reference: https://learn.microsoft.com/kusto/query/",
  ]);
}
