import { diagnosticToken, KqlValidationError, position } from "./kql.js";

const TABLES = new Set("DeviceEvents DeviceProcessEvents DeviceNetworkEvents DeviceFileEvents DeviceFileCertificateInfo DeviceRegistryEvents DeviceLogonEvents DeviceImageLoadEvents DeviceInfo DeviceNetworkInfo DeviceTvmSoftwareInventory DeviceTvmSoftwareVulnerabilities DeviceTvmSoftwareVulnerabilitiesKB EmailEvents EmailPostDeliveryEvents EmailUrlInfo EmailAttachmentInfo UrlClickEvents IdentityLogonEvents IdentityQueryEvents IdentityDirectoryEvents CloudAppEvents AlertInfo AlertEvidence BehaviorInfo BehaviorEntities ExposureGraphNodes ExposureGraphEdges".split(" "));
const OPERATORS = new Set("where project project-away project-rename project-reorder extend summarize distinct count take limit top sort order".split(" "));
const FUNCTIONS = new Set("ago now datetime timespan time bin bin_at floor ceiling round abs iff iif case coalesce isnull isnotnull isempty isnotempty tostring toint tolong todouble tobool todatetime totimespan tolower toupper strlen substring strcat split replace_string trim trim_start trim_end extract extract_all parse_json parse_url parse_path array_length set_has_element bag_keys count countif dcount dcountif sum sumif min max avg percentile percentiles arg_max arg_min make_set make_list startofday endofday startofweek startofmonth datetime_diff datetime_add format_datetime format_timespan hash_sha256 ipv4_is_private ipv4_is_in_range".split(" "));

// The 0.1 hunting rule, which hosted runs keep. This is deliberately a restricted
// grammar, not a blacklist of write words. Only an identifier table source and
// allowlisted pipeline stages/functions survive. Strings and line comments are lexed
// before checking structure so quoted punctuation cannot split statements or escape
// the appended row cap. Kusto also reads ~~~ as a string delimiter and U+2028 or U+2029
// as a line end, which this lexer does not, so both are refused outside quoted strings.
/** Checks a hunting query and returns the only text to send: the checked tokens, with each comment replaced by a space. */
export function readOnlyPipeline(query: string, help: string[]): string {
  const tokens: string[] = [];
  const offsets: number[] = [];
  const reject = (message: string, offset: number, token: string): never => {
    const location = position(query, offset);
    const safeToken = diagnosticToken(token);
    throw new KqlValidationError(`${message} at line ${location.line}, column ${location.column} (token: ${safeToken}). The query was not sent.`, [
      { ...location, code: "READ_ONLY_ALLOWLIST", token: safeToken, message },
    ], help);
  };
  const rejectToken = (message: string, index: number): never => reject(message, offsets[index] ?? query.length, tokens[index] ?? "");
  const source: string[] = [];
  const lex = /\s+|\/\/[^\r\n]*|'(?:[^'\\\r\n]|\\[^\r\n]|'')*'|"(?:[^"\\\r\n]|\\[^\r\n]|"")*"|[A-Za-z_][A-Za-z_0-9-]*|\d+(?:\.\d+)?(?:[dhms])?|[|(),.\[\]+*/%<>=!~:-]/gy;
  let offset = 0;
  while (offset < query.length) {
    if (query.startsWith("/*", offset)) reject("KQL block comments are unsupported; use // line comments", offset, "/*");
    lex.lastIndex = offset;
    const match = lex.exec(query);
    if (!match) reject("KQL must be one read-only table pipeline; statements, control commands and unsupported syntax are refused", offset, query[offset]!);
    const token = match![0];
    offset = lex.lastIndex;
    if (!/^['"]/.test(token) && /~~~|[\u2028\u2029]/.test(token === "~" ? query.slice(match!.index, match!.index + 3) : token)) {
      reject("Multi-line string literals (~~~) and U+2028 or U+2029 line separators are unsupported outside quoted strings", match!.index, "~~~");
    }
    source.push(token.startsWith("//") ? " " : token);
    if (!/^\s|^\/\//.test(token)) {
      tokens.push(token);
      offsets.push(match!.index);
    }
  }
  if (!TABLES.has(tokens[0] ?? "")) rejectToken(`Table is not in the read-only allowlist: ${[...TABLES].join(", ")}`, 0);
  if (tokens.length > 1 && tokens[1] !== "|") rejectToken("Only a table source followed by a pipeline is supported; no statements or source functions", 1);
  let depth = 0;
  const stack: string[] = [];
  for (let i = 1; i < tokens.length; i++) {
    const token = tokens[i]!;
    if (token === "|") {
      if (depth !== 0) rejectToken("Nested KQL pipelines are unsupported", i);
      if (!OPERATORS.has(tokens[i + 1] ?? "")) rejectToken(`Operator is not in the read-only allowlist: ${[...OPERATORS].join(", ")}`, i + 1);
      const operator = tokens[++i]!;
      const end = tokens[i + 1] === undefined || tokens[i + 1] === "|";
      if (operator === "count" ? !end : end) rejectToken("KQL pipeline stage has invalid or missing operands", i);
      continue;
    }
    if (token === "(" || token === "[") {
      if (token === "(" && /^[A-Za-z_]/.test(tokens[i - 1] ?? "") && !FUNCTIONS.has(tokens[i - 1]!) && !["in", "in~", "!in", "between"].includes(tokens[i - 1]!)) {
        rejectToken(`Function is not in the read-only allowlist: ${[...FUNCTIONS].join(", ")}`, i - 1);
      }
      stack.push(token);
      depth++;
    } else if (token === ")" || token === "]") {
      if (stack.pop() !== (token === ")" ? "(" : "[")) rejectToken("KQL has unbalanced parentheses or brackets", i);
      depth--;
    }
    // A dotted function call could select a stored function or plugin.
    if (token === "." && tokens[i + 2] === "(") rejectToken("Qualified KQL function calls are unsupported", i);
  }
  if (depth !== 0) rejectToken("KQL has unbalanced parentheses or brackets", tokens.length);
  // Preserve original token spacing inside KQL expressions.
  return source.join("");
}
