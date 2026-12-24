# Defender XDR advanced hunting

`mg-axi security hunting query --file hunt.kql --profile soc --timespan P7D --limit 1000` runs the Graph advanced hunting POST to `/security/runHuntingQuery`.
Save this example as `hunt.kql`:

```kql
UrlClickEvents
| where ActionType == "ClickAllowed"
| project Timestamp, AccountUpn, Url, ActionType
| order by Timestamp desc
```

Before use, an administrator must grant Microsoft Graph **ThreatHunting.Read.All**, with admin consent, for the profile's delegated or application authentication mode.
Existing Entra permissions do not grant hunting access.
A profile without `enabledPacks` includes the security pack, and a profile that lists packs needs `"security"` in that list (for example `["entra", "security"]`).
For delegated authentication, sign in explicitly with `mg-axi auth login --profile soc --scopes https://graph.microsoft.com/ThreatHunting.Read.All` after consent.
Application profiles use their configured Graph `.default` audience.
Defender data availability, licensing and the signed-in user's data access still apply; HTTP 403 alone does not identify the missing prerequisite.

The default `--timespan P1D` looks back from now; use whole-day durations such as `P7D`, or time durations such as `PT6H` or `PT30M`, from one second to 30 days.
Graph also applies any narrower time filter in KQL.
The default `--limit 100` accepts 1-10000 rows and appends a server-side `take` for one extra row to detect overflow.
Overflow returns `complete: false` and `reason: row-limit`; it never invents a total or cursor.
Microsoft documents no paging or cursor for this action; narrow the time window or query filters to retrieve more results.
Results use TOON and existing secret redaction, with recursive 500-character string previews; `--full` removes text truncation while retaining redaction and query bounds.
The client uses a 30-second deadline and a 5 MB response budget, refuses redirects and does not automatically replay hunting requests.
Microsoft's service limits are 100000 rows, 50 MB and three minutes per request, with tenant CPU and call quotas.
See [runHuntingQuery](https://learn.microsoft.com/en-us/graph/api/security-security-runhuntingquery?view=graph-rest-1.0), [security quotas](https://learn.microsoft.com/en-us/graph/api/resources/security-api-overview?view=graph-rest-1.0#quotas-and-resource-allocation), and [permission consent](https://learn.microsoft.com/en-us/graph/permissions-reference#threathuntingreadall).

KQL input is file-only and is never echoed in results or server errors.
Microsoft documents advanced hunting as a read: [runHuntingQuery](https://learn.microsoft.com/en-us/graph/api/security-security-runhuntingquery?view=graph-rest-1.0) lists `ThreatHunting.Read.All` as its only permission, and the [permissions reference](https://learn.microsoft.com/en-us/graph/permissions-reference#threathuntingreadall) describes that permission as running hunting queries.
mg-axi therefore sends the KQL as written, including comments, `let` statements, joins, unions, plugins and stored functions, and Defender decides which plugins and functions the account may run.
A hosted run follows the [hosted rules](configuration.md#hosted-rules) instead, which accept one read-only pipeline and send it with comments removed.
A Kusto management command, a statement that starts with a dot, is not a query.
Microsoft's parser classifies every block of the text and each statement start is checked, so a management command anywhere in the file is refused before credentials.
`externaldata` makes Microsoft fetch the URL the query names, so any text placed in that URL, including query results, leaves the tenant.
Before credentials, Microsoft's reference Kusto parser checks syntax locally, trailing semicolons and whitespace are removed, and the row cap is appended on a new line.
A query that would no longer parse with the cap appended, for example one ending in a semicolon followed by a comment, is refused before credentials.
Syntax failures and management-command refusals keep `VALIDATION_ERROR` (exit 2) and include up to five diagnostics with line, column, code, token and message.
Queries and quoted literals are never printed as error excerpts.
Successful parsing prints no validation claim: table/column availability, types and permissions are still checked by Graph.
Recognized hunting 400 errors expose only the semantic/syntax error class and line/column, with an opaque fallback for unknown shapes.
The undocumented Graph error shape is covered by synthetic offline fixtures and has not been verified against a live tenant.
Raw access to `/security` follows the [raw API policy](output-and-paging.md).
