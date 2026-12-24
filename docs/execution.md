# Execution contract

## Named writes

Named writes use their configured operation allowlist.
Captain decision (option B): raw reads accept any Graph path on v1.0 and beta through a session entrypoint, and the shipped inventory no longer limits raw reads.
`MG_AXI_READ_ONLY=1` and `"allowWrites": false` refuse named writes.
WRITE-00 provides the shared [mutation coordinator](../src/mutations.ts).
WRITE-01 ships the first named command (`entra group member add`); WRITE-02 adds the named `entra user update` account-state command; WRITE-03 adds the named `entra user revoke-sessions` session-revocation action; WRITE-04 adds the named `entra conditional-access policy update` command; WRITE-05 adds the named `entra risky-user dismiss` single-user action; MAIL-05 adds the gated `mail message tag`, `mail message flag` and `mail message mark` writes; MAIL-06 adds the gated `mail message move`, `mail message copy` and `mail message trash` (soft delete to Deleted Items only) writes; MAIL-07 adds the gated `mail folder create`, `mail folder delete` (empty custom folders only) and `mail category create` writes; MAIL-08 adds the gated `mail rule create`, `mail rule update` and `mail rule delete` (inbox only) writes. Each mail ID runs as its own coordinator call with a fresh read, journal intent and single send, sequentially, stopping at the first failed or unknown outcome with later targets not attempted. MAIL-09 adds the guarded `mail attachment save` and `mail message export` downloads through the coordinator download path: exact resource confirmation, journaled intent and outcome with redacted mailbox and resource IDs, a single fetch with no retries, refused redirects, and exclusive no-follow 0600 output capped at 50 MiB with partial files removed on failure; reference attachments are refused.
All seventeen mutation commands use the shared production [mutation transport](../src/mutations.ts); the two guarded downloads travel on the separate binary transport through the same coordinator journal. Later families still ship independently with their own contracts.
Profile enablement, environment configuration and named-write usage, confirmation, identity pinning, permissions and limitations are documented in [write and permission reference](writes.md).
The coordinator snapshots the validated profile's tenant, identity and approved-operation scope at creation; later profile edits cannot widen that scope.
It checks forced read-only and profile enablement before preview, and the sender checks forced read-only again before credential acquisition and immediately before transport handoff.
Preview redacts current state and proposed payload using the shared Graph redaction boundary.
Omitting explicit execution returns a preview without sending or journaling; verified already-desired state is a no-op.
Tenant/object confirmation applies to security-impacting mutations and deletion, including access changes through POST/PATCH and membership references.
The coordinator requires exact target confirmation for definitions classified as disruptive.
Every execute rechecks state and endpoint-supported preconditions.
There is no assumption of universal Graph dry-run, what-if, ETag or rollback.
If server concurrency protection is unavailable, the race is stated and high-impact operations stay disabled until their individual contract is reviewed.
Audit intent is persisted before sending; failure prevents send.
The journal contains redacted metadata, never payloads, headers or response bodies, and each record is fsynced before reporting.
The journal directory is created before intent reservation; directory fsync is skipped on native Windows, where the journal file is pre-created and fsynced instead.
After intent reservation, a failed fresh read, a newly satisfied desired state or a sender gate failure records `NOT_SENT`.
Outcome audit failure after sending preserves the possibility that the mutation occurred.
HTTP 4xx responses other than 408 record `FAILED`, except a WRITE-01 duplicate-reference 400 (Graph reporting the membership already exists), which records `NOOP` and returns a no-op instead of a failure; transport failures, HTTP 408 and server errors return `kind: unknown` and record `OUTCOME_UNKNOWN`, with guidance to read back the target before doing anything else.
An accepted 2xx response records `SUCCESS` even if its response body cannot be decoded.
When a nonempty accepted body is not valid JSON, mutation output includes a `responseUnreadable` warning with `code: RESPONSE_INVALID` and `httpStatus`.
The warning contains no response content; read back the target before continuing and never replay the intent.
Valid JSON and empty responses, including 204 responses, do not produce this warning.
No mutation is automatically retried or replayed; an already reserved intent ID is refused even after an outcome was recorded.

## Raw API writes

`api post`, `api put`, `api patch` and `api delete` send one request immediately through a raw-only send path that bypasses the mutation coordinator.
Raw writes need no `writes.operations` entry, preview, confirmation or journal, and they never prompt.
`"allowWrites": false` and `MG_AXI_READ_ONLY=1` refuse them like named writes.
A raw request whose answer is a secret, such as `addPassword`, a new Temporary Access Pass or `resetPassword`, is refused with `SECRETS_HIDDEN` before sending unless the profile sets `showSecrets: true`.
The CLI accepts `--execute` and `--confirm` for compatibility and ignores them.
Profiles still accept `rawWrites` for compatibility, and it no longer enables raw writes.
The sender enforces forced read-only before credential acquisition and again immediately before handing off to the transport, including in hosted and delegated runs.
For accepted `MG_AXI_READ_ONLY` values, see [configuration](configuration.md).
The CLI applies resource, pack and sensitive-area policy through the Graph session.
Delegated CLI requests require explicit scopes with full `https://graph.microsoft.com/` names.
Mail routes retain mailbox checks, and destinations must use the commercial Graph host and a valid path.
Raw beta writes are refused when the profile sets `preview: false`.
Raw `$batch` requests require `POST` and are refused when the profile sets `rawBatch: false`, and a batch part whose answer is a secret follows the same `showSecrets` rule.
Each batch member is checked against resource, pack, preview and sensitive-area policies; mail members also receive mailbox checks, and delegated mail reads receive scope checks.
Malformed requests and nested batches are refused.
The raw write output is `kind: success` with the HTTP `status` and `response` after applying the shared Graph redaction rules.
Graph HTTP errors use the shared mutation error format.
An accepted 2xx response with a nonempty invalid JSON body returns an empty `response` and the same `responseUnreadable` warning as named writes.
For `$batch`, `kind: success` describes the envelope even if individual responses are missing or have non-2xx statuses.
Match member responses to the request IDs and inspect each member status.
The sender replaces `@odata.nextLink` and property-level `@odata.nextLink` values anywhere in a batch response with `More results available; continuation omitted`.
If the transport fails after handoff without a usable HTTP status, the command reports `OUTCOME_UNKNOWN`.
Read back the target before proceeding and never replay the request.
Raw writes are sent without automatic retries.

## Read mechanics and source contracts

[Paging](https://learn.microsoft.com/en-us/graph/paging) follows exact `@odata.nextLink` values and preserves required headers, except for authentication-method queries, which omit unsupported OData options.
Validate HTTPS origin and version on initial requests, redirects and every continuation before adding credentials.
An output cap cannot discard the remainder of a fetched page; continuation state preserves query/context and buffered rows if necessary.
CORE-02 exposes these mechanics through `GraphSession.collect`, with `limit`, `budget` and an opaque `cursor`.
EXT-01 (domains) maps domain, verification-record, service-record and top-level DNS-record list flags onto it, EXT-01 (certificate auth) maps PKI-configuration and certificate-authority list flags onto it, EXT-01 (organization) maps organization and branding-localization list flags onto it, EXT-01 (directory subscriptions) maps subscription-list flags onto it, EXT-01 (on-premises synchronization) maps on-premises-synchronization-list flags onto it, EXT-01 (terms of use) maps agreement and agreement-acceptance list flags onto it, EXT-01 (directory objects) maps directory-object-list flags onto it, EXT-01 (contacts) maps contact-list flags onto it, EXT-01m (contact navigation) maps direct-report-list flags onto it, EXT-01 (group lifecycle) maps lifecycle-policy and setting-template list flags onto it, EXT-01 (custom security attributes) maps attribute-set, definition and allowed-value list flags onto it,
Results contain `value`, the effective `query`, `complete`, `requests`, `bytes` and `total`; a row limit that leaves buffered rows or another page, request/byte/deadline exhaustion, oversized throttle waits and continuation cycles return `complete: false` with a `reason` and cursor.
`total` carries the server-supplied `@odata.count` from the fetched pages, or `null` when the pages carried no usable total; the first known total wins across pages and cursor resumes, and it is never fetched with an extra request.
Resume with the same operation, resource bindings, authentication mode, tenant/client/cloud, credential reference and scope set.
The cursor restores omitted query entries and the consistency level; conflicting explicit arguments fail validation.
Before returning buffered rows or fetching more pages, the session reacquires credentials and checks the original delegated account or application identity; a refreshed token for the same identity is accepted.
[Advanced query](https://learn.microsoft.com/en-us/graph/aad-advanced-queries) support differs per endpoint; declare supported combinations and required eventual-consistency headers.
The session requires `consistencyLevel: "eventual"` for `$search` or `$count=true`, preserving `ConsistencyLevel` across pages, redirects and cursor resumes.
`$expand` accepts explicit relationship paths without nested query options, and cannot accompany `$search` or `$count=true`.
It reaches mail relationships only when the profile's `enabledPacks` include `mail`, and file relationships only when its `sensitiveAreas` include `files`.
Graph then decides with the token's scopes.
The shared query allowlist is defined in [the session implementation](../src/graph-session.ts); it does not establish endpoint-specific support.
[Throttling guidance](https://learn.microsoft.com/en-us/graph/throttling) requires respecting Retry-After and bounded backoff where absent.
Safe reads can retry within deadline; exhausted budget reports the cause and completeness.
Both `execute` and `collect` retry 429/503 responses using Retry-After seconds or HTTP dates, or bounded exponential backoff when the header is absent or invalid.
Their request, wait and deadline ceilings are defined in [the session implementation](../src/graph-session.ts); `collect` accepts positive integer request, response-body byte and deadline budgets per invocation.
The deadline includes credential acquisition and in-flight requests, and `signal` cancellation rejects the call rather than returning a partial result.
The injected `clock` controls deadlines and waits for offline verification in [the collection tests](../test/graph-collections.test.ts).
Use request IDs and structured errors, never raw dependency noise or secrets.
[v1.0](https://learn.microsoft.com/en-us/graph/api/overview?view=graph-rest-1.0) is GA; [beta](https://learn.microsoft.com/en-us/graph/api/overview?view=graph-rest-beta) can break and is not recommended as a production dependency.


## Initial later-write operations

Slice IDs and dependencies are defined in the [dispatch plan](https://github.com/knowttl/mg-axi/blob/archive/internal-docs/docs/build-plan.md).

| Slice | Operation and permission | Material constraints |
|---|---|---|
| WRITE-01 Membership | [POST /groups/{id}/members/$ref](https://learn.microsoft.com/en-us/graph/api/group-post-members?view=graph-rest-1.0) | Shipped; supported targets and permission requirements are documented in [write and permission reference](writes.md). |
| WRITE-02 Account state | [PATCH /users/{id}](https://learn.microsoft.com/en-us/graph/api/user-update?view=graph-rest-1.0) | Shipped; account-state usage, permissions and sensitive-target role hierarchy are documented in [write and permission reference](writes.md). |
| WRITE-03 Revoke sessions | [POST /users/{id}/revokeSignInSessions](https://learn.microsoft.com/en-us/graph/api/user-revokesigninsessions?view=graph-rest-1.0) | Shipped; usage, permissions, limitations and unknown-outcome handling are documented in [write and permission reference](writes.md); implementation: [entra-user-revoke-sessions](../src/entra-user-revoke-sessions.ts). |
| WRITE-04 CA policy update | [PATCH /identity/conditionalAccess/policies/{id}](https://learn.microsoft.com/en-us/graph/api/conditionalaccesspolicy-update?view=graph-rest-1.0) | Shipped; usage, permissions, lockout gates and concurrency limitations are documented in [write and permission reference](writes.md). |
| WRITE-05 Risk dismissal | [POST /identityProtection/riskyUsers/dismiss](https://learn.microsoft.com/en-us/graph/api/riskyuser-dismiss?view=graph-rest-1.0) | Shipped; single-user dismissal usage, permissions and P2/role guidance are documented in [write and permission reference](writes.md). |


Each write ships independently after the shared coordinator and its own contract pass offline checks.
The table describes permission choices, not automatic consent or authority.

The WRITE-01 implementation in [entra-group-member-add](../src/entra-group-member-add.ts) classifies membership adds as disruptive; command usage, enablement and permission requirements are owned by [write and permission reference](writes.md).
The $ref body carries exactly `{"@odata.id": "https://graph.microsoft.com/v1.0/directoryObjects/<user-id>"}`; both identifiers must be object IDs.
The user is verified through `GET:/users/{user-id}` with `$select=id` before preview or no-op detection and again before sending; failed or malformed user reads block the operation.
Graph decides role-assignable groups.
When `isAssignableToRole` is true, missing or malformed, the preview warns that the group may grant directory roles and that Graph needs RoleManagement.ReadWrite.Directory and Privileged Role Administrator.
That preview prints a `riskAcknowledgement` digest, and execution needs `--acknowledge-risk <digest>` as well as `--confirm`.
A hosted run follows the [hosted rules](configuration.md#hosted-rules) instead, where such a group is refused.
Desired state is read through `GET:/groups/{group-id}/members` in the preview and rechecked before the single send; an incomplete member window proceeds to the POST where a duplicate 400 lands as a no-op.

The WRITE-04 implementation in [entra-ca-policy-update](../src/entra-ca-policy-update.ts) supplies a READ-03 policy-show reread callback to the coordinator, reapplying lockout gates on each fresh effective policy before the single send.
Its reviewed fields, diff and no-op behavior, confirmation, lockout requirements, permissions and concurrency limitations are owned by [write and permission reference](writes.md).
