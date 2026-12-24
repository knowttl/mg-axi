# Contributing

Use Node.js 24 or later and the pinned pnpm 10.34.6.
From the checkout root, install dependencies and run the local checks:

```sh
node tools/isolated-home.ts --network corepack pnpm install --frozen-lockfile --ignore-scripts --config.confirm-modules-purge=false
node tools/run-python-tests.ts install
corepack pnpm build
corepack pnpm lint
corepack pnpm test
corepack pnpm run docs:check
```

Tests use synthetic credentials and fake transports, without signing in or contacting real tenants.
The test command runs in a temporary home, strips credential and agent-session environment markers and limits concurrency to four files.
It then runs the Python discovery tool tests with `tools/run-python-tests.ts`, which reads the dependencies installed into `.pydeps` by the setup block.
The setup uses pip when the selected Python has it and uv otherwise, so one of them must be installed.
For a focused test, build first, then run `node tools/isolated-home.ts node --test test/isolated-home.test.ts` (substitute the relevant test file).
Never use real credentials, services or tenant data for validation.

Before opening a pull request, run all four checks above and describe the behavior changed and the validation performed.
Pull requests rely on local validation; there is no GitHub test CI.
The merge gate runs `corepack pnpm run test:selective` (dependency setup, build, lint, docs check and tests) and an independent review before merge.
The release workflow runs the same `test:selective` command again before publishing, as described under releases.

The agent skill, command reference, capability report and investigation guide are generated.
After changing the command catalogue, documentation template (including `src/docs.ts` for the investigation guide) or discovery inventory, run `corepack pnpm run docs:generate`, then `corepack pnpm run docs:check`.
Do not edit generated files or `CHANGELOG.md` by hand.
Keep changes focused and add regression tests for observable behavior.

Canonical source: knowttl/bstack revision feeccb1e6f1ae119bf4c74277c8bad328b05afe8, skills/verification/references/testing.md.
<!-- BEGIN canonical test-quality rules -->
**Test quality.** Write and review every test against these rules.
Tests are never required first; a change is verified end to end against the behaviour the user expects.

1. Trust upstream invariants: do not test states that types, schemas or database constraints already rule out.
   Test invalid input only at the boundary that validates it.
2. Assert outcomes from an agreed source (spec, domain rule, ground-truth fixture), never values copied from what the code returns today.
3. Mock only true external boundaries, with schema-valid or recorded payloads.
   Never mock in-process code.
   Delete tests that only check how a mock was set up or called, unless that call is the requirement.
4. Test through the public interface: no private helpers, internal state or internal call counts.
5. Every assertion must be able to fail when the behaviour breaks: no existence-, type- or constant-only assertions.

Exempt: validation-boundary tests, contract tests against an agreed schema or recording, and regression tests that cite the bug they reproduce.
<!-- END canonical test-quality rules -->

## Documentation ownership

README.md owns the overview, installation and first actions.
The command catalogue generates skills/mg-axi/SKILL.md and docs/commands.md as the complete leaf references, and `src/docs.ts` generates docs/agent-guide.md as the compact investigation entry point.
Detailed authorization, paging and pack behavior live in docs/.

## Versioning and releases

During 0.x development, feature changes produce patch releases under the current [release configuration](release-please-config.json).
Minor versions are cut intentionally.
The deprecated top-level `login` and `AZURE_FEDERATED_TOKEN_FILE` aliases remain supported through the next intentionally cut minor release and become eligible for removal after that release.
Patch releases do not expire either alias.
A release is published only after the required checks pass on the exact commit being released.
The [release workflow](.github/workflows/release-please.yml) runs `corepack pnpm run test:selective` on the tagged commit in a `verify` job with read-only repository access.
Only after it passes does the `publish` job build that tag and publish it with npm provenance, unless the version is already published.
If `verify` fails, nothing is published.
Fix the cause on `main` and merge the next release PR, or re-run the failed jobs of that workflow run if the failure did not come from the tagged code.
The checks above must still pass before merge.
