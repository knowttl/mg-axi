import { encode } from "@toon-format/toon";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, statSync, writeFileSync } from "node:fs";
import { homedir, tmpdir } from "node:os";
import { dirname, join, relative, isAbsolute, sep } from "node:path";
import { AxiError, computeSessionStartHookUpdate, installSessionStartHooks, runAxiCli, type InstallSessionStartHooksOptions } from "axi-sdk-js";
import { LEAVES, home, groupHelp, leafHelp, operationFor, resolveCommand, DESCRIPTION, TOP_LEVEL_HELP } from "./catalogue.js";
import { VERSION } from "./version.js";
import { Profiles } from "./profiles.js";
import { skillHint } from "./skill-hint.js";
import { authStatus } from "./auth-status.js";
import { redactSecrets } from "./redact.js";
import { queryHunting } from "./security-hunting.js";
import { readMailFolders } from "./mail-folders.js";
import { readMailMessages } from "./mail-messages.js";
import { showMailMessage } from "./mail-message-show.js";
import { readMailMetadata } from "./mail-metadata.js";
import { writeMailMessages } from "./mail-message-writes.js";
import { writeMailFolders } from "./mail-folder-writes.js";
import { writeMailRules } from "./mail-rule-writes.js";
import { downloadMail, type BinaryTransport } from "./mail-download.js";
import { KqlValidationError } from "./kql.js";
import { ResponseShapeError } from "./response-shape-error.js";
import { GraphSession, MAX_CURSOR_BYTES, type GraphTransport } from "./graph-session.js";
import { listUsers, showUser } from "./entra-users.js";
import { updateUserAccount } from "./entra-user-update.js";
import { revokeUserSessions } from "./entra-user-revoke-sessions.js";
import { createMutationCoordinator, mutationFetchTransport, type MutationTransport } from "./mutations.js";
import { TRANSITIVE_OPERATION, listGroupMemberOf, listGroupMembers, listGroups, showGroup } from "./entra-groups.js";
import { listDirectoryRoles, showDirectoryRole, listDirectoryRoleTemplates, showDirectoryRoleTemplate, listRoleMembers, listScopedMembers, showScopedMember, listScopedRoleMemberships, showScopedRoleMembership, listRoleAssignments, listPimEligible, listPimActive } from "./entra-roles.js";
import { listGroupAssignmentSchedules, showGroupAssignmentSchedule, listGroupAssignmentInstances, showGroupAssignmentInstance, listGroupEligibilitySchedules, showGroupEligibilitySchedule, listGroupEligibilityInstances, showGroupEligibilityInstance, listGroupEligibilityRequests, showGroupEligibilityRequest } from "./entra-group-pim.js";
import { listAdministrativeUnitMembers, listAdministrativeUnits, listDevicePeople, listDevices, showAdministrativeUnit, showDevice } from "./entra-directory.js";
import { listSignIns, showSignIn, listDirectoryAudits, showDirectoryAudit, listProvisioning, showProvisioning } from "./entra-audit-logs.js";
import { listApplicationFederatedCredentials, listApplicationOwners, listApplications, listServicePrincipalAssignedTo, listServicePrincipalFederatedCredentials, listServicePrincipalOwners, listServicePrincipals, showApplication, showApplicationFederatedCredential, showServicePrincipal, showServicePrincipalAppRoleAssignment, showServicePrincipalAssignedTo, showServicePrincipalFederatedCredential } from "./entra-apps.js";
import { listAppRoleAssignments, listOAuth2Grants } from "./entra-grants.js";
import { listRiskyUsers, showRiskyUser, listRiskDetections, showRiskDetection, listRiskyServicePrincipals, showRiskyServicePrincipal, listRiskyServicePrincipalHistory, showRiskyServicePrincipalHistory, listServicePrincipalRiskDetections, showServicePrincipalRiskDetection } from "./entra-risk.js";
import { dismissRiskyUser } from "./entra-risk-dismiss.js";
import { correlateRiskDetection } from "./entra-risk.js";
import { listPolicies, showPolicy, listNamedLocations, showNamedLocation, listAuthStrengthPolicies, showAuthStrengthPolicy, listCombinationConfigurations, showCombinationConfiguration, listAuthMethodModes, showAuthMethodMode, listTemplates, showTemplate, listAuthContexts, showAuthContext, listDeletedPolicies, showDeletedPolicy, listDeletedNamedLocations, showDeletedNamedLocation } from "./entra-conditional-access.js";
import { listBrandingLocalizations, listOrganizations, showBranding, showBrandingLocalization, showOrganization } from "./entra-organization.js";
import { updateCaPolicy } from "./entra-ca-policy-update.js";
import { listDomains, showDomain, listVerificationDnsRecords, showVerificationDnsRecord, listServiceConfigurationRecords, showServiceConfigurationRecord, listDomainDnsRecords, showDomainDnsRecord } from "./entra-domains.js";
import { listCertificateAuthPkis, showCertificateAuthPki, countCertificateAuthPkis, listCertificateAuthorities, showCertificateAuthority, countCertificateAuthorities } from "./entra-certificate-auth.js";
import { listSubscriptions, showSubscription, countSubscriptions } from "./entra-subscriptions.js";
import { listSynchronizations, showSynchronization } from "./entra-on-premises-synchronization.js";
import { listAgreements, showAgreement, listAgreementAcceptances, showAgreementAcceptance, listAcceptances, showAcceptance } from "./entra-terms-of-use.js";
import { listDirectoryObjects, showDirectoryObject, countDirectoryObjects } from "./entra-directory-objects.js";
import { listDeletedItems, showDeletedItem, countDeletedItems } from "./entra-deleted-items.js";
import { listContacts, showContact, countContacts, showContactManager, listContactDirectReports, showContactDirectReport, countContactDirectReports, castDirectReports, listContactMemberOf, showContactMemberOf, countContactMemberOf, transitMembership, castMembership } from "./entra-contacts.js";
import { countContracts, listContracts, showContract } from "./entra-contracts.js";
import { listDelegatedAdminCustomers, showDelegatedAdminCustomer, listDelegatedAdminRelationships, showDelegatedAdminRelationship, listDelegatedAdminAccessAssignments, showDelegatedAdminAccessAssignment, listDelegatedAdminOperations, showDelegatedAdminOperation, listDelegatedAdminRequests, showDelegatedAdminRequest, listDelegatedAdminServiceManagementDetails, showDelegatedAdminServiceManagementDetail, countDelegatedAdminCustomers, countDelegatedAdminServiceManagementDetails, countDelegatedAdminRelationships, countDelegatedAdminAccessAssignments, countDelegatedAdminOperations, countDelegatedAdminRequests } from "./entra-delegated-admin.js";
import { listMultiTenantOrganizationTenants, showMultiTenantOrganization, showMultiTenantOrganizationJoinRequest, countMultiTenantOrganizationTenants } from "./entra-multi-tenant-organization.js";
import { showTenantInformation } from "./entra-tenant-information.js";
import { countLifecyclePolicies, listLifecyclePolicies, showLifecyclePolicy, countSettingTemplates, listSettingTemplates, showSettingTemplate } from "./entra-group-lifecycle.js";
import { listAttributeSets, showAttributeSet, countAttributeSets, listCustomSecurityAttributeDefinitions, showCustomSecurityAttributeDefinition, countCustomSecurityAttributeDefinitions, listAllowedValues, showAllowedValue, countAllowedValues } from "./entra-custom-security-attributes.js";
import { listIdentityProviders, showIdentityProvider, countIdentityProviders, availableIdentityProviderTypes } from "./entra-identity-providers.js";
import { listFederationConfigurations, showFederationConfiguration, countFederationConfigurations, availableFederationProviderTypes } from "./entra-federation-configurations.js";
import { listDataPolicyOperations, showDataPolicyOperation, countDataPolicyOperations } from "./entra-data-policy-operations.js";
import { listFraudProtectionProviders, showFraudProtectionProvider, countFraudProtectionProviders, listWafProviders, showWafProvider, countWafProviders, listWafVerifications, showWafVerification, countWafVerifications, showVerificationProvider } from "./entra-risk-prevention.js";
import { listDefinitions, showDefinition, listInstances, showInstance, listDecisions, showDecision, listContactedReviewers, showContactedReviewer, listStages, showStage } from "./entra-access-reviews.js";
import { listCatalogs, showCatalog, countCatalogs, listAccessPackages, showAccessPackage, countAccessPackages, listAssignmentPolicies, showAssignmentPolicy, countAssignmentPolicies, listResourceRoleScopes, showResourceRoleScope, countResourceRoleScopes, listAssignments, showAssignment, countAssignments, listAssignmentRequests, showAssignmentRequest, countAssignmentRequests } from "./entra-entitlement-management.js";
import { listWorkflows, showWorkflow, countWorkflows, listWorkflowTemplates, showWorkflowTemplate, countWorkflowTemplates, listTaskDefinitions, showTaskDefinition, countTaskDefinitions, showLifecycleSettings, listRuns, showRun, countRuns, listUserProcessingResults, showUserProcessingResult, countUserProcessingResults, listSubjectProcessingResults, showSubjectProcessingResult, countSubjectProcessingResults, listTaskReports, showTaskReport, countTaskReports, showTaskReportTask, showTaskReportTaskDefinition, listRunUserProcessingResults, showRunUserProcessingResult, countRunUserProcessingResults, listRunSubjectProcessingResults, showRunSubjectProcessingResult, countRunSubjectProcessingResults, listRunTaskProcessingResults, showRunTaskProcessingResult, countRunTaskProcessingResults } from "./entra-lifecycle-workflows.js";
import { listAuthenticationMethods, listRegistrationDetails } from "./entra-auth-methods.js";
import { addGroupMember } from "./entra-group-member-add.js";
import { fetchTransport } from "./api.js";
import { doctorTargets, runDoctor } from "./doctor.js";
import { setupView } from "./setup.js";
import { invocation } from "./invocation.js";
import type { DelegatedAuth } from "./auth.js";
import type { ApplicationAuth } from "./app-auth.js";

function localHome(name?: string, config?: string) {
  const output = home();
  const store = new Profiles(config);
  let selected: ReturnType<Profiles["resolve"]> | undefined;
  try {
    selected = store.resolve(name);
    output.profile = selected.name;
    output.tenant = selected.profile.tenantId;
    output.domains = [{ name: "entra", status: selected.profile.enabledPacks.includes("entra") ? "enabled" : "disabled",
      summary: "Local profile configuration only; no Graph request made" }];
    if (selected.profile.enabledPacks.includes("security")) output.domains.push({ name: "security", status: "enabled", summary: "Defender XDR hunting; local configuration only, no Graph request made" });
    if (selected.profile.enabledPacks.includes("mail")) output.domains.push({ name: "mail", status: "enabled", summary: "Mailbox reads and gated message tag, flag and mark; local configuration only, no Graph request made" });
  } catch (error) {
    if ((name?.trim() ? name : undefined) || !(error instanceof AxiError) || !["PROFILE_REQUIRED", "PROFILE_AMBIGUOUS"].includes(error.code)) throw error;
    if (error.code === "PROFILE_AMBIGUOUS") {
      output.profile = "unavailable: no default profile selected";
      output.domains = [{ name: "entra", status: "unavailable", summary: "Local configuration only; select a profile to see enabled domains" }];
    }
  }
  output.help.unshift("npx -y @knowttl/mg-axi profile list", "npx -y @knowttl/mg-axi auth login --help");
  // Point agents at the installable skill until it is installed for their host.
  const hint = skillHint();
  if (hint !== undefined) output.help.push(hint);
  return { output, selected };
}

// One dispatch for the hook installer: resolve the sibling hook entry point
// installed next to this binary and register it as the SessionStart command
// for Claude Code, Codex and OpenCode through the SDK. No config, profile,
// transport or network is involved; the hook itself prints the local-only
// summary from src/hook.ts. Install failures throw loudly; hook failures
// never do.
function runSetupHooks(): Record<string, unknown> {
  const hookPath = join(dirname(realpathSync(process.argv[1] ?? "")), "mg-axi-hook.js");
  if (!existsSync(hookPath)) {
    throw new AxiError("Cannot locate the mg-axi-hook entry point", "HOOK_INSTALL_FAILED", [
      "Reinstall @knowttl/mg-axi so dist/bin/mg-axi-hook.js sits next to the main entry point",
      "Run mg-axi setup hooks again after reinstalling",
    ]);
  }
  const target = realpathSync(hookPath);
  const temporaryRoots = [tmpdir(), "/tmp", "/var/tmp"].map(path => existsSync(path) ? realpathSync(path) : path);
  const inTemporaryDirectory = temporaryRoots.some(root => {
    const path = relative(root, target);
    return path === "" || (path !== ".." && !path.startsWith(`..${sep}`) && !isAbsolute(path));
  });
  let inWorktree = false;
  for (let directory = dirname(target); directory !== dirname(directory); directory = dirname(directory)) {
    const gitPath = join(directory, ".git");
    if (existsSync(gitPath) && statSync(gitPath).isFile()) inWorktree = true;
  }
  if (inTemporaryDirectory || inWorktree || /(?:^|[/\\])(?:\.no-mistakes|\.treehouse|worktrees)(?:[/\\]|$)/.test(target)) {
    throw new AxiError("Cannot install hooks from a temporary directory or worktree", "HOOK_INSTALL_FAILED", [
      "Install @knowttl/mg-axi globally, then run mg-axi setup hooks from that installation",
    ]);
  }
  const failures = installHooksWithoutCodexConfig(homedir(), {
    marker: "mg-axi-hook",
    execPath: target,
    binaryNames: ["mg-axi-hook"],
    distEntrypoints: ["dist/bin/mg-axi-hook.js"],
  });
  if (failures.length > 0) {
    throw new AxiError("Failed to install mg-axi agent hooks", "HOOK_INSTALL_FAILED", failures);
  }
  return {
    hooks: { status: "installed", integrations: "Claude Code, Codex, OpenCode" },
    help: [
      "Restart your agent session to receive mg-axi ambient context",
      "mg-axi does not edit ~/.codex/config.toml, so Codex skips the hook if that file sets features.hooks = false",
    ],
  };
}

// The SDK installer also edits ~/.codex/config.toml and has no option to skip
// it. Run it against an empty temporary home only to learn the hook command and
// the OpenCode plugin it generates, then apply the SDK's own JSON update to the
// real files. Every update is prepared before the first write.
function installHooksWithoutCodexConfig(home: string, options: Omit<InstallSessionStartHooksOptions, "homeDir" | "onError"> & { marker: string }): string[] {
  const pluginPath = join(".config", "opencode", "plugins", `axi-${options.marker}.js`);
  const scratch = mkdtempSync(join(tmpdir(), "mg-axi-hooks-"));
  const failures: string[] = [];
  let command: unknown;
  let plugin: string | undefined;
  try {
    installSessionStartHooks({ ...options, homeDir: scratch, onError: (message) => { failures.push(message.replaceAll(scratch, "<empty home>")); } });
    const codexHooks = join(scratch, ".codex", "hooks.json");
    command = existsSync(codexHooks) ? JSON.parse(readFileSync(codexHooks, "utf8")).hooks?.SessionStart?.[0]?.hooks?.[0]?.command : undefined;
    plugin = existsSync(join(scratch, pluginPath)) ? readFileSync(join(scratch, pluginPath), "utf8") : undefined;
  } finally {
    rmSync(scratch, { recursive: true, force: true });
  }
  if (failures.length > 0) return failures.map(message => `axi-sdk-js could not generate the hooks in an empty home: ${message}`);
  if (typeof command !== "string" || plugin === undefined) return [`axi-sdk-js installed no hooks for ${options.execPath}`];
  const managed = plugin.slice(3, plugin.indexOf("\n"));
  const updates: { path: string; content: string }[] = [];
  for (const path of [join(home, ".claude", "settings.json"), join(home, ".codex", "hooks.json"), join(home, pluginPath)]) {
    try {
      const current = existsSync(path) ? readFileSync(path, "utf8") : undefined;
      let next = plugin;
      if (path.endsWith(".json")) {
        const [updated, changed] = computeSessionStartHookUpdate(current === undefined ? {} : JSON.parse(current), { marker: options.marker, command });
        next = changed ? `${JSON.stringify(updated, null, 2)}\n` : current ?? "";
      } else if (current !== undefined && !current.includes(managed)) {
        failures.push(`${path}: refusing to overwrite unmanaged OpenCode plugin`);
      }
      if (next !== current) updates.push({ path, content: next });
    } catch (error) {
      failures.push(failure(path, error));
    }
  }
  if (failures.length > 0) return [...failures, "Nothing was written"];
  const unwritten = new Set<string>();
  for (const { path, content } of updates) {
    try {
      mkdirSync(dirname(path), { recursive: true });
      writeFileSync(path, content);
    } catch (error) {
      failures.push(failure(path, error));
      unwritten.add(path);
    }
  }
  if (failures.length === 0) return [];
  const written = updates.map(update => update.path).filter(path => !unwritten.has(path));
  return [...failures, `Written: ${written.join(", ") || "none"}`, `Not written: ${[...unwritten].join(", ")}`, "Fix the cause, then run mg-axi setup hooks again"];
}

function failure(path: string, error: unknown): string {
  return `${path}: ${error instanceof Error ? error.message : String(error)}`;
}

// Test seam over true external boundaries only: the packaged dispatch stays
// identical while offline journeys substitute fixture credential services and
// transports. Production callers pass no overrides and reach MSAL + HTTPS.
export interface DispatchOverrides {
  transport?: GraphTransport;
  mutationTransport?: MutationTransport;
  binaryTransport?: BinaryTransport;
  delegated?: DelegatedAuth;
  application?: ApplicationAuth;
  journalPath?: string;
}

async function readCursor(cursor: string | undefined): Promise<string | undefined> {
  if (cursor !== "-") return cursor;
  const chunks: Buffer[] = [];
  let bytes = 0;
  for await (const chunk of process.stdin) {
    const buffer = Buffer.from(chunk);
    bytes += buffer.length;
    if (bytes > MAX_CURSOR_BYTES) throw new AxiError(`Collection cursor exceeds ${MAX_CURSOR_BYTES} bytes`, "VALIDATION_ERROR", ["Use a cursor within the supported size ceiling"]);
    chunks.push(buffer);
  }
  return Buffer.concat(chunks).toString("utf8");
}

export async function executeArgv(argv: string[], overrides: DispatchOverrides = {}): Promise<string | Record<string, unknown>> {
  if (argv.at(-1) === "--help" && argv.slice(0, -1).every(word => !word.startsWith("-"))) {
    const path = argv.slice(0, -1).join(" ");
    const help = groupHelp(path);
    if (help) {
      const found = LEAVES.find(item => item.path === path);
      if (!found) return help;
      return `${leafHelp(found)}\n${help.split("\n").slice(1).join("\n")}`;
    }
  }
  const { leaf, flags, positional } = resolveCommand(argv);
  if (flags.help) {
    const group = groupHelp(leaf.path);
    if (!group) return leafHelp(leaf);
    return `${leafHelp(leaf)}\n${group.split("\n").slice(1).join("\n")}`;
  }
  if (leaf.path === "home") {
    const name = flags.profile as string | undefined;
    const config = flags.config as string | undefined;
    const { output, selected } = localHome(name, config);
    if (flags.offline || !selected) return output;
    const { liveHome } = await import("./home.js");
    return liveHome(output, selected, overrides, config);
  }
  if (leaf.path.startsWith("mail ")) {
    if (flags["api-version"] !== undefined && flags["api-version"] !== "v1.0") throw new AxiError("Mail supports Graph v1.0 only", "VALIDATION_ERROR", [leafHelp(leaf)]);
    const selected = new Profiles(flags.config as string | undefined).resolve(flags.profile as string | undefined);
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    if (flags.cursor !== undefined) flags.cursor = (await readCursor(String(flags.cursor)))!;
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    if (["mail attachment save", "mail message export"].includes(leaf.path)) {
      const coordinator = createMutationCoordinator({ profile: selected.profile, delegated, application,
        transport: overrides.mutationTransport ?? mutationFetchTransport, binaryTransport: overrides.binaryTransport, journalPath: overrides.journalPath });
      return downloadMail(coordinator, flags, leaf.path === "mail attachment save", leafHelp(leaf));
    }
    if (["mail rule create", "mail rule update", "mail rule delete", "mail folder create", "mail folder delete", "mail category create", "mail message tag", "mail message flag", "mail message mark", "mail message move", "mail message copy", "mail message trash"].includes(leaf.path)) {
      const coordinator = createMutationCoordinator({ profile: selected.profile, delegated, application,
        transport: overrides.mutationTransport ?? mutationFetchTransport, journalPath: overrides.journalPath });
      const result = leaf.path.startsWith("mail message ")
        ? await writeMailMessages({ session, coordinator, profile: selected.profile, flags, action: leaf.path.split(" ")[2]!, help: leafHelp(leaf) })
        : leaf.path.startsWith("mail rule ")
          ? await writeMailRules({ session, coordinator, profile: selected.profile, flags, command: leaf.path, help: leafHelp(leaf) })
          : await writeMailFolders({ session, coordinator, profile: selected.profile, flags, command: leaf.path, help: leafHelp(leaf) });
      if (result.complete === false) process.exitCode = 1;
      return result;
    }
    if (leaf.path === "mail message list") return readMailMessages(session, flags, selected.profile, leafHelp(leaf));
    if (leaf.path === "mail message show") return showMailMessage(session, flags, selected.profile, leafHelp(leaf));
    if (!["mail folder list", "mail folder show"].includes(leaf.path)) return readMailMetadata(session, flags, selected.profile, leaf.path, leafHelp(leaf));
    return readMailFolders(session, flags, selected.profile, leaf.path === "mail folder show", leafHelp(leaf));
  }
  if (leaf.path === "security hunting query") {
    if (flags["api-version"] !== undefined && flags["api-version"] !== "v1.0") throw new AxiError("Hunting supports Graph v1.0 only", "VALIDATION_ERROR", [leafHelp(leaf)]);
    const selected = new Profiles(flags.config as string | undefined).resolve(flags.profile as string | undefined);
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    return queryHunting(new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport }), flags, selected.profile);
  }
  const profiles = new Profiles(flags.config as string | undefined);
  if (leaf.path === "config path") return { config: profiles.path };
  if (leaf.path === "profile create") {
    const credentialFlags = ["certificate-thumbprint-sha256", "client-secret-env", "client-secret-file", "certificate-key-file", "certificate-key-env", "federated-token-file"];
    if (String(flags.mode ?? "delegated") !== "application" && (flags.federated || credentialFlags.some(name => flags[name] !== undefined))) throw new AxiError("Certificate, client-secret and federated credentials belong to application profiles; pass --mode application", "VALIDATION_ERROR", [leafHelp(leaf)]);
    const optional = (name: string) => flags[name] === undefined ? undefined : String(flags[name]);
    return profiles.create(String(flags.name), String(flags.tenant), String(flags.client), String(flags.cloud), !!flags["allow-device-code"],
    String(flags.mode ?? "delegated") === "application"
      ? { certificateThumbprint: optional("certificate-thumbprint-sha256"), federated: !!flags.federated, clientSecretEnv: optional("client-secret-env"), clientSecretFile: optional("client-secret-file"), certificateKeyFile: optional("certificate-key-file"), certificateKeyEnv: optional("certificate-key-env"), federatedTokenFile: optional("federated-token-file") }
      : undefined);
  }
  if (leaf.path === "profile list") {
    const items = profiles.list();
    return items.length ? { profiles: items, help: ["npx -y @knowttl/mg-axi profile show --profile <name>", "npx -y @knowttl/mg-axi auth login --help"] } : { profiles: "0 profiles configured", help: ["npx -y @knowttl/mg-axi profile create --help"] };
  }
  if (leaf.path === "profile show") return profiles.resolve(flags.profile as string | undefined);
  if (leaf.path === "auth status") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    profiles.verifyPermissions();
    return authStatus(selected.name, selected.profile);
  }
  if (leaf.path === "setup") return setupView(profiles);
  if (leaf.path === "setup hooks") return runSetupHooks();
  if (leaf.path === "doctor") {
    const names = doctorTargets(profiles, flags.profile as string | undefined);
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    // A failing profile still reports its bounded read on stdout; the
    // nonzero exit travels through process state, never the payload.
    const selected = names.length === 1 ? profiles.resolve(flags.profile as string | undefined) : undefined;
    const result = await runDoctor({ store: profiles, names, session, selected });
    if (result.failed) process.exitCode = 1;
    return result.output;
  }
  if (leaf.path === "login" || leaf.path === "auth login" || leaf.path === "auth logout") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    if (selected.profile.mode !== "delegated") throw new AxiError("Application profiles authenticate with client credentials; interactive login is unavailable", "VALIDATION_ERROR", ["mg-axi profile show --profile <name>", "Application tokens are acquired silently with the configured Graph .default audience"]);
    const { DelegatedAuth } = await import("./auth.js");
    const { MsalProvider } = await import("./msal-provider.js");
    const service = overrides.delegated ?? new DelegatedAuth(new MsalProvider());
    return { profile: selected.name, ...await (leaf.path === "auth logout" ? service.logout(selected.profile) : service.login(selected.profile, String(flags.method ?? "browser"), String(flags.scopes).split(","))) };
  }
  if (leaf.path === "entra conditional-access policy list" || leaf.path === "entra conditional-access policy show" || leaf.path === "entra conditional-access named-location list" || leaf.path === "entra conditional-access named-location show" || leaf.path === "entra conditional-access auth-strength-policy list" || leaf.path === "entra conditional-access auth-strength-policy show" || leaf.path === "entra conditional-access combination-configuration list" || leaf.path === "entra conditional-access combination-configuration show" || leaf.path === "entra conditional-access auth-method-mode list" || leaf.path === "entra conditional-access auth-method-mode show" || leaf.path === "entra conditional-access template list" || leaf.path === "entra conditional-access template show" || leaf.path === "entra conditional-access auth-context list" || leaf.path === "entra conditional-access auth-context show" || leaf.path === "entra conditional-access deleted-policy list" || leaf.path === "entra conditional-access deleted-policy show" || leaf.path === "entra conditional-access deleted-named-location list" || leaf.path === "entra conditional-access deleted-named-location show") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    if (flags.cursor !== undefined) flags.cursor = (await readCursor(String(flags.cursor)))!;
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra conditional-access policy list": return listPolicies(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access policy show": return showPolicy(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access named-location list": return listNamedLocations(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access named-location show": return showNamedLocation(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access auth-strength-policy list": return listAuthStrengthPolicies(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access auth-strength-policy show": return showAuthStrengthPolicy(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access combination-configuration list": return listCombinationConfigurations(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access combination-configuration show": return showCombinationConfiguration(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access auth-method-mode list": return listAuthMethodModes(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access auth-method-mode show": return showAuthMethodMode(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access template list": return listTemplates(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access auth-context list": return listAuthContexts(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access auth-context show": return showAuthContext(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access deleted-policy list": return listDeletedPolicies(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access deleted-policy show": return showDeletedPolicy(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access deleted-named-location list": return listDeletedNamedLocations(session, flags, selected.profile, operation, help, selected.name);
      case "entra conditional-access deleted-named-location show": return showDeletedNamedLocation(session, flags, selected.profile, operation, help, selected.name);
      default: return showTemplate(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra access-review definition list" || leaf.path === "entra access-review definition show" || leaf.path === "entra access-review instance list" || leaf.path === "entra access-review instance show" || leaf.path === "entra access-review decision list" || leaf.path === "entra access-review decision show" || leaf.path === "entra access-review contacted-reviewer list" || leaf.path === "entra access-review contacted-reviewer show" || leaf.path === "entra access-review stage list" || leaf.path === "entra access-review stage show") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    if (flags.cursor !== undefined) flags.cursor = (await readCursor(String(flags.cursor)))!;
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra access-review definition list": return listDefinitions(session, flags, selected.profile, operation, help, selected.name);
      case "entra access-review definition show": return showDefinition(session, flags, selected.profile, operation, help, selected.name);
      case "entra access-review instance list": return listInstances(session, flags, selected.profile, operation, help, selected.name);
      case "entra access-review instance show": return showInstance(session, flags, selected.profile, operation, help, selected.name);
      case "entra access-review decision show": return showDecision(session, flags, selected.profile, operation, help, selected.name);
      case "entra access-review contacted-reviewer list": return listContactedReviewers(session, flags, selected.profile, operation, help, selected.name);
      case "entra access-review contacted-reviewer show": return showContactedReviewer(session, flags, selected.profile, operation, help, selected.name);
      case "entra access-review stage list": return listStages(session, flags, selected.profile, operation, help, selected.name);
      case "entra access-review stage show": return showStage(session, flags, selected.profile, operation, help, selected.name);
      default: return listDecisions(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra entitlement catalog list" || leaf.path === "entra entitlement catalog show" || leaf.path === "entra entitlement catalog count" || leaf.path === "entra entitlement access-package list" || leaf.path === "entra entitlement access-package show" || leaf.path === "entra entitlement access-package count" || leaf.path === "entra entitlement assignment-policy list" || leaf.path === "entra entitlement assignment-policy show" || leaf.path === "entra entitlement assignment-policy count" || leaf.path === "entra entitlement resource-role-scope list" || leaf.path === "entra entitlement resource-role-scope show" || leaf.path === "entra entitlement resource-role-scope count" || leaf.path === "entra entitlement assignment list" || leaf.path === "entra entitlement assignment show" || leaf.path === "entra entitlement assignment count" || leaf.path === "entra entitlement assignment-request list" || leaf.path === "entra entitlement assignment-request show" || leaf.path === "entra entitlement assignment-request count") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Entitlement-management reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    if (flags.cursor !== undefined) flags.cursor = (await readCursor(String(flags.cursor)))!;
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra entitlement catalog list": return listCatalogs(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement catalog show": return showCatalog(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement catalog count": return countCatalogs(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement access-package list": return listAccessPackages(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement access-package show": return showAccessPackage(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement access-package count": return countAccessPackages(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement assignment-policy list": return listAssignmentPolicies(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement assignment-policy show": return showAssignmentPolicy(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement assignment-policy count": return countAssignmentPolicies(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement resource-role-scope list": return listResourceRoleScopes(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement resource-role-scope show": return showResourceRoleScope(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement assignment list": return listAssignments(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement assignment show": return showAssignment(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement assignment count": return countAssignments(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement assignment-request list": return listAssignmentRequests(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement assignment-request show": return showAssignmentRequest(session, flags, selected.profile, operation, help, selected.name);
      case "entra entitlement assignment-request count": return countAssignmentRequests(session, flags, selected.profile, operation, help, selected.name);
      default: return countResourceRoleScopes(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra lifecycle workflow list" || leaf.path === "entra lifecycle workflow show" || leaf.path === "entra lifecycle workflow count" || leaf.path === "entra lifecycle workflow-template list" || leaf.path === "entra lifecycle workflow-template show" || leaf.path === "entra lifecycle workflow-template count" || leaf.path === "entra lifecycle task-definition list" || leaf.path === "entra lifecycle task-definition show" || leaf.path === "entra lifecycle task-definition count" || leaf.path === "entra lifecycle settings show" || leaf.path === "entra lifecycle run list" || leaf.path === "entra lifecycle run show" || leaf.path === "entra lifecycle run count" || leaf.path === "entra lifecycle user-processing-result list" || leaf.path === "entra lifecycle user-processing-result show" || leaf.path === "entra lifecycle user-processing-result count" || leaf.path === "entra lifecycle subject-processing-result list" || leaf.path === "entra lifecycle subject-processing-result show" || leaf.path === "entra lifecycle subject-processing-result count" || leaf.path === "entra lifecycle task-report list" || leaf.path === "entra lifecycle task-report show" || leaf.path === "entra lifecycle task-report count" || leaf.path === "entra lifecycle task-report task show" || leaf.path === "entra lifecycle task-report task-definition show" || leaf.path === "entra lifecycle run user-processing-result list" || leaf.path === "entra lifecycle run user-processing-result show" || leaf.path === "entra lifecycle run user-processing-result count" || leaf.path === "entra lifecycle run subject-processing-result list" || leaf.path === "entra lifecycle run subject-processing-result show" || leaf.path === "entra lifecycle run subject-processing-result count" || leaf.path === "entra lifecycle run task-processing-result list" || leaf.path === "entra lifecycle run task-processing-result show" || leaf.path === "entra lifecycle run task-processing-result count") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Lifecycle-workflow reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    if (flags.cursor !== undefined) flags.cursor = (await readCursor(String(flags.cursor)))!;
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra lifecycle workflow list": return listWorkflows(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle workflow show": return showWorkflow(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle workflow count": return countWorkflows(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle workflow-template list": return listWorkflowTemplates(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle workflow-template show": return showWorkflowTemplate(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle workflow-template count": return countWorkflowTemplates(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle task-definition list": return listTaskDefinitions(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle task-definition show": return showTaskDefinition(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle task-definition count": return countTaskDefinitions(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run list": return listRuns(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run show": return showRun(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run count": return countRuns(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle user-processing-result list": return listUserProcessingResults(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle user-processing-result show": return showUserProcessingResult(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle user-processing-result count": return countUserProcessingResults(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle subject-processing-result list": return listSubjectProcessingResults(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle subject-processing-result show": return showSubjectProcessingResult(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle subject-processing-result count": return countSubjectProcessingResults(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle task-report list": return listTaskReports(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle task-report show": return showTaskReport(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle task-report count": return countTaskReports(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle task-report task show": return showTaskReportTask(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle task-report task-definition show": return showTaskReportTaskDefinition(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run user-processing-result list": return listRunUserProcessingResults(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run user-processing-result show": return showRunUserProcessingResult(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run user-processing-result count": return countRunUserProcessingResults(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run subject-processing-result list": return listRunSubjectProcessingResults(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run subject-processing-result show": return showRunSubjectProcessingResult(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run subject-processing-result count": return countRunSubjectProcessingResults(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run task-processing-result list": return listRunTaskProcessingResults(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run task-processing-result show": return showRunTaskProcessingResult(session, flags, selected.profile, operation, help, selected.name);
      case "entra lifecycle run task-processing-result count": return countRunTaskProcessingResults(session, flags, selected.profile, operation, help, selected.name);
      default: return showLifecycleSettings(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (["api post", "api put", "api patch", "api delete"].includes(leaf.path)) {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const { DelegatedAuth } = await import("./auth.js");
    const { ApplicationAuth } = await import("./app-auth.js");
    const { MsalProvider } = await import("./msal-provider.js");
    const { MsalApplicationProvider } = await import("./msal-app-provider.js");
    let payload: unknown;
    if (flags.body !== undefined) {
      try { payload = JSON.parse(String(flags.body)); } catch { throw new AxiError("Invalid JSON body", "VALIDATION_ERROR"); }
    }
    const session = new GraphSession({ delegated: overrides.delegated ?? new DelegatedAuth(new MsalProvider()), application: overrides.application ?? new ApplicationAuth(new MsalApplicationProvider()), transport: overrides.transport ?? fetchTransport });
    return session.rawWrite({ profile: selected.profile, method: leaf.path.slice(4).toUpperCase() as "POST" | "PUT" | "PATCH" | "DELETE", version: String(flags["api-version"] ?? "v1.0"), path: positional!, query: flags.query === undefined ? undefined : String(flags.query), payload, scopes: flags.scopes === undefined ? undefined : String(flags.scopes).split(",").map(scope => scope.trim()).filter(Boolean), transport: overrides.mutationTransport ?? mutationFetchTransport });
  }
  if (leaf.path === "api get") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const { runApiGet } = await import("./api.js");
    const { DelegatedAuth } = await import("./auth.js");
    const { ApplicationAuth } = await import("./app-auth.js");
    const { MsalProvider } = await import("./msal-provider.js");
    const { MsalApplicationProvider } = await import("./msal-app-provider.js");
    const cursor = await readCursor(flags.cursor === undefined ? undefined : String(flags.cursor));
    return runApiGet({
      path: positional!,
      apiVersion: String(flags["api-version"] ?? "v1.0"),
      odata: flags.odata === undefined ? undefined : String(flags.odata),
      query: flags.query === undefined ? undefined : String(flags.query),
      cursor,
      scopes: flags.scopes === undefined ? undefined : String(flags.scopes),
      limit: flags.all ? undefined : flags.limit === undefined ? 100 : Number(flags.limit),
      full: !!flags.full,
      profile: selected.profile,
    }, {
      delegated: new DelegatedAuth(new MsalProvider()),
      application: new ApplicationAuth(new MsalApplicationProvider()),
      transport: fetchTransport,
    });
  }
  if (leaf.path === "entra user list" || leaf.path === "entra user show") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    return leaf.path === "entra user list"
      ? listUsers(session, flags, selected.profile, operation, leafHelp(leaf), selected.name)
      : showUser(session, flags, selected.profile, operation, leafHelp(leaf), selected.name);
  }
  if (leaf.path === "entra user update") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const readLeaf = LEAVES.find(item => item.path === "entra user show")!;
    const readOperation = operationFor(readLeaf, "v1.0");
    if (!readOperation || readOperation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${readLeaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const coordinator = createMutationCoordinator({
      profile: selected.profile,
      delegated,
      application,
      transport: overrides.mutationTransport ?? mutationFetchTransport,
      ...(overrides.journalPath !== undefined ? { journalPath: overrides.journalPath } : {}),
    });
    return updateUserAccount({
      session,
      coordinator,
      flags,
      profile: selected.profile,
      profileName: selected.name,
      readOperation,
      help: leafHelp(leaf),
    });
  }
  if (leaf.path === "entra user revoke-sessions") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "POST") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const readLeaf = LEAVES.find(item => item.path === "entra user show")!;
    const readOperation = operationFor(readLeaf, "v1.0");
    if (!readOperation || readOperation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${readLeaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const coordinator = createMutationCoordinator({
      profile: selected.profile,
      delegated,
      application,
      transport: overrides.mutationTransport ?? mutationFetchTransport,
      ...(overrides.journalPath !== undefined ? { journalPath: overrides.journalPath } : {}),
    });
    return revokeUserSessions({
      session,
      coordinator,
      flags,
      profile: selected.profile,
      profileName: selected.name,
      readOperation,
      help: leafHelp(leaf),
    });
  }
  if (leaf.path === "entra conditional-access policy update") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const readLeaf = LEAVES.find(item => item.path === "entra conditional-access policy show")!;
    const readOperation = operationFor(readLeaf, "v1.0");
    if (!readOperation || readOperation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${readLeaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const coordinator = createMutationCoordinator({
      profile: selected.profile,
      delegated,
      application,
      transport: overrides.mutationTransport ?? mutationFetchTransport,
      ...(overrides.journalPath !== undefined ? { journalPath: overrides.journalPath } : {}),
    });
    return updateCaPolicy({
      session,
      coordinator,
      flags,
      profile: selected.profile,
      profileName: selected.name,
      readOperation,
      help: leafHelp(leaf),
    });
  }
  if (leaf.path === "entra user authentication-method list" || leaf.path === "entra registration list") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    return leaf.path === "entra user authentication-method list"
      ? listAuthenticationMethods(session, flags, selected.profile, operation, help, selected.name)
      : listRegistrationDetails(session, flags, selected.profile, operation, help, selected.name);
  }
  if (leaf.path === "entra group list" || leaf.path === "entra group show" || leaf.path === "entra group member list" || leaf.path === "entra group member-of list") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const template = flags.transitive === true
      ? (() => {
        const alternate = TRANSITIVE_OPERATION[leaf.operation!];
        if (!alternate) throw new AxiError("--transitive is available for group member and member-of lists only", "VALIDATION_ERROR", [leafHelp(leaf)]);
        return alternate;
      })()
      : leaf.operation!;
    const operation = operationFor({ ...leaf, operation: template }, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    if (leaf.path === "entra group list") return listGroups(session, flags, selected.profile, operation, leafHelp(leaf), selected.name);
    if (leaf.path === "entra group show") return showGroup(session, flags, selected.profile, operation, leafHelp(leaf), selected.name);
    return leaf.path === "entra group member list"
      ? listGroupMembers(session, flags, selected.profile, operation, leafHelp(leaf), selected.name)
      : listGroupMemberOf(session, flags, selected.profile, operation, leafHelp(leaf), selected.name);
  }
  if (leaf.path === "entra group member add") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "POST") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    return addGroupMember({
      session,
      profile: selected.profile,
      delegated,
      application,
      transport: overrides.mutationTransport ?? mutationFetchTransport,
      flags,
      profileName: selected.name,
      help: leafHelp(leaf),
    });
  }
  if (leaf.path === "entra directory-role list" || leaf.path === "entra directory-role show" || leaf.path === "entra directory-role-template list" || leaf.path === "entra directory-role-template show" || leaf.path === "entra directory-role member list" || leaf.path === "entra directory-role scoped-member list" || leaf.path === "entra directory-role scoped-member show" || leaf.path === "entra scoped-role-membership list" || leaf.path === "entra scoped-role-membership show" || leaf.path === "entra role-assignment list" || leaf.path === "entra pim eligible list" || leaf.path === "entra pim active list"
    || leaf.path === "entra pim group-assignment-schedule list" || leaf.path === "entra pim group-assignment-schedule show"
    || leaf.path === "entra pim group-assignment-instance list" || leaf.path === "entra pim group-assignment-instance show"
    || leaf.path === "entra pim group-eligibility-schedule list" || leaf.path === "entra pim group-eligibility-schedule show"
    || leaf.path === "entra pim group-eligibility-instance list" || leaf.path === "entra pim group-eligibility-instance show"
    || leaf.path === "entra pim group-eligibility-request list" || leaf.path === "entra pim group-eligibility-request show"
    || leaf.path === "entra device list" || leaf.path === "entra device show"
    || leaf.path === "entra device owners" || leaf.path === "entra device users"
    || leaf.path === "entra administrative-unit list" || leaf.path === "entra administrative-unit show"
    || leaf.path === "entra administrative-unit member list") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra directory-role list": return listDirectoryRoles(session, flags, selected.profile, operation, help, selected.name);
      case "entra directory-role show": return showDirectoryRole(session, flags, selected.profile, operation, help, selected.name);
      case "entra directory-role-template list": return listDirectoryRoleTemplates(session, flags, selected.profile, operation, help, selected.name);
      case "entra directory-role-template show": return showDirectoryRoleTemplate(session, flags, selected.profile, operation, help, selected.name);
      case "entra directory-role member list": return listRoleMembers(session, flags, selected.profile, operation, help, selected.name);
      case "entra directory-role scoped-member list": return listScopedMembers(session, flags, selected.profile, operation, help, selected.name);
      case "entra directory-role scoped-member show": return showScopedMember(session, flags, selected.profile, operation, help, selected.name);
      case "entra scoped-role-membership list": return listScopedRoleMemberships(session, flags, selected.profile, operation, help, selected.name);
      case "entra scoped-role-membership show": return showScopedRoleMembership(session, flags, selected.profile, operation, help, selected.name);
      case "entra role-assignment list": return listRoleAssignments(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim eligible list": return listPimEligible(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim active list": return listPimActive(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim group-assignment-schedule list": return listGroupAssignmentSchedules(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim group-assignment-schedule show": return showGroupAssignmentSchedule(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim group-assignment-instance list": return listGroupAssignmentInstances(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim group-assignment-instance show": return showGroupAssignmentInstance(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim group-eligibility-schedule list": return listGroupEligibilitySchedules(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim group-eligibility-schedule show": return showGroupEligibilitySchedule(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim group-eligibility-instance list": return listGroupEligibilityInstances(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim group-eligibility-instance show": return showGroupEligibilityInstance(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim group-eligibility-request list": return listGroupEligibilityRequests(session, flags, selected.profile, operation, help, selected.name);
      case "entra pim group-eligibility-request show": return showGroupEligibilityRequest(session, flags, selected.profile, operation, help, selected.name);
      case "entra device list": return listDevices(session, flags, selected.profile, operation, help, selected.name);
      case "entra device show": return showDevice(session, flags, selected.profile, operation, help, selected.name);
      case "entra device owners":
      case "entra device users": return listDevicePeople(session, flags, selected.profile, operation, help, positional!, leaf.path.endsWith("owners") ? "owners" : "users");
      case "entra administrative-unit list": return listAdministrativeUnits(session, flags, selected.profile, operation, help, selected.name);
      case "entra administrative-unit show": return showAdministrativeUnit(session, flags, selected.profile, operation, help, selected.name);
      default: return listAdministrativeUnitMembers(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra organization list" || leaf.path === "entra organization show"
    || leaf.path === "entra organization branding show"
    || leaf.path === "entra organization branding-localization list" || leaf.path === "entra organization branding-localization show") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra organization list": return listOrganizations(session, flags, selected.profile, operation, help, selected.name);
      case "entra organization show": return showOrganization(session, flags, selected.profile, operation, help, selected.name);
      case "entra organization branding show": return showBranding(session, flags, selected.profile, operation, help, selected.name);
      case "entra organization branding-localization list": return listBrandingLocalizations(session, flags, selected.profile, operation, help, selected.name);
      default: return showBrandingLocalization(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra sign-in list" || leaf.path === "entra sign-in show" || leaf.path === "entra directory-audit list" || leaf.path === "entra directory-audit show" || leaf.path === "entra provisioning list" || leaf.path === "entra provisioning show" || leaf.path === "entra application list" || leaf.path === "entra application show" || leaf.path === "entra service-principal list" || leaf.path === "entra service-principal show" || leaf.path === "entra application owner list" || leaf.path === "entra service-principal owner list" || leaf.path === "entra application federated-credential list" || leaf.path === "entra application federated-credential show" || leaf.path === "entra service-principal federated-credential list" || leaf.path === "entra service-principal federated-credential show" || leaf.path === "entra service-principal app-role-assigned-to list" || leaf.path === "entra service-principal app-role-assigned-to show" || leaf.path === "entra service-principal app-role-assignment show") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    if ((leaf.path.startsWith("entra sign-in ") || leaf.path.startsWith("entra directory-audit ") || leaf.path.startsWith("entra provisioning ")) && flags.cursor !== undefined) flags.cursor = (await readCursor(String(flags.cursor)))!;
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra sign-in list": return listSignIns(session, flags, selected.profile, operation, help, selected.name);
      case "entra sign-in show": return showSignIn(session, flags, selected.profile, operation, help, selected.name);
      case "entra directory-audit list": return listDirectoryAudits(session, flags, selected.profile, operation, help, selected.name);
      case "entra directory-audit show": return showDirectoryAudit(session, flags, selected.profile, operation, help, selected.name);
      case "entra provisioning list": return listProvisioning(session, flags, selected.profile, operation, help, selected.name);
      case "entra provisioning show": return showProvisioning(session, flags, selected.profile, operation, help, selected.name);
      case "entra application list": return listApplications(session, flags, selected.profile, operation, help, selected.name);
      case "entra application show": return showApplication(session, flags, selected.profile, operation, help, selected.name);
      case "entra service-principal list": return listServicePrincipals(session, flags, selected.profile, operation, help, selected.name);
      case "entra service-principal show": return showServicePrincipal(session, flags, selected.profile, operation, help, selected.name);
      case "entra application owner list": return listApplicationOwners(session, flags, selected.profile, operation, help, selected.name);
      case "entra application federated-credential list": return listApplicationFederatedCredentials(session, flags, selected.profile, operation, help, selected.name);
      case "entra application federated-credential show": return showApplicationFederatedCredential(session, flags, selected.profile, operation, help, selected.name);
      case "entra service-principal federated-credential list": return listServicePrincipalFederatedCredentials(session, flags, selected.profile, operation, help, selected.name);
      case "entra service-principal federated-credential show": return showServicePrincipalFederatedCredential(session, flags, selected.profile, operation, help, selected.name);
      case "entra service-principal app-role-assigned-to list": return listServicePrincipalAssignedTo(session, flags, selected.profile, operation, help, selected.name);
      case "entra service-principal app-role-assigned-to show": return showServicePrincipalAssignedTo(session, flags, selected.profile, operation, help, selected.name);
      case "entra service-principal app-role-assignment show": return showServicePrincipalAppRoleAssignment(session, flags, selected.profile, operation, help, selected.name);
      default: return listServicePrincipalOwners(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra service-principal oauth2-grant list" || leaf.path === "entra service-principal app-role-assignment list") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }

    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    return leaf.path === "entra service-principal oauth2-grant list"
      ? listOAuth2Grants(session, flags, selected.profile, operation, help, selected.name)
      : listAppRoleAssignments(session, flags, selected.profile, operation, help, selected.name);
  }
  if (leaf.path === "entra risky-user dismiss") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const readLeaf = LEAVES.find(item => item.path === "entra risky-user show")!;
    const readOperation = operationFor(readLeaf, "v1.0");
    if (!readOperation || readOperation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${readLeaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const coordinator = createMutationCoordinator({
      profile: selected.profile,
      delegated,
      application,
      transport: overrides.mutationTransport ?? mutationFetchTransport,
      ...(overrides.journalPath !== undefined ? { journalPath: overrides.journalPath } : {}),
    });
    return dismissRiskyUser({
      session,
      coordinator,
      flags,
      profile: selected.profile,
      profileName: selected.name,
      readOperation,
      help: leafHelp(leaf),
    });
  }
  if (leaf.path === "entra risky-user list" || leaf.path === "entra risky-user show" || leaf.path === "entra risk-detection list" || leaf.path === "entra risk-detection show" || leaf.path === "entra risk-detection correlate" || leaf.path === "entra risky-service-principal list" || leaf.path === "entra risky-service-principal show" || leaf.path === "entra risky-service-principal history list" || leaf.path === "entra risky-service-principal history show" || leaf.path === "entra service-principal-risk-detection list" || leaf.path === "entra service-principal-risk-detection show") {
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    if (flags.cursor !== undefined) flags.cursor = (await readCursor(String(flags.cursor)))!;
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra risky-user list": return listRiskyUsers(session, flags, selected.profile, operation, help, selected.name);
      case "entra risky-user show": return showRiskyUser(session, flags, selected.profile, operation, help, selected.name);
      case "entra risk-detection list": return listRiskDetections(session, flags, selected.profile, operation, help, selected.name);
      case "entra risk-detection show": return showRiskDetection(session, flags, selected.profile, operation, help, selected.name);
      case "entra risk-detection correlate": return correlateRiskDetection(session, flags, selected.profile, operation, help, selected.name);
      case "entra risky-service-principal list": return listRiskyServicePrincipals(session, flags, selected.profile, operation, help, selected.name);
      case "entra risky-service-principal show": return showRiskyServicePrincipal(session, flags, selected.profile, operation, help, selected.name);
      case "entra risky-service-principal history list": return listRiskyServicePrincipalHistory(session, flags, selected.profile, operation, help, selected.name);
      case "entra risky-service-principal history show": return showRiskyServicePrincipalHistory(session, flags, selected.profile, operation, help, selected.name);
      case "entra service-principal-risk-detection list": return listServicePrincipalRiskDetections(session, flags, selected.profile, operation, help, selected.name);
      default: return showServicePrincipalRiskDetection(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra domain list" || leaf.path === "entra domain show"
    || leaf.path === "entra domain verification-dns-record list" || leaf.path === "entra domain verification-dns-record show"
    || leaf.path === "entra domain service-configuration-record list" || leaf.path === "entra domain service-configuration-record show"
    || leaf.path === "entra domain-dns-record list" || leaf.path === "entra domain-dns-record show") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Domain reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra domain list": return listDomains(session, flags, selected.profile, operation, help, selected.name);
      case "entra domain show": return showDomain(session, flags, selected.profile, operation, help, selected.name);
      case "entra domain verification-dns-record list": return listVerificationDnsRecords(session, flags, selected.profile, operation, help, selected.name);
      case "entra domain verification-dns-record show": return showVerificationDnsRecord(session, flags, selected.profile, operation, help, selected.name);
      case "entra domain service-configuration-record list": return listServiceConfigurationRecords(session, flags, selected.profile, operation, help, selected.name);
      case "entra domain service-configuration-record show": return showServiceConfigurationRecord(session, flags, selected.profile, operation, help, selected.name);
      case "entra domain-dns-record list": return listDomainDnsRecords(session, flags, selected.profile, operation, help, selected.name);
      default: return showDomainDnsRecord(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra certificate-auth-pki list" || leaf.path === "entra certificate-auth-pki show" || leaf.path === "entra certificate-auth-pki count"
    || leaf.path === "entra certificate-authority list" || leaf.path === "entra certificate-authority show" || leaf.path === "entra certificate-authority count") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Certificate-auth reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra certificate-auth-pki list": return listCertificateAuthPkis(session, flags, selected.profile, operation, help, selected.name);
      case "entra certificate-auth-pki show": return showCertificateAuthPki(session, flags, selected.profile, operation, help, selected.name);
      case "entra certificate-auth-pki count": return countCertificateAuthPkis(session, flags, selected.profile, operation, help, selected.name);
      case "entra certificate-authority list": return listCertificateAuthorities(session, flags, selected.profile, operation, help, selected.name);
      case "entra certificate-authority show": return showCertificateAuthority(session, flags, selected.profile, operation, help, selected.name);
      default: return countCertificateAuthorities(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra subscription list" || leaf.path === "entra subscription show" || leaf.path === "entra subscription count") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Subscription reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra subscription list": return listSubscriptions(session, flags, selected.profile, operation, help, selected.name);
      case "entra subscription show": return showSubscription(session, flags, selected.profile, operation, help, selected.name);
      default: return countSubscriptions(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra on-premises-synchronization list" || leaf.path === "entra on-premises-synchronization show") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("On-premises-synchronization reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra on-premises-synchronization list": return listSynchronizations(session, flags, selected.profile, operation, help, selected.name);
      default: return showSynchronization(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra agreement list" || leaf.path === "entra agreement show"
    || leaf.path === "entra agreement acceptance list" || leaf.path === "entra agreement acceptance show"
    || leaf.path === "entra agreement-acceptance list" || leaf.path === "entra agreement-acceptance show") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Terms-of-use reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra agreement list": return listAgreements(session, flags, selected.profile, operation, help, selected.name);
      case "entra agreement show": return showAgreement(session, flags, selected.profile, operation, help, selected.name);
      case "entra agreement acceptance list": return listAgreementAcceptances(session, flags, selected.profile, operation, help, selected.name);
      case "entra agreement acceptance show": return showAgreementAcceptance(session, flags, selected.profile, operation, help, selected.name);
      case "entra agreement-acceptance list": return listAcceptances(session, flags, selected.profile, operation, help, selected.name);
      default: return showAcceptance(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra directory-object list" || leaf.path === "entra directory-object show" || leaf.path === "entra directory-object count") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Directory-object reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra directory-object list": return listDirectoryObjects(session, flags, selected.profile, operation, help, selected.name);
      case "entra directory-object show": return showDirectoryObject(session, flags, selected.profile, operation, help, selected.name);
      default: return countDirectoryObjects(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra deleted-user list" || leaf.path === "entra deleted-user count"
    || leaf.path === "entra deleted-group list" || leaf.path === "entra deleted-group count"
    || leaf.path === "entra deleted-application list" || leaf.path === "entra deleted-application count"
    || leaf.path === "entra deleted-service-principal list" || leaf.path === "entra deleted-service-principal count"
    || leaf.path === "entra deleted-administrative-unit list" || leaf.path === "entra deleted-administrative-unit count"
    || leaf.path === "entra deleted-item show") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Deleted-item reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra deleted-item show": return showDeletedItem(session, flags, selected.profile, operation, help, selected.name);
      case "entra deleted-user count":
      case "entra deleted-group count":
      case "entra deleted-application count":
      case "entra deleted-service-principal count":
      case "entra deleted-administrative-unit count": return countDeletedItems(session, flags, selected.profile, operation, help, selected.name);
      default: return listDeletedItems(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra contact list" || leaf.path === "entra contact show" || leaf.path === "entra contact count"
    || leaf.path === "entra contact show-manager" || leaf.path === "entra contact list-direct-reports"
    || leaf.path === "entra contact show-direct-report" || leaf.path === "entra contact count-direct-reports"
    || leaf.path === "entra contact list-member-of" || leaf.path === "entra contact show-member-of"
    || leaf.path === "entra contact count-member-of") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Contact reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const isMembership = leaf.path === "entra contact list-member-of" || leaf.path === "entra contact show-member-of"
      || leaf.path === "entra contact count-member-of";
    // --transitive selects the transitiveMemberOf route on member-of reads
    // and --as selects the typed-cast route; anything else is refused before
    // credentials and never falls back silently.
    const routed = isMembership && flags.transitive === true ? transitMembership(leaf.operation!, leafHelp(leaf)) : leaf.operation!;
    const template = flags.as === undefined ? routed
      : isMembership ? castMembership(routed, flags.as, leafHelp(leaf)) : castDirectReports(routed, flags.as, leafHelp(leaf));
    const operation = operationFor({ ...leaf, operation: template }, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra contact list": return listContacts(session, flags, selected.profile, operation, help, selected.name);
      case "entra contact show": return showContact(session, flags, selected.profile, operation, help, selected.name);
      case "entra contact show-manager": return showContactManager(session, flags, selected.profile, operation, help, selected.name);
      case "entra contact list-direct-reports": return listContactDirectReports(session, flags, selected.profile, operation, help, selected.name);
      case "entra contact show-direct-report": return showContactDirectReport(session, flags, selected.profile, operation, help, selected.name);
      case "entra contact list-member-of": return listContactMemberOf(session, flags, selected.profile, operation, help, selected.name);
      case "entra contact show-member-of": return showContactMemberOf(session, flags, selected.profile, operation, help, selected.name);
      case "entra contact count-member-of": return countContactMemberOf(session, flags, selected.profile, operation, help, selected.name);
      case "entra contact count": return countContacts(session, flags, selected.profile, operation, help, selected.name);
      default: return countContactDirectReports(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra group-lifecycle-policy list" || leaf.path === "entra group-lifecycle-policy show" || leaf.path === "entra group-lifecycle-policy count"
    || leaf.path === "entra group-setting-template list" || leaf.path === "entra group-setting-template show" || leaf.path === "entra group-setting-template count") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Group lifecycle policy and setting-template reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra group-lifecycle-policy list": return listLifecyclePolicies(session, flags, selected.profile, operation, help, selected.name);
      case "entra group-lifecycle-policy show": return showLifecyclePolicy(session, flags, selected.profile, operation, help, selected.name);
      case "entra group-lifecycle-policy count": return countLifecyclePolicies(session, flags, selected.profile, operation, help, selected.name);
      case "entra group-setting-template list": return listSettingTemplates(session, flags, selected.profile, operation, help, selected.name);
      case "entra group-setting-template show": return showSettingTemplate(session, flags, selected.profile, operation, help, selected.name);
      default: return countSettingTemplates(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra attribute-set list" || leaf.path === "entra attribute-set show" || leaf.path === "entra attribute-set count"
    || leaf.path === "entra custom-security-attribute-definition list" || leaf.path === "entra custom-security-attribute-definition show" || leaf.path === "entra custom-security-attribute-definition count"
    || leaf.path === "entra allowed-value list" || leaf.path === "entra allowed-value show" || leaf.path === "entra allowed-value count") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Custom-security-attribute reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra attribute-set list": return listAttributeSets(session, flags, selected.profile, operation, help, selected.name);
      case "entra attribute-set show": return showAttributeSet(session, flags, selected.profile, operation, help, selected.name);
      case "entra attribute-set count": return countAttributeSets(session, flags, selected.profile, operation, help, selected.name);
      case "entra custom-security-attribute-definition list": return listCustomSecurityAttributeDefinitions(session, flags, selected.profile, operation, help, selected.name);
      case "entra custom-security-attribute-definition show": return showCustomSecurityAttributeDefinition(session, flags, selected.profile, operation, help, selected.name);
      case "entra custom-security-attribute-definition count": return countCustomSecurityAttributeDefinitions(session, flags, selected.profile, operation, help, selected.name);
      case "entra allowed-value list": return listAllowedValues(session, flags, selected.profile, operation, help, selected.name);
      case "entra allowed-value show": return showAllowedValue(session, flags, selected.profile, operation, help, selected.name);
      default: return countAllowedValues(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra contract list" || leaf.path === "entra contract show" || leaf.path === "entra contract count") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Contract reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra contract list": return listContracts(session, flags, selected.profile, operation, help, selected.name);
      case "entra contract show": return showContract(session, flags, selected.profile, operation, help, selected.name);
      default: return countContracts(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra delegated-admin-customer list" || leaf.path === "entra delegated-admin-customer show" || leaf.path === "entra delegated-admin-relationship list" || leaf.path === "entra delegated-admin-relationship show" || leaf.path === "entra delegated-admin-relationship list-access-assignments" || leaf.path === "entra delegated-admin-relationship show-access-assignment" || leaf.path === "entra delegated-admin-relationship list-operations" || leaf.path === "entra delegated-admin-relationship show-operation" || leaf.path === "entra delegated-admin-relationship list-requests" || leaf.path === "entra delegated-admin-relationship show-request" || leaf.path === "entra delegated-admin-customer list-service-management-details" || leaf.path === "entra delegated-admin-customer show-service-management-detail" || leaf.path === "entra delegated-admin-customer count" || leaf.path === "entra delegated-admin-customer count-service-management-details" || leaf.path === "entra delegated-admin-relationship count" || leaf.path === "entra delegated-admin-relationship count-access-assignments" || leaf.path === "entra delegated-admin-relationship count-operations" || leaf.path === "entra delegated-admin-relationship count-requests") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Delegated-admin reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra delegated-admin-customer list": return listDelegatedAdminCustomers(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-customer show": return showDelegatedAdminCustomer(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship list": return listDelegatedAdminRelationships(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship show": return showDelegatedAdminRelationship(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship list-access-assignments": return listDelegatedAdminAccessAssignments(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship show-access-assignment": return showDelegatedAdminAccessAssignment(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship list-operations": return listDelegatedAdminOperations(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship show-operation": return showDelegatedAdminOperation(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship list-requests": return listDelegatedAdminRequests(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship show-request": return showDelegatedAdminRequest(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-customer list-service-management-details": return listDelegatedAdminServiceManagementDetails(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-customer count": return countDelegatedAdminCustomers(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-customer count-service-management-details": return countDelegatedAdminServiceManagementDetails(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship count": return countDelegatedAdminRelationships(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship count-access-assignments": return countDelegatedAdminAccessAssignments(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship count-operations": return countDelegatedAdminOperations(session, flags, selected.profile, operation, help, selected.name);
      case "entra delegated-admin-relationship count-requests": return countDelegatedAdminRequests(session, flags, selected.profile, operation, help, selected.name);
      default: return showDelegatedAdminServiceManagementDetail(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra multi-tenant-organization show" || leaf.path === "entra multi-tenant-organization join-request show" || leaf.path === "entra multi-tenant-organization tenant list" || leaf.path === "entra multi-tenant-organization tenant count") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Multi-tenant-organization reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra multi-tenant-organization show": return showMultiTenantOrganization(session, flags, selected.profile, operation, help, selected.name);
      case "entra multi-tenant-organization join-request show": return showMultiTenantOrganizationJoinRequest(session, flags, selected.profile, operation, help, selected.name);
      case "entra multi-tenant-organization tenant list": return listMultiTenantOrganizationTenants(session, flags, selected.profile, operation, help, selected.name);
      default: return countMultiTenantOrganizationTenants(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra tenant-information show") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Tenant-information lookups support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    return showTenantInformation(session, flags, selected.profile, operation, help, selected.name);
  }
  if (leaf.path === "entra identity-provider list" || leaf.path === "entra identity-provider show" || leaf.path === "entra identity-provider count" || leaf.path === "entra identity-provider available-types") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Identity-provider reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra identity-provider list": return listIdentityProviders(session, flags, selected.profile, operation, help, selected.name);
      case "entra identity-provider show": return showIdentityProvider(session, flags, selected.profile, operation, help, selected.name);
      case "entra identity-provider available-types": return availableIdentityProviderTypes(session, flags, selected.profile, operation, help);
      default: return countIdentityProviders(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra federation-configuration list" || leaf.path === "entra federation-configuration show" || leaf.path === "entra federation-configuration count" || leaf.path === "entra federation-configuration available-types") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Federation-configuration reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra federation-configuration list": return listFederationConfigurations(session, flags, selected.profile, operation, help, selected.name);
      case "entra federation-configuration show": return showFederationConfiguration(session, flags, selected.profile, operation, help, selected.name);
      case "entra federation-configuration available-types": return availableFederationProviderTypes(session, flags, selected.profile, operation, help);
      default: return countFederationConfigurations(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra data-policy-operation list" || leaf.path === "entra data-policy-operation show" || leaf.path === "entra data-policy-operation count") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Data-policy-operation reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra data-policy-operation list": return listDataPolicyOperations(session, flags, selected.profile, operation, help, selected.name);
      case "entra data-policy-operation show": return showDataPolicyOperation(session, flags, selected.profile, operation, help, selected.name);
      default: return countDataPolicyOperations(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  if (leaf.path === "entra fraud-protection-provider list" || leaf.path === "entra fraud-protection-provider show" || leaf.path === "entra fraud-protection-provider count" || leaf.path === "entra web-application-firewall-provider list" || leaf.path === "entra web-application-firewall-provider show" || leaf.path === "entra web-application-firewall-provider count" || leaf.path === "entra web-application-firewall-verification list" || leaf.path === "entra web-application-firewall-verification show" || leaf.path === "entra web-application-firewall-verification count" || leaf.path === "entra web-application-firewall-verification provider show") {
    if (String(flags["api-version"] ?? "v1.0") !== "v1.0") {
      throw new AxiError("Risk-prevention reads support v1.0 only; beta needs its own review", "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    const selected = profiles.resolve(flags.profile as string | undefined);
    const operation = operationFor(leaf, "v1.0");
    if (!operation || operation.method !== "GET") {
      throw new AxiError(`Unknown catalogued Graph operation for ${leaf.path}`, "VALIDATION_ERROR", [leafHelp(leaf)]);
    }
    let delegated = overrides.delegated;
    let application = overrides.application;
    if (!delegated) {
      const { DelegatedAuth: Service } = await import("./auth.js");
      const { MsalProvider } = await import("./msal-provider.js");
      delegated = new Service(new MsalProvider());
    }
    if (!application) {
      const { ApplicationAuth: Service } = await import("./app-auth.js");
      const { MsalApplicationProvider } = await import("./msal-app-provider.js");
      application = new Service(new MsalApplicationProvider());
    }
    const session = new GraphSession({ delegated, application, transport: overrides.transport ?? fetchTransport });
    const help = leafHelp(leaf);
    switch (leaf.path) {
      case "entra fraud-protection-provider list": return listFraudProtectionProviders(session, flags, selected.profile, operation, help, selected.name);
      case "entra fraud-protection-provider show": return showFraudProtectionProvider(session, flags, selected.profile, operation, help, selected.name);
      case "entra fraud-protection-provider count": return countFraudProtectionProviders(session, flags, selected.profile, operation, help);
      case "entra web-application-firewall-provider list": return listWafProviders(session, flags, selected.profile, operation, help, selected.name);
      case "entra web-application-firewall-provider show": return showWafProvider(session, flags, selected.profile, operation, help, selected.name);
      case "entra web-application-firewall-provider count": return countWafProviders(session, flags, selected.profile, operation, help);
      case "entra web-application-firewall-verification list": return listWafVerifications(session, flags, selected.profile, operation, help, selected.name);
      case "entra web-application-firewall-verification show": return showWafVerification(session, flags, selected.profile, operation, help, selected.name);
      case "entra web-application-firewall-verification count": return countWafVerifications(session, flags, selected.profile, operation, help);
      default: return showVerificationProvider(session, flags, selected.profile, operation, help, selected.name);
    }
  }
  const operation = operationFor(leaf, String(flags["api-version"] ?? "v1.0"));
  throw new AxiError(`Command is not executable: ${operation?.disposition ?? "unavailable"} (${operation?.owningSlice ?? "no inventory mapping"})`, "NOT_IMPLEMENTED", [leafHelp(leaf)]);
}

export async function main() {
  const { command } = invocation();
  // Rewrite only command positions so prose such as "outside mg-axi scope" keeps the product name.
  const commandWords = [...new Set(LEAVES.map(leaf => leaf.path.split(" ")[0]))].join("|");
  const commandPrefix = new RegExp(`(^|[ \`])(?:npx -y @knowttl\\/mg-axi|mg-axi)(?= (?:--|(?:${commandWords})(?![\\w-])))`, "g");
  const hints = (values: string[]) => values.map(value => value.includes("\n") ? value
    : value.replace(commandPrefix, (_match, prefix: string) => `${prefix}${command}`));
  const withHints = (output: string | Record<string, unknown>) => {
    if (typeof output !== "string" && Array.isArray(output.help)) return { ...output, help: hints(output.help) };
    return output;
  };
  const stderrWrite = process.stderr.write.bind(process.stderr) as (...args: unknown[]) => boolean;
  process.stderr.write = ((chunk: string | Uint8Array, ...args: unknown[]) => stderrWrite(redactSecrets(typeof chunk === "string" ? chunk : Buffer.from(chunk).toString("utf8")), ...args)) as typeof process.stderr.write;
  await runAxiCli({
    description: DESCRIPTION,
    version: VERSION,
    topLevelHelp: TOP_LEVEL_HELP,
    // Strict resolution owns leaf help, so SDK help cannot bypass validation.
    argv: ["dispatch"],
    stdout: { write: (value: string) => process.stdout.write(redactSecrets(value)) },
    home: () => withHints(localHome()),
    commands: {
      dispatch: async () => {
        if (process.argv.length === 3 && process.argv[2] === "--help") return TOP_LEVEL_HELP;
        return withHints(await executeArgv(process.argv.slice(2)));
      },
    },
    formatError: error => ({
      output: `${redactSecrets(encode(error instanceof AxiError ? { error: error.message, code: error.code, ...(error instanceof ResponseShapeError ? error.diagnostics : {}), ...(error instanceof KqlValidationError ? { diagnostics: error.diagnostics } : {}), help: hints(error.suggestions) } : { error: "Unable to run mg-axi", help: hints(["mg-axi --help"]) }))}\n`,
      exitCode: error instanceof AxiError && error.code === "VALIDATION_ERROR" ? 2 : 1,
    }),
  });
}
