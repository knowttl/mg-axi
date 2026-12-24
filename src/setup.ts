import { hostedText, LEAVES } from "./catalogue.js";
import { Profiles } from "./profiles.js";
import { invocation } from "./invocation.js";
import { leafEffect, skillWriteLabels } from "./docs.js";

// PACK-01: explicit release setup guidance. The setup view is offline: it
// reads the selected configuration file, describes installation and the
// supported Entra read surface, and points at the generated skill and
// capability report. It writes nothing, signs in nowhere and installs no
// hooks; ordinary commands never gain installation side effects. See
// README.md for the release notes and skills/mg-axi/SKILL.md for the
// installable skill.
// EXT-01b document gate (D2): the capability prose lists the shipped read
// families, driven from the catalogue in catalogue order, so a merged read
// slice extends the sentence without touching this template. Paths outside
// the known prefixes fall back to their two-segment leaf key and are never
// silently omitted from the list.
const READ_FAMILY_PREFIXES: ReadonlyArray<readonly [string, string]> = [
  ["entra user", "user"],
  ["entra registration", "registration"],
  ["entra group", "group"],
  ["entra directory-role-template", "directory-role/PIM"],
  ["entra directory-role", "directory-role/PIM"],
  ["entra scoped-role-membership", "directory-role/PIM"],
  ["entra role-assignment", "directory-role/PIM"],
  ["entra pim", "directory-role/PIM"],
  ["entra device", "device"],
  ["entra administrative-unit", "administrative-unit"],
  ["entra organization", "organization and branding"],
  ["entra domain", "domain and domain DNS"],
  ["entra domain-dns-record", "domain and domain DNS"],
  ["entra certificate-auth-pki", "certificate authentication"],
  ["entra certificate-authority", "certificate authentication"],
  ["entra subscription", "commercial subscriptions"],
  ["entra on-premises-synchronization", "on-premises synchronization"],
  ["entra agreement", "terms-of-use agreements and acceptances"],
  ["entra agreement-acceptance", "terms-of-use agreements and acceptances"],
  ["entra directory-object", "directory objects"],
  ["entra deleted-user", "deleted directory items"],
  ["entra deleted-group", "deleted directory items"],
  ["entra deleted-application", "deleted directory items"],
  ["entra deleted-service-principal", "deleted directory items"],
  ["entra deleted-administrative-unit", "deleted directory items"],
  ["entra deleted-item", "deleted directory items"],
  ["entra contact", "organizational contacts"],
  ["entra group-lifecycle-policy", "group lifecycle policies"],
  ["entra group-setting-template", "group setting templates"],
  ["entra attribute-set", "attribute sets and custom security attributes"],
  ["entra custom-security-attribute-definition", "attribute sets and custom security attributes"],
  ["entra allowed-value", "attribute sets and custom security attributes"],
  ["entra contract", "partner contracts"],
  ["entra delegated-admin-customer", "delegated administration"],
  ["entra delegated-admin-relationship", "delegated administration"],
  ["entra multi-tenant-organization", "multi-tenant organization"],
  ["entra tenant-information", "tenant information"],
  ["entra sign-in", "sign-in/directory-audit"],
  ["entra directory-audit", "sign-in/directory-audit"],
  ["entra provisioning", "sign-in/directory-audit"],
  ["entra application", "application/service-principal and consent grants"],
  ["entra service-principal", "application/service-principal and consent grants"],
  ["entra risky-user", "risk"],
  ["entra risk-detection", "risk"],
  ["entra risky-service-principal", "risk"],
  ["entra service-principal-risk-detection", "risk"],
  ["entra conditional-access", "Conditional Access"],
  ["entra identity-provider", "identity-provider"],
  ["entra federation-configuration", "federation configurations"],
  ["entra data-policy-operation", "data policy operations"],
  ["entra fraud-protection-provider", "risk prevention"],
  ["entra web-application-firewall-provider", "risk prevention"],
  ["entra web-application-firewall-verification", "risk prevention"],
  ["entra access-review", "access-review"],
  ["entra entitlement catalog", "entitlement catalogs and access packages"],
  ["entra entitlement access-package", "entitlement catalogs and access packages"],
  ["entra entitlement assignment", "entitlement assignments and requests"],
  ["entra entitlement assignment-request", "entitlement assignments and requests"],
  ["entra entitlement assignment-policy", "entitlement catalogs and access packages"],
  ["entra entitlement resource-role-scope", "entitlement catalogs and access packages"],
  ["entra lifecycle", "lifecycle workflows"],
];

function shippedReadFamilies(): string[] {
  const seen: string[] = [];
  for (const leaf of LEAVES) {
    if (!leaf.path.startsWith("entra ") || leaf.operation === undefined || !leaf.operation.startsWith("GET:")) continue;
    const match = READ_FAMILY_PREFIXES.find(([prefix]) => leaf.path === prefix || leaf.path.startsWith(`${prefix} `));
    const label = match ? match[1] : leaf.path.split(" ").slice(0, 2).join(" ");
    if (!seen.includes(label)) seen.push(label);
  }
  return seen;
}

export function setupView(store: Profiles): Record<string, unknown> {
  const { command, checkout } = invocation();
  const writeLabels = skillWriteLabels();
  const families = shippedReadFamilies();
  const items = store.list();
  const implemented = LEAVES.map(leaf => leaf.path);
  const reads = LEAVES.filter(leaf => leafEffect(leaf) === "read").length;
  const writes = LEAVES.filter(leaf => leafEffect(leaf) === "write").length;
  return {
    command: "mg-axi setup",
    config: store.path,
    state: items.length ? "configured" : "unconfigured",
    profiles: items.length
      ? items.map(item => ({ name: item.name, mode: item.mode }))
      : "0 profiles configured",
    installation: checkout ? [
      "corepack pnpm install --frozen-lockfile --ignore-scripts --config.confirm-modules-purge=false",
      "corepack pnpm build",
      "node dist/bin/mg-axi.js --version",
    ] : [`${command} --version`, "npm install --global @knowttl/mg-axi"],
    guidance: [
      `Hand-edit ${store.path} or set MG_AXI_CONFIG to a separate configuration file; a profile stores only a SecretRef - an environment variable name, an absolute file path, or stored: true for delegated login - and never the secret value, never in argv or config`,
      `${command} profile create --name soc --tenant <tenant-id> --client <client-id> --cloud commercial`,
      `${command} auth login --profile soc --scopes https://graph.microsoft.com/User.Read.All`,
      `${command} doctor`,
    ],
    capabilities: {
      implemented,
      reads,
      writes,
      local: implemented.length - reads - writes,
      api: `Entra ${families.slice(0, -1).join(", ")} and ${families.at(-1)} reads plus raw api get, ungated raw api post, put, patch and delete, and ${writeLabels.length} gated writes (${writeLabels.join(", ")}); every other v1.0 operation is deferred out of v1, and every other beta operation remains scheduled (never agreed for v1), blocked, deprecated, unavailable or excluded`,
      report: "docs/coverage.md",
      hunting: "security hunting query --file <kql> --timespan P1D --limit 100; explicit security pack and admin-consented ThreatHunting.Read.All; no cursor",
      mail: `mail folder list/show --mailbox <user-id|upn|me>; explicit mail pack, delegated Mail.ReadBasic${hostedText(" for own mailbox", " (Mail.ReadBasic.Shared for another mailbox)")} or scoped Exchange RBAC Application Mail.ReadBasic; no Entra mail application grants`,
    },
    integration: "Install skills/mg-axi/SKILL.md explicitly through your agent's skill installation mechanism; setup only shows guidance and installs no skills or hooks",
    help: [`${command} doctor`, `${command} entra user list --help`, `${command} api get --help`],
  };
}
