// Runs the commands of hosted-cases-0.1.json through a built package's own CLI, as Artium hosts it, against scripted Graph answers.
// Prints the same table with the exit code, requests and output it saw. The committed table was recorded with a build of tag v0.1.22:
//   node test/fixtures/hosted-cases.mjs <directory of the v0.1.22 build> > recorded.json && mv recorded.json test/fixtures/hosted-cases-0.1.json
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";

const dist = pathToFileURL(join(resolve(process.argv[2]), "dist/")), cases = JSON.parse(readFileSync(new URL("./hosted-cases-0.1.json", import.meta.url), "utf8"));
const directory = mkdtempSync(join(tmpdir(), "mg-axi-hosted-cases-")), config = join(directory, "config.json"), input = join(directory, "input.json"), script = join(directory, "mg-axi.js");
for (const name of Object.keys(process.env)) if (name.startsWith("MG_AXI_")) delete process.env[name];
Object.assign(process.env, { MG_AXI_HOSTED: "1", MG_AXI_CONFIG: config, MG_AXI_WRITE_LOG: join(directory, "writes.log"), XDG_CONFIG_HOME: directory, XDG_STATE_HOME: directory, FIXTURE_SECRET: "synthetic" });
const tenantId = "11111111-1111-4111-8111-111111111111", clientId = "22222222-2222-4222-8222-222222222222";
const operations = ["mg.entra.group.member.add", "entra.conditional-access.policy.update", "mail.message.mark"];
writeFileSync(config, JSON.stringify({ version: 1, defaultProfile: "soc", profiles: { soc: { mode: "application", tenantId, clientId, cloud: "commercial", auth: "client-secret", clientSecret: { env: "FIXTURE_SECRET" }, enabledPacks: ["entra", "mail"], writes: { allowWrites: true, operations } } } }), { mode: 0o600 });
writeFileSync(script, "");

const { ApplicationAuth } = await import(new URL("app-auth.js", dist));
const { registerSecret } = await import(new URL("redact.js", dist));
ApplicationAuth.prototype.credential = async () => ({ token: registerSecret("opaque-fixture-token"), expiresAt: Number.MAX_SAFE_INTEGER, tenantId, clientId });
const { main } = await import(new URL("cli.js", dist));
const write = process.stdout.write.bind(process.stdout), argv = process.argv;
let answers = [], requests = [], output = "";
globalThis.fetch = async (url, init = {}) => {
  requests.push(`${init.method ?? "GET"} ${url}${init.body ? ` ${init.body}` : ""}`);
  const { status = 200, body } = answers[Math.min(requests.length, answers.length) - 1];
  return new Response(status === 204 ? null : JSON.stringify(body), { status, headers: { "content-type": "application/json" } });
};
const stable = text => text.replaceAll(`${argv[0]} ${script}`, "mg-axi").replaceAll(directory, "<directory>")
  .replace(/^(cursor: )"?([\w-]+)"?$/m, (_match, label, cursor) => label + Buffer.from(cursor, "base64url").toString("utf8"))
  .replace(/^(auditId: ).*$/m, "$1<uuid>");
const observed = [];
for (const entry of cases) {
  answers = entry.answers; requests = []; output = "";
  if (entry.file) writeFileSync(input, JSON.stringify(entry.file));
  process.argv = [argv[0], script, ...entry.args.map(word => word === "@file" ? input : word)];
  process.exitCode = 0;
  process.stdout.write = text => { output += text; return true; };
  try { await main(); } finally { process.stdout.write = write; }
  // An entry with `line` compares one output line, where the rest lists every command.
  observed.push({ ...entry, exitCode: process.exitCode, requests, output: stable(output).split("\n").filter(text => text !== "" && (!entry.line || text.startsWith(entry.line))) });
}
process.argv = argv;
process.exitCode = 0;
rmSync(directory, { recursive: true, force: true });
write(`${JSON.stringify(observed, null, 2)}\n`);
