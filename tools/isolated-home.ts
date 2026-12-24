import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

// Validation commands must never inherit the user's agent configuration, and
// never reach a real vendor system: every Node process they start may connect
// to loopback only. `--network` lifts that for the dependency install alone.
const home = mkdtempSync(join(tmpdir(), "mg-axi-validation-"));
process.umask(0o077);
try {
  const network = process.argv[2] === "--network";
  const [command, ...args] = process.argv.slice(network ? 3 : 2);
  if (!command) throw new Error("Expected a validation command");
  const excluded = new Set(["AZURE_FEDERATED_TOKEN_FILE", "CLAUDECODE", "CODEX_THREAD_ID", "CODEX_SESSION_ID", "PI_CODING_AGENT", "OPENCODE"]);
  const env = Object.fromEntries(Object.entries(process.env).filter(([name]) => !name.startsWith("MG_AXI_") && !excluded.has(name)));
  const result = spawnSync(command, args, {
    stdio: "inherit",
    env: {
      ...env,
      HOME: home,
      USERPROFILE: home,
      XDG_CONFIG_HOME: join(home, ".config"),
      XDG_CACHE_HOME: join(home, ".cache"),
      XDG_STATE_HOME: join(home, ".local", "state"),
      APPDATA: join(home, "AppData", "Roaming"),
      LOCALAPPDATA: join(home, "AppData", "Local"),
      XDG_DATA_HOME: join(home, ".local", "share"),
      CLAUDE_CONFIG_DIR: join(home, ".claude"),
      OPENCODE_CONFIG_DIR: join(home, ".config", "opencode"),
      NODE_ENV: "test",
      ...(network ? {} : { NODE_OPTIONS: `${env.NODE_OPTIONS ?? ""} --import=${new URL("./loopback-only.mjs", import.meta.url).href}`.trim() }),
    },
  });
  if (result.error) throw result.error;
  process.exitCode = result.status ?? 1;
} finally {
  rmSync(home, { recursive: true, force: true });
}
