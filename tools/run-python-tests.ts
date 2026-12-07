import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

export const pythonTestInvocation = (env: NodeJS.ProcessEnv) => ({
  command: process.platform === "win32" ? "python" : "python3",
  args: ["-m", "unittest", "discover", "-s", "tools", "-p", "test_*.py"],
  env: { ...env, PYTHONPATH: ".pydeps" },
});

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const { command, args, env } = pythonTestInvocation(process.env);
  const result = spawnSync(command, args, { stdio: "inherit", env });
  if (result.error) throw result.error;
  process.exitCode = result.status ?? 1;
}
