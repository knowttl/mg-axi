import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const command = process.platform === "win32" ? "python" : "python3";

export const pythonTestInvocation = (env: NodeJS.ProcessEnv) => ({
  command,
  args: ["-m", "unittest", "discover", "-s", "tools", "-p", "test_*.py"],
  env: { ...env, PYTHONPATH: ".pydeps" },
});

export const pythonInstallInvocation = (env: NodeJS.ProcessEnv) => ({
  command,
  args: ["-m", "pip", "install", "--target", ".pydeps", "-r", "tools/requirements.txt"],
  env,
});

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const invocation = (process.argv[2] === "install" ? pythonInstallInvocation : pythonTestInvocation)(process.env);
  const result = spawnSync(invocation.command, invocation.args, { stdio: "inherit", env: invocation.env });
  if (result.error) throw result.error;
  process.exitCode = result.status ?? 1;
}
