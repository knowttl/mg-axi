import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const command = process.platform === "win32" ? "python" : "python3";

const pythonTestInvocation = (env: NodeJS.ProcessEnv) => ({
  command,
  args: ["-m", "unittest", "discover", "-s", "tools", "-p", "test_*.py"],
  env: { ...env, PYTHONPATH: ".pydeps" },
});

const probe = "import importlib.util, sys; print(sys.executable or ''); print(importlib.util.find_spec('pip') is not None)";

const pythonInstallInvocation = (env: NodeJS.ProcessEnv) => {
  const python = spawnSync(command, ["-I", "-c", probe], { env, encoding: "utf8", stdio: ["ignore", "pipe", "inherit"] });
  if (python.error) throw python.error;
  if (python.status !== 0) throw new Error(`${command} could not report its executable path`);
  const [executable = "", hasPip] = python.stdout.split(/\r?\n/);
  if (!executable) throw new Error(`Python setup stopped: ${command} did not report its executable path. Check that ${command} runs a working Python, then rerun setup.`);
  const target = ["--target", ".pydeps", "-r", "tools/requirements.txt"];
  // Replace packages left in .pydeps by an older pin or another Python version.
  return hasPip === "True"
    ? { command, args: ["-I", "-m", "pip", "install", "--upgrade", ...target], env }
    : { command: "uv", args: ["pip", "install", "--python", executable, "--reinstall", ...target], env };
};

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const invocation = (process.argv[2] === "install" ? pythonInstallInvocation : pythonTestInvocation)(process.env);
  const result = spawnSync(invocation.command, invocation.args, { stdio: "inherit", env: invocation.env });
  if (invocation.command === "uv" && (result.error as NodeJS.ErrnoException | undefined)?.code === "ENOENT") {
    console.error(`Python setup needs pip or uv: ${command} has no pip module and uv is not on PATH. Install either one, then rerun setup.`);
    process.exitCode = 1;
  } else {
    if (result.error) throw result.error;
    process.exitCode = result.status ?? 1;
  }
}
