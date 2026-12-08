import { spawn, spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

async function openTerminal(...args: Parameters<typeof import('node-pty')['spawn']>) {
  const bindings = await import('node-pty');
  return bindings.spawn(...args);
}
function startCommand(shell: string, args: string[], cwd: string, environment: NodeJS.ProcessEnv, windowsVerbatimArguments = false) {
  const runner = fileURLToPath(new URL('./command-process.js', import.meta.url));
  const env = process.versions.electron ? { ...environment, ELECTRON_RUN_AS_NODE: '1' } : environment;
  return spawn(process.execPath, [runner, windowsVerbatimArguments ? 'verbatim' : 'standard', shell, ...args],
    { cwd, env, stdio: ['ignore', 'pipe', 'pipe', 'ipc'], windowsHide: true });
}
function probeCommand(path: string, args: string[], cwd: string, env: NodeJS.ProcessEnv, timeout: number): number | null {
  return spawnSync(path, args, { cwd, env, timeout, killSignal: 'SIGKILL', stdio: 'ignore', windowsHide: true }).status;
}
export const processes = Object.freeze({ spawn, openTerminal, startCommand, probeCommand });
export type ProcessEnvironment = typeof processes;
