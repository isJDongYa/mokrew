/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
/// <reference path="./cross-spawn.d.ts" />
import { spawn, spawnSync } from 'node:child_process';
import portableSpawn from 'cross-spawn';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { openShellTerminal, supportsPty } from './shell-terminal.js';
import { launchExternalTerminal, terminalApplications } from './external-terminal.js';

async function openTerminal(...args: Parameters<typeof import('node-pty')['spawn']>) {
  const bindings = await import('node-pty');
  return bindings.spawn(...args);
}
function startCommand(shell: string, args: string[], cwd: string, environment: NodeJS.ProcessEnv, windowsVerbatimArguments = false) {
  const runner = fileURLToPath(new URL('./command-process.js', import.meta.url));
  const env = process.versions.electron ? { ...environment, ELECTRON_RUN_AS_NODE: '1' } : environment;
  // Keep the supervisor out of libuv's Windows kill-on-close job. It must
  // receive IPC disconnect after a runtime crash to terminate the shell tree.
  return spawn(process.execPath, [runner, windowsVerbatimArguments ? 'cmd-console' : 'standard', shell, ...args],
    { cwd, env, stdio: ['ignore', 'pipe', 'pipe', 'ipc'], windowsHide: true, detached: process.platform === 'win32' });
}
function probeCommand(path: string, args: string[], cwd: string, env: NodeJS.ProcessEnv, timeout: number): number | null {
  return spawnSync(path, args, { cwd, env, timeout, killSignal: 'SIGKILL', stdio: 'ignore', windowsHide: true }).status;
}

function openPipe(command: string, args: string[], cwd: string, env: NodeJS.ProcessEnv) {
  const grouped = process.platform !== 'win32';
  const child = portableSpawn(command, args, { cwd, env, stdio: 'pipe', detached: grouped, windowsHide: true });
  const exited = new Promise<void>(resolve => child.once('close', () => resolve()));
  let stopping: Promise<void> | undefined;
  function signalGroup(signal: NodeJS.Signals) {
    if (!child.pid) return;
    try { process.kill(-child.pid, signal) }
    catch (error) {
      if (!(error instanceof Error && 'code' in error && error.code === 'ESRCH')) throw error;
    }
  }
  async function stop() {
    child.stdin.end();
    if (!child.pid) { await exited; return }
    if (grouped) {
      signalGroup('SIGTERM');
      await Promise.race([exited, delay(700)]);
      signalGroup('SIGKILL');
    } else if (child.exitCode === null && child.signalCode === null) {
      const killer = spawn(join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'taskkill.exe'),
        ['/pid', String(child.pid), '/t', '/f'], { stdio: 'ignore', windowsHide: true });
      killer.once('error', () => child.kill('SIGKILL'));
      await Promise.race([exited, delay(1500).then(() => { if (child.exitCode === null) child.kill('SIGKILL') })]);
    }
    await exited;
  }
  return { child, close: () => stopping ??= stop() };
}

export const processes = Object.freeze({ spawn, openTerminal, startCommand, probeCommand, openPipe,
  openShellTerminal, supportsPty, launchExternalTerminal, terminalApplications });
export type ProcessEnvironment = typeof processes;
