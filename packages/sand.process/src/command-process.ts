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
import { execFileSync, spawn } from 'node:child_process';
import { join } from 'node:path';

const [argumentMode, shell, ...args] = process.argv.slice(2);
if (!shell || !process.connected) throw new Error('命令缺少启动者');
const grouped = process.platform !== 'win32';
const verbatim = argumentMode === 'verbatim';
const consoleHost = argumentMode === 'cmd-console';
const env = { ...process.env };
delete env.ELECTRON_RUN_AS_NODE;
if (!grouped && verbatim) {
  // CMD caches the console code page at startup. Set it in this command's
  // private console first. Hiding chcp separately would give it its own console.
  execFileSync(join(env.SystemRoot ?? 'C:\\Windows', 'System32', 'chcp.com'), ['65001'], { stdio: 'ignore', env });
}
// A detached Windows supervisor has no console. Give CMD a hidden console
// host so chcp and CMD share a code page, without re-parsing the command.
const child = consoleHost
  ? spawn(process.execPath, [import.meta.filename, 'verbatim', shell, ...args], {
    windowsHide: true, stdio: ['ignore', 'inherit', 'inherit', 'ipc'],
  })
  : spawn(shell, args, { detached: grouped, env, stdio: ['ignore', 'inherit', 'inherit'],
    argv0: verbatim ? '"' + shell + '"' : undefined, windowsVerbatimArguments: verbatim, windowsHide: true });
let finished = false;
let escalation: NodeJS.Timeout | undefined;

function stop(signal: NodeJS.Signals): void {
  try {
    if (grouped && child.pid) process.kill(-child.pid, signal);
    else child.kill(signal);
  } catch (error) {
    if (!(error instanceof Error && 'code' in error && error.code === 'ESRCH')) throw error;
  }
}
function cancel(): void {
  if (finished || escalation) return;
  if (!grouped && child.pid) {
    const taskkill = join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'taskkill.exe');
    const tree = spawn(taskkill, ['/pid', String(child.pid), '/t', '/f'], { stdio: 'ignore', windowsHide: true });
    escalation = setTimeout(() => stop('SIGKILL'), 2000);
    tree.once('error', () => stop('SIGKILL'));
    tree.once('close', code => {
      clearTimeout(escalation);
      if (code !== 0) stop('SIGKILL');
    });
    return;
  }
  stop('SIGTERM');
  escalation = setTimeout(() => stop('SIGKILL'), 1500);
}
function complete(outcome: object): void {
  if (finished) return;
  finished = true;
  if (!process.connected) return;
  process.send?.(outcome, () => { if (process.connected) process.disconnect() });
}
process.on('message', message => { if (message === 'cancel') cancel() });
process.once('disconnect', cancel);
process.once('SIGTERM', cancel);
process.once('SIGINT', cancel);
if (!process.connected) cancel();
child.once('error', error => complete({ error: error.message }));
if (consoleHost) child.once('message', result => {
  if (result && typeof result === 'object') complete(result);
});
child.once('close', (code, signal) => complete(consoleHost ? { error: 'CMD 控制台退出时未返回结果' } : { code, signal }));
