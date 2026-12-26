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
import { spawn } from 'node:child_process';
import { readFileSync, statSync, unlinkSync } from 'node:fs';
import type { ShellLaunch } from '@mokrew/contracts/programs';

const path = process.argv[2];
if (!path) throw new Error('终端任务缺少启动计划');
type Job = ShellLaunch & {
  cwd: string; id: string; marker: string; inherit: boolean;
};
function isJob(value: unknown): value is Job {
  const isList = (item: unknown): item is readonly unknown[] => Array.isArray(item);
  const fields = (item: unknown): item is Record<string, unknown> => !!item && typeof item === 'object' && !Array.isArray(item);
  return fields(value) && typeof value.path === 'string' && isList(value.args) && value.args.every(arg => typeof arg === 'string')
    && fields(value.env) && Object.values(value.env).every(item => typeof item === 'string')
    && (value.windowsVerbatimArguments === undefined || typeof value.windowsVerbatimArguments === 'boolean')
    && [value.cwd, value.id, value.marker].every(item => typeof item === 'string') && typeof value.inherit === 'boolean';
}
const plan: unknown = JSON.parse(readFileSync(path, 'utf8'));
unlinkSync(path);
if (!isJob(plan)) throw new Error('终端任务启动计划无效');
const job = plan;
const frame = (value: string) => process.stdout.write(job.marker + value + '\x07');
const env: NodeJS.ProcessEnv = { ...(job.inherit ? process.env : job.env),
  TERM: process.env.TERM ?? 'xterm-256color', COLORTERM: process.env.COLORTERM };
delete env.ELECTRON_RUN_AS_NODE;
delete env.MOKREW_RUNTIME_TOKEN;
for (const key of Object.keys(env)) if (/^MOKREW_TERMINAL_/u.test(key)) delete env[key];
process.on('SIGINT', () => {});
frame('start;' + job.id);
let finished = false;
const complete = (code: number | null, signal: string | null) => {
  if (finished) return;
  finished = true;
  process.exitCode = code ?? 1;
  const exit = () => frame('exit;' + job.id + ';' + (code ?? '') + ';' + (signal ?? ''));
  // ConPTY queues unknown OSC before the painted text of the same frame.
  // Wait for the receiving end to acknowledge a separate frame before sending
  // exit. This keeps the child attached to its TTY and the next prompt out.
  const fence = path + '.drain';
  if (!statSync(fence, { throwIfNoEntry: false })) { exit(); return }
  const deadline = performance.now() + 2000;
  frame('drain;' + job.id);
  function acknowledged(): void {
    if (!statSync(fence, { throwIfNoEntry: false })) exit();
    else if (performance.now() >= deadline) frame('drain-timeout;' + job.id);
    else setTimeout(acknowledged, 10);
  }
  acknowledged();
};
try {
  const child = spawn(job.path, job.args, { cwd: job.cwd, env, stdio: 'inherit',
    windowsVerbatimArguments: job.windowsVerbatimArguments, argv0: job.windowsVerbatimArguments ? '"' + job.path + '"' : undefined });
  child.once('error', error => { process.stderr.write(error.message + '\n'); complete(1, null) });
  child.once('close', complete);
} catch (error) {
  process.stderr.write(String(error) + '\n');
  complete(1, null);
}
