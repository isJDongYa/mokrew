import { spawn } from 'node:child_process';
import { readFileSync, unlinkSync } from 'node:fs';
import type { ShellLaunch } from '@mokrew/contracts/programs';

const path = process.argv[2];
if (!path) throw new Error('终端任务缺少启动计划');
const job = JSON.parse(readFileSync(path, 'utf8')) as ShellLaunch & {
  cwd: string; id: string; marker: string; source: string; inherit: boolean;
};
unlinkSync(path);
const frame = (value: string) => process.stdout.write(job.marker + value + '\x07');
const env: NodeJS.ProcessEnv = { ...(job.inherit ? process.env : job.env),
  TERM: process.env.TERM ?? 'xterm-256color', COLORTERM: process.env.COLORTERM };
delete env.ELECTRON_RUN_AS_NODE;
delete env.MOKREW_RUNTIME_TOKEN;
for (const key of Object.keys(env)) if (/^MOKREW_TERMINAL_/u.test(key)) delete env[key];
process.on('SIGINT', () => {});
process.stdout.write('\x1b[36m[Agent]\x1b[0m $ ' + job.source.replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/gu, '') + '\n');
frame('start;' + job.id);
let finished = false;
const complete = (code: number | null, signal: string | null) => {
  if (finished) return;
  finished = true;
  frame('exit;' + job.id + ';' + (code ?? '') + ';' + (signal ?? ''));
  process.exitCode = code ?? 1;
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
