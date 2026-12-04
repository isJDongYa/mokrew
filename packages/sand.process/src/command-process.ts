import { spawn } from 'node:child_process';

const [shell, ...args] = process.argv.slice(2);
if (!shell || !process.connected) throw new Error('命令缺少启动者');
const grouped = process.platform !== 'win32';
const env = { ...process.env };
delete env.ELECTRON_RUN_AS_NODE;
const child = spawn(shell, args, { detached: grouped, env, stdio: ['ignore', 'inherit', 'inherit'] });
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
  stop('SIGTERM');
  escalation = setTimeout(() => stop('SIGKILL'), 1500);
}
function complete(outcome: object): void {
  if (finished) return;
  finished = true;
  if (!process.connected) return;
  process.send?.(outcome, () => { if (process.connected) process.disconnect() });
}
process.once('disconnect', cancel);
process.once('SIGTERM', cancel);
process.once('SIGINT', cancel);
if (!process.connected) cancel();
child.once('error', error => complete({ error: error.message }));
child.once('close', (code, signal) => complete({ code, signal }));
