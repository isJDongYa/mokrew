import { spawn } from 'node:child_process';
import { resolve } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { connect } from '@mokrew/tree/transport';

export async function openRuntime(signal: AbortSignal) {
  signal.throwIfAborted();
  const connected = await connect();
  if (connected) return connected;

  // The serving process outlives a CLI command, including a detached wait.
  const launcher = resolve(process.argv[1]!);
  const child = spawn(process.execPath, [launcher, 'serve', '--port', '0'], {
    detached: true, stdio: 'ignore', windowsHide: true,
  });
  let problem: Error | undefined;
  child.once('error', error => { problem = error });
  child.unref();
  const deadline = Date.now() + 12_000;
  while (Date.now() < deadline) {
    await delay(100, undefined, { signal });
    if (problem) throw problem;
    const ready = await connect();
    if (ready) return ready;
    // Another CLI, desktop, or server process may have acquired the data-directory lock first.
  }
  throw new Error('无法连接本机运行端。可用 mokrew serve 查看启动错误');
}
