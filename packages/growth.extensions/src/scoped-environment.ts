import { basename, dirname, isAbsolute, join, relative, resolve, sep } from 'node:path';
import type { Declaration, Trait } from '@mokrew/growth';
import type { FileEnvironment, NetworkEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import { record, string } from '@mokrew/contracts/schema';

const limit = 1024 * 1024;
function denied(): never { throw new Error('超出 Growth 已授权范围') }

// The worker receives only JSON call proxies. Handles, credentials, unrestricted
// Sand functions and the host's process environment stay on the owning side.
export function scopedEnvironment(trait: Trait, endpoint: object, permissions: NonNullable<Declaration['permissions']>,
  state: string, files: FileEnvironment): Record<string, (value: unknown) => Promise<unknown>> {
  function pathFor(value: unknown, write = false) {
    const { path, root = 0 } = record(value);
    const entry = (write ? permissions.write : permissions.read)?.[Number(root)];
    if (!entry || typeof path !== 'string' || !path || isAbsolute(path)) denied();
    if (entry === '$storage') files.mkdirSync(state, { recursive: true, mode: 0o700 });
    const base = files.realpathSync(entry === '$storage' ? state : entry);
    const file = resolve(base, path);
    const tail = relative(base, file);
    if (!tail || tail === '..' || tail.startsWith('..' + sep) || isAbsolute(tail)) denied();
    const actual = write ? join(files.realpathSync(dirname(file)), basename(file)) : files.realpathSync(file);
    if (actual !== file) denied();
    return file;
  }
  const operations: Record<string, (value: unknown) => Promise<unknown>> = {
    async readFileSync(input) {
      const file = pathFor(input);
      const stat = files.statSync(file);
      if (!stat.isFile() || stat.size > limit) denied();
      return (endpoint as FileEnvironment).readFileSync(file, 'utf8');
    },
    async atomicWrite(input) {
      const { text } = record(input);
      if (typeof text !== 'string' || Buffer.byteLength(text) > limit) denied();
      (endpoint as FileEnvironment).atomicWrite(pathFor(input, true), text);
      return true;
    },
    async request(input) {
      const url = new URL(string(record(input).url, 'URL'));
      if (url.username || url.password || !permissions.network?.includes(url.origin)) denied();
      const response = await (endpoint as NetworkEnvironment).request(url, {
        credentials: 'omit', redirect: 'error', signal: AbortSignal.timeout(10000),
      });
      const reader = response.body?.getReader();
      const chunks: Buffer[] = [];
      let total = 0;
      while (reader) {
        const { done, value } = await reader.read();
        if (done) break;
        if ((total += value.length) > limit) { await reader.cancel(); denied() }
        chunks.push(Buffer.from(value));
      }
      return { status: response.status, text: Buffer.concat(chunks).toString('utf8') };
    },
    async spawn(input) {
      const index = record(input).index;
      if (!Number.isSafeInteger(index)) denied();
      const command = permissions.commands?.[Number(index)];
      if (!command) denied();
      return new Promise((resolve, reject) => {
        const child = (endpoint as ProcessEnvironment).spawn(command.file, [...command.args], {
          cwd: dirname(command.file), env: { SystemRoot: process.env.SystemRoot }, shell: false,
          windowsHide: true, timeout: 10000, stdio: ['ignore', 'pipe', 'ignore'],
        });
        const chunks: Buffer[] = [];
        let size = 0;
        child.on('error', reject);
        child.stdout.on('data', (data: Buffer) => {
          if ((size += data.length) > limit) { child.kill(); reject(new Error('Growth 命令输出超过限制')); return }
          chunks.push(data);
        });
        child.once('close', code => resolve({ code, text: Buffer.concat(chunks).toString('utf8') }));
      });
    },
  };
  return Object.fromEntries(trait.operations.map(name => {
    const operation = operations[name];
    if (!operation) throw new Error('未提供环境操作 ' + name);
    return [name, operation];
  }));
}
