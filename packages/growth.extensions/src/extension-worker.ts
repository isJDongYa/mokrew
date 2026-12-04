import { readFileSync } from 'node:fs';
import { createInterface } from 'node:readline';
import { pathToFileURL } from 'node:url';
import type { Declaration, Trait } from '@mokrew/growth';

type Operations = Record<string, (input: unknown) => unknown>;
type Extension = {
  start(wiring: {
    declaration: Declaration;
    use(contract: Trait, provider?: string): Operations;
    optional(contract: Trait, provider?: string): Operations | undefined;
  }, context: { version: string }): Operations | Promise<Operations>;
  healthy?(owner: Operations): boolean | Promise<boolean>;
  release?(owner: Operations): unknown;
};
type Message = { id: number; operation?: string; error?: string; value?: unknown };
const permissions = (process as typeof process & { permission?: { has(scope: string): boolean } }).permission;
if (Number(process.versions.node.split('.')[0]) < 26 || !permissions
  || permissions.has('net') || permissions.has('fs.write') || permissions.has('child')) {
  throw new Error('Growth permission isolation unavailable');
}
const [file, manifest, dependencies] = process.argv.slice(2);
const declaration = JSON.parse(readFileSync(manifest!, 'utf8')) as Declaration;
const available = new Set(JSON.parse(dependencies!) as string[]);
const entry = await import(pathToFileURL(file!).href) as Extension;
if (typeof entry.start !== 'function') throw new Error('Growth start entry missing');
const send = (message: object) => process.stdout.write(JSON.stringify(message) + '\n');
const pending = new Map<number, { resolve(value: unknown): void; reject(error: unknown): void }>();
let next = 0;
const stream = createInterface({ input: process.stdin, crlfDelay: Infinity });
let owner: Operations | undefined;
let readable = new Set<string>();

stream.on('line', line => {
  void (async () => {
    const message = JSON.parse(line) as Message;
    if (message.operation === undefined) {
      const callback = pending.get(message.id);
      if (!callback) return;
      pending.delete(message.id);
      if (message.error) callback.reject(new Error(message.error)); else callback.resolve(message.value);
      return;
    }
    try {
      if (message.operation === '$release') {
        if (owner) await entry.release?.(owner);
        send({ id: message.id });
        stream.close();
        process.stdin.pause();
        return;
      }
      if (!owner || !readable.has(message.operation)) throw new Error('Growth operation unavailable');
      const result = await owner[message.operation]!(message.value);
      send({ id: message.id, value: result });
    } catch (error) { send({ id: message.id, error: error instanceof Error ? error.message : String(error) }) }
  })().catch(() => { process.exitCode = 1; stream.close(); process.stdin.pause() });
});

function optional(contract: Trait, provider?: string): Operations | undefined {
  const key = contract.id + '|' + (provider ?? '');
  const need = declaration.needs.find(item => item.trait.id === contract.id && item.trait.version === contract.version
    && item.trait.interaction === contract.interaction && item.provider === provider
    && contract.operations.every(name => item.trait.operations.includes(name)));
  if (!need || !available.has(key)) return undefined;
  return Object.fromEntries(contract.operations.map(name => [name, (value: unknown) => {
    const id = ++next;
    return new Promise((resolve, reject) => {
      pending.set(id, { resolve, reject });
      send({ type: 'needed-trait', id, trait: key, operation: name, value });
    });
  }]));
}
try {
  owner = await entry.start({
    declaration,
    optional,
    use(contract, provider) {
      const endpoint = optional(contract, provider);
      if (!endpoint) throw new Error('Growth did not obtain ' + contract.id);
      return endpoint;
    },
  }, { version: declaration.version });
  if (!owner || typeof owner !== 'object' || entry.healthy && !await entry.healthy(owner)) throw new Error('Growth readiness check failed');
  const implementation = owner;
  readable = new Set(declaration.provides.flatMap(contract => contract.operations).filter(key => typeof implementation[key] === 'function'));
  send({ type: 'ready', operations: [...readable] });
} catch (error) {
  send({ type: 'startup-error', error: error instanceof Error ? error.message : String(error) });
  stream.close();
  process.stdin.pause();
  process.exitCode = 1;
}
