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
import { readFileSync } from 'node:fs';
import { createInterface } from 'node:readline';
import { pathToFileURL } from 'node:url';
import type { Declaration, Trait, ProcessModule, Operations } from '@mokrew/growth/sdk';

type Message = { id: number; operation?: string; error?: string; value?: unknown };
const permissions = process.permission;
if (Number(process.versions.node.split('.')[0]) < 26 || !permissions
  || permissions.has('net') || permissions.has('fs.write') || permissions.has('child')) {
  throw new Error('Growth permission isolation unavailable');
}
const [file, manifest, dependencies, version] = process.argv.slice(2);
if (!file || !manifest || !dependencies || !version) throw new Error('Growth launch arguments missing');
// The sandbox cannot import the host validator. The host verifies the complete manifest
// and its digest before launching us. Recheck the wire fields used by the worker here.
const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value);
const list = (value: unknown): value is unknown[] => Array.isArray(value);
const strings = (value: unknown): value is string[] => list(value) && value.every(item => typeof item === 'string');
function isContract(value: unknown): value is Trait {
  return object(value) && typeof value.id === 'string' && typeof value.version === 'number'
    && value.interaction === 'call' && strings(value.operations);
}
function workerDeclaration(value: unknown): value is Declaration {
  const needs = (items: unknown) => list(items) && items.every(item => object(item) && isContract(item.trait)
    && (item.provider === undefined || typeof item.provider === 'string'));
  return object(value) && typeof value.id === 'string' && typeof value.version === 'string' && typeof value.entry === 'string'
    && list(value.provides) && value.provides.every(isContract) && needs(value.needs) && needs(value.environment)
    && strings(value.dependencies) && strings(value.optionalDependencies);
}
function isModule(value: unknown): value is ProcessModule {
  return object(value) && typeof value.start === 'function'
    && (value.release === undefined || typeof value.release === 'function') && (value.healthy === undefined || typeof value.healthy === 'function');
}
function messageFrom(line: string): Message {
  const message: unknown = JSON.parse(line);
  if (!object(message) || typeof message.id !== 'number' || message.operation !== undefined && typeof message.operation !== 'string'
    || message.error !== undefined && typeof message.error !== 'string') throw new Error('Invalid Growth message');
  return {
    id: message.id,
    ...(message.operation !== undefined && { operation: message.operation }),
    ...(message.error !== undefined && { error: message.error }),
    value: message.value,
  };
}
const data: unknown = JSON.parse(readFileSync(manifest, 'utf8'));
const keys: unknown = JSON.parse(dependencies);
if (!workerDeclaration(data) || !strings(keys)) throw new Error('Invalid Growth declaration or dependencies');
const declaration = data;
const available = new Set(keys);
const implementation: unknown = await import(pathToFileURL(file).href);
if (!isModule(implementation)) throw new Error('Growth start entry missing');
const entry = implementation;
const send = (message: object) => process.stdout.write(JSON.stringify(message) + '\n');
const pending = new Map<number, { resolve(value: unknown): void; reject(error: unknown): void }>();
let next = 0;
const stream = createInterface({ input: process.stdin, crlfDelay: Infinity });
let owner: Operations | undefined;
let readable = new Set<string>();

stream.on('line', line => {
  void (async () => {
    const message = messageFrom(line);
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
      const operation = owner[message.operation];
      if (!operation) throw new Error('Growth operation unavailable');
      const result = await operation.call(owner, message.value);
      send({ id: message.id, value: result });
    } catch (error) { send({ id: message.id, error: error instanceof Error ? error.message : String(error) }) }
  })().catch(() => { process.exitCode = 1; stream.close(); process.stdin.pause() });
});

function optional(contract: Trait, provider?: string): Operations | undefined {
  const key = contract.id + '|' + (provider ?? '');
  const need = [...declaration.needs, ...declaration.environment].find(item => item.trait.id === contract.id && item.trait.version === contract.version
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
  }, { version });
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
