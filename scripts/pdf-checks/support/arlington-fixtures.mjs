import assert from 'node:assert/strict';
import { mkdirSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { out, sample } from './runtime.mjs';
import { witness } from './standard-sources.mjs';
import sources from './standard-sources.json' with { type: 'json' };

const lookup = new Map(Object.entries(sources).map(([id, row]) => [row.file, id]));

export function original(group, name) {
  assert.equal(basename(name), name);
  const file = group + '/' + name;
  const id = lookup.get(file);
  return id ? witness(id) : sample(file);
}

export function archive(group, ...files) {
  const folder = join(out, 'originals', group);
  mkdirSync(folder, { recursive: true });
  for (const file of files) writeFileSync(join(folder, file), original(group, file));
  return folder;
}
