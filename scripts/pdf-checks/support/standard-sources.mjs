import assert from 'node:assert/strict';
import sources from './standard-sources.json' with { type: 'json' };
import { sample, sha } from './runtime.mjs';

export function witness(id) {
  const row = sources[id];
  assert.ok(row, 'Unknown PDF source ' + id);
  const bytes = sample(row.file);
  assert.equal(sha(bytes), row.sha256, id + ' ' + row.file);
  return bytes;
}
