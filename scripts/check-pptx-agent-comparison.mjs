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
// P047 and P089 from the comparison archive, optionally P072 from two digest-named files.
// Compare with the installed Agent and discard its working copies.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { after, test } from 'node:test';
import { gunzipSync } from 'node:zlib';
import { readToolResult, withAgentWorkspace } from './document-agent-fixture.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { nativeHandoffFixtures } from './pptx-handoff-fixtures.mjs';
import { designCases } from './pptx-handoff-pages.mjs';
import { decks } from './pptx-checks/support/deck.mjs';
import { compareGroups } from './pptx-checks/support/comparison-groups.mjs';
import { compareImages, imagePins } from './pptx-checks/support/comparison-images.mjs';
import { compareScopes } from './pptx-checks/support/comparison-scopes.mjs';

assert(process.argv[2], 'Pass a compressed JSON archive keyed by document SHA-256');
const { output, build, read: sample } = decks('agent-comparison');
const archive = resolve(process.argv[2]);
const raw = readFileSync(archive), archiveHash = sha256(raw);
const { pptxBySHA256 } = JSON.parse(gunzipSync(raw));
const pins = {
  source047: '0c67e332f5ed34bf305363d9a7eef9c6bf6bc16ded0c76911fd72bada6d1cb7e',
  rotated: '6e48d4d3dafaad6e58fc3a527124e1cc887292bcd4f3386fd1980e9d8ca608d7',
  rotatedCopy: '6a6ca94394b9918aad739ff8ae8b7e0ae3c41ec201fabb6145b5e9b8f939dcb9',
  nativeRotation: 'ef945c4fb2ceaa75e5fd31bc7e3e50f82cba86ffe19970c3bfcb4e75d6f3c525',
  control: '90eafda94ec764ef5e4917b17320aa7ca23c6d741fc7921465242715c4987a15',
  overlap: '5926637e239d6c09f11b1d9c13028f8354fd8cf3a4e0635fcfe29228fb590723',
  reordered: 'e4f93b7ea25c7cb90d096a72897f078aa9de8ec933900d3436106587b01ef0d1',
  source089: '9fb5230432a41ce7a2738e1f4efe067e64854b180f285afd32d17bc73317e286',
  resaved089: '4c74a94dd6533b1d4706bcc11eac93a2361448cb51022fffff436d39a52aacfe',
};
const comparisons = [
  ['group', Object.keys(pins).filter(key => !key.endsWith('089')), compareGroups],
  ['scopes', ['source047', 'rotated', 'source089', 'resaved089'], compareScopes],
];
if (process.argv[3]) {
  Object.assign(pins, imagePins);
  comparisons.push(['images', Object.keys(imagePins), compareImages]);
}
const source = key => {
  const hash = pins[key];
  const bytes = Object.hasOwn(imagePins, key)
    ? readFileSync(resolve(process.argv[3], hash + '.pptx'))
    : Buffer.from(pptxBySHA256[hash], 'base64');
  assert.equal(sha256(bytes), hash, key);
  return bytes;
};
assert.deepEqual(sample(nativeHandoffFixtures.P047), source('source047'));
assert.deepEqual(sample(designCases.P089), source('source089'));
after(() => assert.equal(sha256(readFileSync(archive)), archiveHash));

const view = ({ mode, dirty, revision, readSource }) => ({ mode, dirty, revision, readSource });
const readOnly = { mode: 'read', dirty: false, revision: 0, readSource: 'live' };

async function paginate(query, expected, limit) {
  const rows = [], windows = [];
  let offset = 0;
  do {
    const part = await query({ offset, limit });
    const { items, total, nextOffset, offset: start } = part.differences;
    assert.deepEqual(part.counts, expected.counts);
    assert.equal(start, offset);
    assert.equal(total, expected.differences.total);
    assert.equal(items.length, Math.min(limit, total - offset));
    assert.equal(nextOffset, offset + items.length < total ? offset + items.length : undefined);
    rows.push(...items);
    windows.push({ offset, count: items.length, nextOffset, digest: sha256(JSON.stringify(items)) });
    offset = nextOffset;
  } while (offset !== undefined);
  assert.deepEqual(rows, expected.differences.items);
  assert.equal(rows.length, expected.differences.total);
  assert.equal(rows.length, Object.values(expected.counts).reduce((x, y) => x + y, 0));
  assert(rows.every(item => !item.restore));
  return windows;
}

for (const [name, keys, compare] of comparisons) {
  test('Agent comparison ' + name, async () => {
    const log = { build, archiveHash, pins: Object.fromEntries(keys.map(key => [key, pins[key]])), reads: 0 };
    await withAgentWorkspace(output, async (dir, engine) => {
      const { id: workspace } = await engine.dispatch('workspace.add', { path: dir });
      const read = async input => {
        const result = await readToolResult(engine, workspace, 'document_read', input);
        log.reads++;
        return result;
      };
      const open = async (key, label = key) => {
        const path = join(dir, label + '.pptx');
        writeFileSync(path, source(key), { flag: 'wx' });
        const { id } = await engine.dispatch('document.open', { workspace, path });
        return { id, path };
      };
      const edit = input => readToolResult(engine, workspace, 'document_edit', input);
      const close = async (key, { id, path }) => {
        await engine.dispatch('document.discard', { id });
        assert.deepEqual(readFileSync(path), source(key));
      };
      try {
        await compare({ log, keys, open, close, read, edit, view, readOnly, paginate });
        writeFileSync(join(output, name + '.json'), JSON.stringify(log, null, 2) + '\n', { flag: 'wx' });
      } catch (error) {
        writeFileSync(join(output, name + '-interrupted.json'), JSON.stringify({ ...log, error: error.message }, null, 2) + '\n');
        throw error;
      }
    });
  });
}
