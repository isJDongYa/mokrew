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
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { original } from './support/arlington-fixtures.mjs';
import { out, save, sha } from './support/runtime.mjs';
import { strict } from './support/standard-session.mjs';

const sets = [
  ['alternate-presentation', 'arlington-alternate-presentation'],
  ['classic-3d', 'arlington-classic-3d', 'static'],
  ['classic-3d', 'arlington-classic-3d-animation', 'animation'],
  ['classic-3d', 'arlington-classic-3d-georeference', 'review'],
  ['classic-3d', 'arlington-classic-3d-inspection', 'inspection'],
  ['classic-3d', 'arlington-classic-3d-storage', 'external'],
  ['geo-review', 'arlington-geo-review'],
  ['jpx-graphics-state', 'arlington-jpx-graphics-state'],
  ['legacy-transfer', 'arlington-legacy-transfer'],
  ['media-criteria', 'arlington-media-criteria-choices'],
  ['movie-annotation', 'arlington-legacy-movie'],
  ['rich-screen-annotations', 'arlington-rich-screen-annotations'],
  ['sound-markup', 'arlington-sound-markup'],
];
for (const [author, group, profile] of sets) test('Build ' + group + ' from registered ingredients', async () => {
  const dest = join(out, 'generated', group);
  mkdirSync(dest, { recursive: true });
  const { build } = await import('./support/author-' + author + '.mjs');
  build(dest, group, profile);
  const files = readdirSync(dest).filter(file => file.endsWith('.pdf'));
  assert.ok(files.length);
  const report = [];
  for (const file of files) {
    const source = original(group, file), bytes = readFileSync(join(dest, file));
    const before = strict(source), after = strict(bytes);
    assert.equal(after.source.effectiveVersion, before.source.effectiveVersion);
    assert.equal(after.pages.length, before.pages.length);
    assert.deepEqual(after.source.crossReferenceRepairs, []);
    assert.deepEqual(after.pageTreeRepairs, []);
    const changes = [];
    const meta = before.model.trailer.entries.Info;
    const info = meta && meta.objectNumber + ' ' + meta.generationNumber;
    assert.deepEqual(after.model.trailer.entries.Info, meta);
    const authorTag = author === 'geo-review' ? 'Producer' :
      ['classic-3d', 'jpx-graphics-state', 'legacy-transfer', 'sound-markup'].includes(author) ? 'Creator' : undefined;
    const suffix = authorTag === 'Producer' ? ' authored PDF annotation specimen' : ' test1';
    assert.deepEqual([...after.model.objects.keys()].sort(), [...before.model.objects.keys()].sort());
    for (const [key, object] of before.model.objects) {
      const result = after.model.objects.get(key).value;
      if (key === info && authorTag) {
        assert.ok(object.value.entries[authorTag].endsWith(suffix));
        assert.deepEqual(result, { ...object.value, entries: { ...object.value.entries, [authorTag]: 'mokrew' + suffix } });
        changes.push({ key, field: authorTag });
      } else assert.deepEqual(result, object.value, file + ' object ' + key);
    }
    if (authorTag) assert.equal(changes.length, 1);
    else assert.equal(sha(bytes), sha(source), file);
    report.push({ file, source: sha(source), generated: sha(bytes), changes });
  }
  save(group, report);
});
