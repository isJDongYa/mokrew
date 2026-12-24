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
import { execFileSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { packageFile } from '../document-check.mjs';
import { comparePage } from './support/compare-render.mjs';
import { annotationAtlas, chainedActions, earlyPlan, passiveActions } from './support/interactive-fixtures.mjs';
import { compile, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const destination = join(out, 'generated', '__echoink_document_fixtures__', 'pdf');
mkdirSync(destination, { recursive: true });

function checkBytes(archive, bytes, current) {
  if (current.source.headerVersion !== '2.0') return assert.deepEqual(bytes, archive);
  // The two archived 2.0 files predate the writer's mandatory ID. No other byte may differ.
  const ids = current.model.trailer.entries.ID;
  assert.equal(ids.length, 2);
  assert.equal(ids[0], ids[1]);
  const hex = Buffer.from(ids[0], 'latin1').toString('hex');
  assert.match(hex, /^[a-f0-9]{32}$/u);
  const position = archive.lastIndexOf(' >>\nstartxref\n');
  assert.ok(position > archive.lastIndexOf('trailer'));
  assert.deepEqual(bytes, Buffer.concat([
    archive.subarray(0, position), Buffer.from(' /ID [<' + hex + '> <' + hex + '>]'), archive.subarray(position),
  ]));
}

for (const [file, build, count] of [
  ['comparison-64-legacy-pdf11-fast-web.pdf', earlyPlan, 2],
  ['comparison-64-historical-pdf12-actions.pdf', chainedActions, 1],
  ['pdf-64-passive-action-trigger-atlas.pdf', passiveActions, 2],
  ['pdf-74-standard-annotation-appearance-atlas.pdf', annotationAtlas, 3],
]) test('Native interactive fixture reproduces ' + file, async () => {
  const archive = sample(file), bytes = build();
  const old = parse(archive), current = parse(bytes);
  assert.equal(current.pages.length, count);
  assert.deepEqual(current.diagnostics, []);
  assert.deepEqual(current.model.objectReferences.unresolved, []);
  assert.deepEqual(compile(current), bytes);
  checkBytes(archive, bytes, current);
  const path = join(destination, file), label = file.slice(0, -4);
  writeFileSync(path, bytes);
  const syntax = execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { encoding: 'utf8', timeout: 30000 });
  const pages = [];
  for (let i = 1; i <= count; i++) {
    const expected = await comparePage(join(fixtures, file), old, label + '-archive-' + i, undefined, i);
    const rendered = await comparePage(path, current, label + '-generated-' + i, undefined, i);
    assert.deepEqual(rendered.rendered, expected.rendered);
    pages.push(rendered.rendered);
  }
  save(label, { original: sha(archive), generated: sha(bytes), objects: current.objectNodes.size, pages, syntax });
});
