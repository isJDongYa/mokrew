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
import { readdirSync, statSync } from 'node:fs';
import { basename, join, relative, resolve } from 'node:path';
import { test } from 'node:test';
import { buildId } from '../document-check.mjs';
import { auditFiles } from './support/arlington-audit.mjs';
import { checkCopy } from './support/arlington-copy.mjs';
import { pairAudits, readAudit } from './support/arlington-pairs.mjs';
import { fixtures, out, sample, save } from './support/runtime.mjs';

const hybrid = 'pdf-37-hybrid-reference-and-filter-pipeline.pdf';
const linear = 'pdf-38-linearized-first-window-and-hints.pdf';
const second = 'arlington-v002-storage/pdf17-linearized-second-view.pdf';
const manifest = JSON.parse(sample('arlington-official/sources.json'));
const official = manifest.map(({ file, sha256 }) => ({ name: file, file: 'arlington-official/' + file, sha256 }));
const baseline = official.filter(item => item.name.startsWith('pdf-association-'));
const selected = process.argv.slice(2);
const readOnly = selected[0] === '--read-only';
if (readOnly) selected.shift();

function* files(path) {
  if (statSync(path).isDirectory()) {
    for (const item of readdirSync(path, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name))) {
      if (item.isDirectory() || item.isFile()) yield* files(join(path, item.name));
    }
  } else if (/\.pdf$/iu.test(path)) yield path;
}

function inputs() {
  if (!selected.length) return [...official, ...[hybrid, linear, second].map(file => ({ name: basename(file), file }))];
  const paths = [...new Set(selected.flatMap(input => [...files(resolve(input))]))];
  return paths.map((path, index) => {
    const file = relative(fixtures, path), name = index + '/' + basename(file);
    return file.startsWith('..') ? { name, path } : { name, file };
  });
}

test('Arlington evidence must belong to a rendered source and survive its own disk reopen', async () => {
  const sources = inputs();
  assert.ok(sources.length);
  assert.equal(baseline.length, 4);
  const batch = { treeLock: buildId(), results: [] };
  for (const source of sources) {
    let result;
    try { result = await checkCopy(source, readOnly) }
    catch (error) {
      result = { name: source.name, status: 'unverified', reason: error.message };
    }
    batch.results.push(result);
    save('copies', batch);
  }
  const failed = batch.results.filter(item => item.status !== 'verified');
  assert.deepEqual(failed, []);
  const copies = new Map(batch.results.map(item => [item.reopenedSha256, {
    name: item.reopenedSha256, path: join(out, item.copy),
  }]));
  await auditFiles('baseline', baseline);
  await auditFiles('original', sources);
  await auditFiles('reopened', copies.values());
  const audits = { baseline: readAudit('baseline'), original: readAudit('original'), reopened: readAudit('reopened') };
  // Reject stale build metadata and digest substitutions even if the associated rule names match.
  assert.throws(() => pairAudits(audits, sources, { ...batch, treeLock: 'mismatched' }), /Stale copy report/u);
  const wrong = { ...batch.results[0], reopenedSha256: 'different' };
  assert.throws(() => pairAudits(audits, sources, { ...batch, results: [wrong] }), assert.AssertionError);
  const { summary, keys, classes, retirements } = pairAudits(audits, sources, batch);
  assert.equal(summary.unverified, 0);
  assert.deepEqual(summary.keys.gaps, []);
  assert.deepEqual(summary.classes.gaps, []);
  assert.ok(summary.keys.paired > 0 && summary.classes.paired > 0);

  if (!selected.length && !readOnly) {
    assert.equal(official.length, 17);
    assert.equal(summary.verifiedSources, 20);
    assert.equal(batch.results.reduce((sum, item) => sum + item.pages, 0), 24);
    const locked = batch.results.filter(item => item.behavior === 'read-only');
    assert.deepEqual(locked.map(item => [item.name, item.signatures]), [['verapdf-a4-signature-build-information.pdf', 2]]);
    assert.equal(locked[0].sourceSha256, locked[0].reopenedSha256);
    assert.equal(batch.results.filter(item => item.retired.length === 2).length, 2);
    assert.equal(retirements.length, 1);
    assert.equal(retirements[0].initialView.page, 2);
    const key = name => keys.find(item => item.id === name);
    assert.equal(key('LinearizationParameterDict.P').acceptedOccurrences, 0);
    assert.equal(key('FileTrailer.XRefStm').pair.reopened.result, 'reachable-historical-hybrid-trailer');
    assert.ok(key('PageObject.StructParents').statuses.includes('dangling-page-structure-parent'));
    assert.ok(key('SlideShow.StartResource').statuses.includes('predicate-mismatch'));
    assert.ok(key('StyleDict.Panose').statuses.includes('predicate-mismatch'));
    assert.deepEqual(keys.filter(row => row.observed && !row.accepted).map(row => row.id), [
      'FileSpecification.UF', 'LinearizationParameterDict.P', 'SlideShow.StartResource', 'StyleDict.Panose',
    ]);
    assert.deepEqual(classes.filter(row => row.observed && !row.accepted).map(row => row.schema),
      ['AddActionFormField', 'IconFit', 'RoleMap', 'SlideShow', 'StyleDict']);
    assert.ok(summary.keys.paired >= 432 && summary.classes.paired >= 95);
    assert.ok(summary.keys.newlyAccepted > 0 && summary.classes.newlyAccepted > 0);
  }
  console.log(JSON.stringify(summary));
});
