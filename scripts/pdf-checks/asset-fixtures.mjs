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
import { dirname, join } from 'node:path';
import test from 'node:test';
import { packageFile } from '../document-check.mjs';
import { alternateImages, alternateStencils, sharedResources } from './support/asset-fixtures.mjs';
import { comparePage } from './support/compare-render.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { inspectPdfResourceCleanup: plan } = await engine('editing/pdfResourceCleanup');
const qpdf = packageFile('sand.process/qpdf/bin/qpdf');
const cleanup = 'pdf-72-unused-resource-witness.pdf';

function compareObjects(file, source, current) {
  assert.deepEqual([...current.objectNodes.keys()], [...source.objectNodes.keys()]);
  assert.deepEqual(current.model.trailer.entries.Root, source.model.trailer.entries.Root);
  if (file !== cleanup) {
    const [first, second] = current.model.trailer.entries.ID;
    assert.equal(first.length, 16);
    assert.equal(second, first);
    assert.equal(Buffer.from(first, 'latin1').toString('hex'), sha(current.model.originalBytes.subarray(0,
      current.model.xref.revisions[0].startOffset)).slice(0, 32));
  }
  for (const [key, { value }] of source.objectNodes) {
    const generated = current.objectNodes.get(key).value;
    if (value.kind === 'stream') {
      // Native serialization can change token spacing and byte offsets.
      assert.equal(generated.kind, 'stream');
      assert.deepEqual(generated.dict, value.dict);
      assert.deepEqual(generated.data, value.data);
    } else if (file === cleanup && key === '1 0') {
      const { EchoInkUnverifiedScope, ...entries } = value.entries;
      assert.equal(EchoInkUnverifiedScope.objectNumber, 23);
      assert.deepEqual(generated.entries, { ...entries, MokrewUnverifiedScope: EchoInkUnverifiedScope });
      assert.deepEqual(plan(current), plan(source));
    } else assert.deepEqual(generated, value);
  }
}

for (const [file, create] of [
  ['arlington-alternate-image-selection/pdf17-alternate-image-selection.pdf', () => alternateImages('1.7')],
  ['arlington-alternate-image-selection/pdf20-alternate-image-selection.pdf', () => alternateImages('2.0')],
  ['arlington-stencil-alternates/pdf20-stencil-alternates.pdf', alternateStencils],
  [cleanup, sharedResources],
]) test('Native generation preserves resource objects and appearance in ' + file, async () => {
  const bytes = create(), input = sample(file);
  const path = join(out, 'generated', '__echoink_document_fixtures__', 'pdf', file);
  mkdirSync(dirname(path), { recursive: true });
  writeFileSync(path, bytes);
  const syntax = execFileSync(qpdf, ['--check', path], { encoding: 'utf8', timeout: 30000 });
  const ast = parse(bytes), archived = parse(input);
  assert.deepEqual(compile(ast), bytes);
  assert.equal(ast.source.headerVersion, archived.source.headerVersion);
  assert.deepEqual(ast.diagnostics, []);
  assert.deepEqual(ast.model.objectReferences.unresolved, []);
  compareObjects(file, archived, ast);
  const pages = [], label = file.split('/').at(-1).slice(0, -4);
  for (let n = 1; n <= ast.pages.length; ++n) {
    const previous = await comparePage(join(fixtures, file), archived, label + '-archive-' + n, undefined, n);
    const generated = await comparePage(path, ast, label + '-generated-' + n, undefined, n);
    assert.deepEqual(generated.rendered, previous.rendered);
    pages.push(generated.rendered);
  }
  assert.equal(sha(sample(file)), sha(input));
  save(label, { file, source: sha(input), generated: sha(bytes), objects: ast.objectNodes.size, pages, syntax });
});
