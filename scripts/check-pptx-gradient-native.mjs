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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const fixtures = resolve(process.argv[2]);
const output = resolve(process.argv[3]);
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const load = path => import(pathToFileURL(join(runtime, path)).href);
const [{ createPptxDocumentSession }, { parsePptxDocument }, { applyPptxTransaction }, { compilePptxArchive }] = await Promise.all([
  load('session.js'), load('parser/document.js'), load('editor/transaction.js'), load('compiler/package.js'),
]);
const contour = 'regressions/gradient-render/r033-native-gradient-modes.pptx';
const strict = 'pptx-37-strict-channel-survey.pptx';
const shape = (slide, id) => slide.elements.find(element => element.id === id);
const json = value => JSON.parse(JSON.stringify(value));
const decoder = new TextDecoder();

async function check(filename, target, gradient, lexical) {
  const location = join(fixtures, filename);
  const input = readFileSync(location);
  const source = createPptxDocumentSession(location, input);
  try {
    const { ast, entries } = parsePptxDocument(input);
    const original = structuredClone(entries);
    const first = ast.presentation.slides[0];
    const fill = gradient(shape(first, target).fill);
    const result = applyPptxTransaction({ ast, sourceEntries: entries }, {
      kind: 'presentation.setShapeStyle', slideId: first.id, shapeId: target, fill,
    });
    assert.equal(result.sourceEntries, entries);
    assert.deepEqual(entries, original);
    assert.equal(result.ast.presentation.slides[1], ast.presentation.slides[1]);
    assert.deepEqual(json(shape(result.ast.presentation.slides[0], target).fill), json(fill));
    const compilation = compilePptxArchive(result.ast, result.sourceEntries);
    assert.deepEqual(compilation.changedParts, [first.partPath]);
    const reopened = createPptxDocumentSession(location, compilation.bytes);
    try {
      const saved = parsePptxDocument(compilation.bytes);
      const text = decoder.decode(saved.entries.get(first.partPath));
      for (const pattern of lexical) assert.match(text, pattern);
      const parsed = shape(reopened.ast().presentation.slides[0], target).fill;
      assert.deepEqual(json(parsed), json(fill));
      const diagnostics = await reopened.validateSchema({});
      assert.ok(diagnostics.checkedParts > 0);
      assert.equal(diagnostics.invalidParts, 0, JSON.stringify(diagnostics.issues));
    } finally { reopened.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, filename.split('/').at(-1)), compilation.bytes);
  } finally { source.close(); }
}

test('native DrawingML path and tile together update the AST and stay valid on cold reopen', async () => {
  await check(contour, '10', original => ({
    ...original, flip: 'xy', rotateWithShape: false, tileBounds: { l: 37.5, t: -5, r: 0, b: 55 },
  }), [
    /<a:gradFill rotWithShape="0" flip="xy">/u,
    /<a:path path="circle"><a:fillToRect l="20000" t="30000" r="60000" b="45000"\s*\/>/u,
    /<a:tileRect l="37500" t="-5000" r="0" b="55000"\s*\/>/u,
  ]);
});
test('ISO Strict writes percentages for gradient stops, alpha, focus and tile edges', async () => {
  await check(strict, '7', () => ({
    kind: 'gradient', rotateWithShape: true, flip: 'y',
    path: { type: 'rect', bounds: { l: 20, t: 37.5, r: 45, b: 39.5 } },
    tileBounds: { l: 0, t: 10, r: -4.55, b: 50 },
    stops: [
      { position: 0, color: '#CC2233', transparency: 0 },
      { position: 49.15, color: '#42B266', transparency: 37.52 },
      { position: 100, color: '#355AA9', transparency: 0 },
    ],
  }), [
    /<a:gs pos="49\.15%">/u,
    /<a:alpha val="62\.48%"\s*\/>/u,
    /<a:fillToRect l="20%" t="37\.5%" r="45%" b="39\.5%"\s*\/>/u,
    /<a:tileRect l="0%" t="10%" r="-4\.55%" b="50%"\s*\/>/u,
  ]);
});
