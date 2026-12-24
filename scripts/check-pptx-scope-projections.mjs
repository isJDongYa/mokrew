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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { test } from 'node:test';
import { buildId, installed } from './document-check.mjs';
import { derive } from './pptx-derive-performance.mjs';

const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readPptxAgentView: project } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/agentView.js');
const { ToolKit } = await installed('growth.tools/dist/toolkit.js');
const { pptxSelectionReply } = await installed('contracts/dist/tool.js');
const { inlineToolResultBytes } = await installed('contracts/dist/schema.js');
const [fixtures, output] = process.argv.slice(2);
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const fixture = name => readFileSync(join(fixtures, 'pptx-' + name + '.pptx'));
const samples = {
  geometry: '18-canvas-geometry-and-groups',
  masters: '42-notes-and-handout-masters',
  model: '81-reusable-survey-prism-model',
};
const quality = [1, undefined].map(page => ({ scope: 'quality', issueKind: 'overflow', page }));
const masters = ['handout', 'notes'].map(kind => ({
  scope: 'auxiliary-master', masterPartPath: 'ppt/' + kind + 'Masters/' + kind + 'Master1.xml', shapeId: '2',
}));
const model = { scope: 'model3d', page: 1 };
const modelImage = { ...model, shapeId: '87' };

function stableViews(doc, selectors, count) {
  const ast = doc.ast(), state = doc.state();
  const read = () => selectors.map(selector => doc.preview({ view: 'pptx-agent-ast', selector }).pptx);
  const first = read();
  for (let i = 1; i < count; i++) assert.deepEqual(read(), first);
  assert.strictEqual(doc.ast(), ast);
  assert.deepEqual(doc.state(), state);
  return first;
}

function checkHistory(sample, selectors, command, verify) {
  const name = samples[sample] + '.pptx', input = fixture(samples[sample]), source = sha(input);
  const doc = open(name, input);
  const file = join(output, name);
  let edited;
  try {
    const views = () => stableViews(doc, selectors, sample === 'model' ? 256 : 128);
    const original = views();
    verify(original, false);
    assert.ok(doc.apply(command(doc.ast())).changed);
    edited = views();
    verify(edited, true);
    assert.ok(doc.undo());
    assert.deepEqual(views(), original);
    assert.ok(doc.redo());
    assert.deepEqual(views(), edited);
    writeFileSync(file, doc.serialize());
  } finally { doc.close() }
  assert.equal(sha(input), source);
  const saved = readFileSync(file), reloaded = open(name, saved);
  try {
    const current = stableViews(reloaded, selectors, 2);
    verify(current, true);
    assert.deepEqual(current, edited);
    writeFileSync(file + '.json', JSON.stringify({ build: buildId(), source, saved: sha(saved), current }, null, 2));
  } finally { reloaded.close() }
}

test('overflow issues follow the transformed shape on the selected page and across the deck', () => {
  checkHistory('geometry', quality, ast => ({
    kind: 'presentation.setShapeTransform', slideId: '256', shapeId: '2',
    bounds: { ...ast.presentation.slides[0].elements.find(s => s.id === '2').bounds, x: -12700 },
  }), ([page, deck], changed) => {
    assert.equal(page.issues.total, changed ? 1 : 0);
    assert.deepEqual(page.issues.items, deck.issues.items);
  });
});

test('editing a handout placeholder does not change its namesake in the notes master', () => {
  checkHistory('masters', masters, () => ({
    kind: 'presentation.setAuxiliaryMasterPlaceholder', masterPartPath: masters[0].masterPartPath, shapeId: '2',
    bounds: { x: 1016000, y: 250000, width: 1920000, height: 400000 },
  }), ([handout, notes], changed) => {
    assert.equal(handout.shape.bounds.x, changed ? 1016000 : 635000);
    assert.equal(notes.shape.text, 'Inspection reference');
  });
});

test('the model view follows native crop edits to its fallback image', () => {
  checkHistory('model', [modelImage], ast => ({
    kind: 'presentation.setImageCrop', slideId: ast.presentation.slides[0].id, shapeId: '87',
    crop: { left: 6, right: 5, top: 2, bottom: 1 },
  }), ([value], changed) => {
    assert.equal(value.models.items.length, 1);
    assert.equal(value.models.items[0].fallback.crop.left, changed ? 6 : 0);
  });
});

test('nested and duplicate image IDs retain depth-first lookup and paging in read-only model views', () => {
  const doc = open('models.pptx', fixture(samples.model));
  try {
    const original = doc.ast(), page = original.presentation.slides[0], photos = page.elements;
    assert.deepEqual(photos.map(p => p.id), ['87', '88']);
    const group = (id, children) => ({ id, type: 'group', children });
    const extra = { ...photos[0], resourceId: 'later.png' };
    const nested = group('80', [group('81', [photos[0]]), photos[1]]);
    const many = Array.from({ length: 200 }, (_, i) => group(String(i + 500), [{ id: String(i + 900), type: 'shape' }]));
    const cases = [
      [nested], [nested, extra], [extra, nested], [group('100', [nested, extra])],
      [photos[1]], [{ ...photos[0], type: 'shape' }], [], [...many, nested],
    ];
    let count = 0;
    for (const [index, elements] of cases.entries()) {
      const ast = { ...original, presentation: { ...original.presentation, slides: [{ ...page, elements }] } };
      for (const selection of [{}, { shapeId: '87' }, { shapeId: '77' }, { shapeId: '78' },
        { shapeId: 'unknown' }, { limit: 1 }, { offset: 1, limit: 1 }, { offset: 2, limit: 1 }]) {
        const { items } = project(ast, { ...model, ...selection }).pptx.models;
        if (selection.shapeId === 'unknown' || selection.offset === 2) assert.deepEqual(items, []);
        else if (['87', '77'].includes(selection.shapeId)) {
          assert.deepEqual(items.map(item => item.drawingId), ['87']);
          if ([4, 5, 6].includes(index)) assert.equal(items[0].fallback, undefined);
          else assert.equal(items[0].fallback.resourceId, [1, 3].includes(index) ? 'later.png' : photos[0].resourceId);
        } else if (selection.shapeId === '78' || selection.offset === 1) {
          assert.deepEqual(items.map(item => item.drawingId), ['88']);
        } else assert.deepEqual(items.map(item => item.drawingId), selection.limit ? ['87'] : ['87', '88']);
        count++;
      }
    }
    assert.equal(count, 64);
    assert.strictEqual(doc.ast(), original);
  } finally { doc.close() }
});

test('tool replies preserve live AST selections across the inline and detail size boundary', () => {
  let detail;
  const tools = new ToolKit({}, {}, { create(name, bytes) {
    detail = bytes;
    return { id: 'local-detail' };
  } }, {}, () => assert.fail('Unexpected tool dispatch'));
  const context = { session: { id: 'test-session', workspaceId: 'local' } };
  const sizes = [];
  for (const [sample, selectors] of [
    ['geometry', quality], ['masters', masters], ['model', [modelImage]],
    ['large', [4, 16].map(limit => ({ scope: 'slides', limit }))],
  ]) {
    const bytes = sample === 'large'
      ? derive(300, fixture('55-audio-video-captions'), new Date(2026, 11, 16, 10, 23, 14))
      : fixture(samples[sample]);
    const name = sample + '.pptx', doc = open(name, bytes);
    try {
      const views = [{ type: 'document', resource: sample, name, path: '/test/' + name }];
      const ast = doc.ast(), state = doc.state();
      for (const selector of selectors) {
        const content = doc.preview({ view: 'pptx-agent-ast', selector });
        const value = { document: { format: 'pptx', readSource: 'live', id: sample, revision: 0, astRevision: content.revision }, content };
        const text = JSON.stringify(value);
        const expected = JSON.stringify({ ok: true, text, value, views });
        const size = Buffer.byteLength(expected);
        assert.ok(size <= 39 + 9 * text.length + 3 * JSON.stringify(views).length);
        sizes.push(size);
        for (let i = 0; i < 128; i++) {
          detail = undefined;
          const actual = tools.compactResult(pptxSelectionReply(value, views), context, 'document_read');
          if (size < inlineToolResultBytes) {
            assert.equal(detail, undefined);
            assert.equal(actual.text, text);
            assert.strictEqual(actual.value, value);
          } else {
            assert.equal(actual.detailResource, 'local-detail');
            assert.equal(detail.toString(), expected);
          }
        }
      }
      assert.strictEqual(doc.ast(), ast);
      assert.deepEqual(doc.state(), state);
    } finally { doc.close() }
  }
  assert.ok(Math.min(...sizes) < inlineToolResultBytes && Math.max(...sizes) >= inlineToolResultBytes, JSON.stringify(sizes));
});
