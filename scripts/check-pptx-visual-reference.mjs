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
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-visual-reference');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const file = 'pptx-75-master-font-transform-comparison.pptx';
const oldLayouts = [6,14,6,15,6,7];
const newLayouts = [14,14,6,15,6,7];
const oldMasters = [1,3,1,3,1,1];
const newMasters = [3,3,1,3,1,1];
const oldBackgrounds = ['#CBE9F2','#F8EEC5','#CBE9F2','#EBDEF6','#F6D9E6','#F1E4D2'];
const newBackgrounds = ['#F8EEC5',...oldBackgrounds.slice(1)];

function check(presentation, revised) {
  const slides = presentation.slides;
  assert.deepEqual(slides.map(s => s.layout.partPath), (revised ? newLayouts : oldLayouts).map(i => `ppt/slideLayouts/slideLayout${i}.xml`));
  assert.deepEqual(slides.map(s => s.master.partPath), (revised ? newMasters : oldMasters).map(i => `ppt/slideMasters/slideMaster${i}.xml`));
  assert.deepEqual(slides.map(s => s.background.fill.color), revised ? newBackgrounds : oldBackgrounds);
  assert.deepEqual(slides[0].elements.find(e => e.id === '2').bounds, revised
    ? { x: 1320000, y: 490000, width: 6500000, height: 820000 }
    : { x: 760000, y: 350000, width: 6500000, height: 820000 });
  const font = slides[2].elements.find(e => e.id === '701').textBody;
  assert.equal(font.properties.overflow, revised ? 'text-autofit' : 'none');
  assert.equal(font.properties.verticalOverflow, 'clip');
  assert.equal(font.paragraphs[0].runs[0].fontFamily, 'Menlo');
  assert.match(font.text, /GATE 11 REPORTS SAFE PASSAGE/u);
  const group = slides[3].elements.find(e => e.id === '7');
  assert.equal(group.rotation, revised ? -30 : 20);
  assert.equal(group.flipHorizontal, true);
  assert.deepEqual(group.childBounds, { x: 2914650, y: 2400300, width: 5562600, height: 2071750 });
  assert.deepEqual(group.children.map(child => [child.id, child.rotation]), [['4',18], ['5',0]]);
  const layered = slides[5].elements.filter(e => ['5','801'].includes(e.id));
  assert.deepEqual(layered.map(e => e.type), revised ? ['shape','chart'] : ['chart','shape']);
  assert.ok(layered.find(e => e.type === 'chart').series.length > 0);
}

test('PPTX-V131/V132/V133/V134 independently edits a six-page document with master, fixed-font, rotated group and chart layers', async () => {
  const original = readFileSync(join(fixtures, file));
  const session = createPptxDocumentSession(file, original);
  try {
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    const prior = session.preview().presentation;
    check(prior, false);
    const group = prior.slides[3].elements.find(e => e.id === '7');
    const commands = [
      { kind: 'presentation.setSlideLayout', slideId: prior.slides[0].id, layoutPartPath: 'ppt/slideLayouts/slideLayout14.xml' },
      { kind: 'presentation.setTextBoxProperties', slideId: prior.slides[2].id, shapeId: '701', properties: { overflow: 'text-autofit' } },
      { kind: 'presentation.setShapeTransform', slideId: prior.slides[3].id, shapeId: '7', bounds: group.bounds, rotation: -30 },
      { kind: 'presentation.reorderShape', slideId: prior.slides[5].id, shapeId: '801', position: 0 },
    ];
    for (const command of commands) assert.ok(session.apply(command).changed, command.kind);
    const bytes = session.save();
    const parts = unzipSync(bytes);
    const changed = new Set(['ppt/slides/_rels/slide1.xml.rels','ppt/slides/slide3.xml','ppt/slides/slide4.xml','ppt/slides/slide6.xml']);
    for (const [path, source] of Object.entries(unzipSync(original))) {
      if (changed.has(path)) assert.notDeepEqual(parts[path], source, path);
      else assert.deepEqual(parts[path], source, path);
    }
    const reopened = createPptxDocumentSession(file, bytes);
    try {
      check(reopened.preview().presentation, true);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'comparison-75-visual-geometry-model-reopened.pptx'), bytes);
  } finally { session.close(); }
});
