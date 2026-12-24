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
import test from 'node:test';
import { installed } from '../scripts/document-check.mjs';

const { createSlideDrawingTools } = await installed('growth.document.pptx/dist/ui/slide-drawing-tools.js');

function editor() {
  const reads = [], edits = [], dataset = {};
  const canvas = {
    app:{language:'en'}, editable:true, shapes:['source'], pendingMutation:Promise.resolve(),
    currentSlide:() => ({id:'A'}), currentSlideSurface:() => null,
    async edit(command) { edits.push(command) },
    documentRoot:{dataset}, pageChoice:0, selectionChoice:0,
    async read(query) { reads.push(query); return {content:{token:'captured', hasTiming:true}} },
  };
  const host = { syncRibbon() {}, dismiss() {} };
  const tools = createSlideDrawingTools(canvas, host);
  return {tools, canvas, reads, edits, dataset};
}

test('tools are per editor and switching a preset does not toggle a different one off', () => {
  const {tools, dataset} = editor();
  const other = editor();
  tools.draw({kind:'preset', preset:'rect'});
  tools.draw({kind:'preset', preset:'triangle'});
  assert.equal(tools.drawing.preset, 'triangle');
  assert.equal(dataset.slideDrawTool, 'preset');
  assert.equal(other.tools.drawing, undefined);
  tools.draw({kind:'preset', preset:'triangle'});
  assert.deepEqual(dataset, {});
  tools.draw({kind:'connector'});
  tools.draw({kind:'connector', preset:'straightConnector1'});
  assert.equal(tools.drawing, undefined);
  tools.textBox(true);
  assert.equal(tools.drawing.vertical, true);
  assert.ok(tools.escape(true));
  assert.ok(tools.drawing);
  assert.ok(tools.escape(false));
  assert.equal(tools.escape(false), false);
});

test('a late brush reply cannot replace another tool or write after leaving edit mode', async () => {
  const {tools, canvas, edits, dataset} = editor();
  const wait = Promise.withResolvers();
  canvas.read = () => wait.promise;
  const opening = tools.startBrush('animation');
  const applied = tools.useBrush({id:'A'}, {id:'other'});
  tools.draw({kind:'inkEraser'});
  wait.resolve({content:{token:'stale', hasTiming:true}});
  await Promise.all([opening, applied]);
  assert.deepEqual(dataset, {slideDrawTool:'inkEraser'});
  await tools.startBrush('format');
  canvas.editable = false;
  await tools.useBrush({id:'A'}, {id:'other'});
  assert.deepEqual(edits, []);
});

test('a failed capture leaves the next drawing tool intact', async () => {
  const {tools, canvas, edits} = editor();
  const wait = Promise.withResolvers();
  canvas.read = () => wait.promise;
  const opening = tools.startBrush('animation');
  tools.textBox(false);
  wait.resolve({content:{token:'no-animation'}});
  await assert.rejects(opening, /animation|动画/u);
  assert.equal(tools.drawing.kind, 'textBox');
  assert.deepEqual(edits, []);
});

test('the text brush reads no binary clipboard and respects cell text locks', async () => {
  const {tools, canvas, reads, edits} = editor();
  canvas.cell = 'one';
  const shape = {id:'source', rows:[{cells:[{id:'one', text:'x'}, {id:'two', text:'y'}]}]};
  await tools.startBrush('format', false, {bold:true}, true);
  await tools.useBrush({id:'A'}, shape, 'one');
  await tools.useBrush({id:'A'}, {...shape, locks:{noTextEdit:true}}, 'two');
  assert.equal(tools.brush, 'format');
  assert.deepEqual(edits, []);
  await tools.useBrush({id:'A'}, shape, 'two');
  assert.deepEqual(reads, []);
  assert.deepEqual(edits, [{kind:'presentation.formatTextRange', slideId:'A',
    shapeId:'source', cellId:'two', style:{bold:true}}]);
  assert.equal(tools.brush, undefined);
});

test('a continuous animation brush uses one captured token across slides until cancelled', async () => {
  const {tools, reads, edits} = editor();
  await tools.startBrush('animation', true);
  await tools.useBrush({id:'A'}, {id:'first'});
  await tools.useBrush({id:'B'}, {id:'second'});
  assert.equal(tools.brush, 'animation');
  assert.ok(tools.escape(false));
  await tools.useBrush({id:'C'}, {id:'ignored'});
  assert.deepEqual(reads, [{view:'shape-clipboard', slideId:'A', shapeIds:['source'], native:true, purpose:'animation'}]);
  assert.deepEqual(edits, ['first','second'].map((shapeId,i) => ({
    kind:'presentation.paintShapeAnimation', slideId:i ? 'B' : 'A', shapeId, clipboardToken:'captured',
  })));
});
