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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import {
  buildVectorAppearanceFixture, buildVectorFixture, height, originalProbes, shapeSpecs,
  vectorAppearanceFixture, vectorAppearanceProbes, vectorAppearanceSpecs, vectorFixture, vectorProbes, width,
} from '../pdf-vector-objects-fixture.mjs';
import { buildFormFixture, formFixture, formProbes, repeated, reusable } from '../pdf-form-objects-fixture.mjs';
import { comparePage } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { environmentBonds } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { createPdfPreviewDocumentSourceFromAst: reader } = await engine('pdfEngine');
const { readPdfAstContentStream: stream } = await engine('document/pdfDocumentAst');
const { pdfRef: ref } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { planPdfVectorOutline } = await engine('editing/pdfPageVectorEditing');
const add = shape => ({ operation: 'addVectorShape', pageNumber: 1, ...shape });
const object = (ast, number) => ast.model.resolve(ref(number));
const nodes = (ast, number) => stream(ast, ref(number)).nodes;
const contents = ast => ast.model.getPages()[0].dict.entries.Contents;

async function selection(file, ast) {
  const source = reader(file, ast, { environmentBonds });
  const view = await source.createPreviewSnapshot(undefined, { textHitGeometry: true });
  assert.deepEqual(view.astRevision, { documentId: ast.documentId, revision: ast.revision });
  return view.pages[0];
}

async function sequence(t, file, build, label, original) {
  const source = join(fixtures, file), input = sample(file), records = [];
  assert.deepEqual(input, build());
  t.after(() => {
    assert.deepEqual(readFileSync(source), input);
    save(label, records);
  });
  async function check(path, bytes, name, probes) {
    const ast = parse(bytes), stage = label + '-' + name;
    assert.deepEqual(compile(ast), bytes);
    const frame = await comparePage(path, ast, stage);
    const background = frame.native.getContext('2d');
    background.save();
    background.globalCompositeOperation = 'destination-over';
    background.fillStyle = 'white';
    background.fillRect(0, 0, width, height);
    background.restore();
    for (const surface of [frame.native, frame.reference]) {
      assert.deepEqual([surface.width, surface.height], [width, height]);
      const context = surface.getContext('2d');
      for (const [x, y, expected] of probes) {
        const pixel = [...context.getImageData(x, height - y, 1, 1).data];
        assert.equal(pixel[3], 255);
        assert.ok(expected.every((v, i) => Math.abs(pixel[i] - v) < 7), JSON.stringify({ stage, x, y, pixel, expected }));
      }
    }
    records.push({ stage, sha256: sha(bytes), rendered: frame.rendered, probes: probes.length });
    return { ast, bytes, path, page: await selection(path, ast) };
  }
  const baseline = await check(source, input, 'source', original);
  let last = baseline;
  async function step(name, probes, edit) {
    const doc = open(last.path, last.bytes, { environmentBonds });
    try {
      // Targets are bound to a live document revision. Only object numbers cross a reload.
      const page = await selection(last.path, doc.ast());
      edit(doc, page);
      const bytes = Buffer.from(doc.serialize()), path = join(out, label + '-' + name + '.pdf');
      assert.deepEqual(bytes, compile(doc.ast()));
      assert.deepEqual(bytes.subarray(0, last.bytes.length), last.bytes);
      writeFileSync(path, bytes);
      last = await check(path, readFileSync(path), name, probes);
      return last;
    } finally { doc.close() }
  }
  return { baseline, step };
}

test('Four native shapes reset inherited graphics state and retain selectable painting operators', async t => {
  const { baseline, step } = await sequence(t, vectorFixture, buildVectorFixture, 'vectors', originalProbes);
  await step('first-two', [...originalProbes.slice(0, 2), ...vectorProbes.slice(0, 4)], doc => {
    const original = doc.ast();
    assert.throws(() => doc.apply(add({ ...shapeSpecs[0], width: 0 })), /finite positive region/u);
    assert.throws(() => doc.apply(add({ ...shapeSpecs[0], shape: 'line' })), /needs a stroke/u);
    assert.throws(() => doc.apply(add({ ...shapeSpecs[0], fillColor: [0, , 1] })), /RGB/u);
    assert.strictEqual(doc.ast(), original);
    checkedEdit(doc, { operation: 'batch', edits: shapeSpecs.slice(0, 2).map(add) });
  });
  const { ast, page } = await step('all', [...originalProbes.slice(0, 2), ...vectorProbes], doc => {
    for (const shape of shapeSpecs.slice(2)) checkedEdit(doc, add(shape));
  });
  const streams = contents(ast).map(value => ast.model.resolve(value));
  assert.deepEqual(streams.map(item => item.dict.entries.MokrewVectorBoundary?.value).filter(Boolean), ['Start', 'End']);
  for (const n of [4, 5]) assert.deepEqual(object(ast, n), object(baseline.ast, n));
  const shapes = page.pathHits.map(({ source }) => {
    const number = source.streamObjectNumber, operators = nodes(ast, number);
    assert.equal(operators[0].operator, 'q');
    assert.equal(operators[source.startOperatorIndex].operator, 'm');
    assert.equal(operators.at(-1).operator, 'Q');
    return [object(ast, number).dict.entries.MokrewVectorShape.value, operators[source.operatorIndex].operator];
  });
  assert.deepEqual(shapes, [['rectangle', 'B'], ['ellipse', 'f'], ['triangle', 'f'], ['line', 'S']]);
});

test('Repeated outlining keeps two closed subpaths and supports front, back and deletion', async t => {
  const colors = vectorAppearanceProbes;
  const { step } = await sequence(t, vectorAppearanceFixture, buildVectorAppearanceFixture, 'order', colors.original);
  const outline = target => ({ operation: 'setVectorOutline', pageNumber: 1, target, strokeColor: [1, 0, 1], strokeWidth: 6 });
  const order = (target, order) => ({ operation: 'orderVectorShape', pageNumber: 1, target, order });
  const first = await step('outline', colors.outline, (doc, page) => {
    assert.equal(page.pathHits.length, 1);
    const target = page.pathHits[0].source;
    const base = doc.ast();
    // Raw byte positions are validated by the planner. The editor resolves them from the live node.
    assert.throws(() => planPdfVectorOutline(base.model, outline({ ...target, start: target.start + 1 })), /stale/u);
    assert.throws(() => doc.apply(order(target, 'front')), /independent shape/u);
    assert.strictEqual(doc.ast(), base);
    checkedEdit(doc, outline(target));
    const changed = doc.ast();
    assert.throws(() => doc.apply(outline(target)), { code: 'PDF_AST_REVISION_CONFLICT' });
    assert.strictEqual(doc.ast(), changed);
  });
  assert.deepEqual(nodes(first.ast, 4).map(node => node.operator).filter(op => ['h', 'B*'].includes(op)), ['h', 'h', 'B*']);
  const second = await step('repeat', colors.outline, (doc, page) => checkedEdit(doc, outline(page.pathHits[0].source)));
  assert.equal(nodes(second.ast, 4).filter(node => node.operator === 'q').length, 1);
  const added = await step('inserted', [...colors.outline, ...colors.inserted], doc => {
    for (const shape of vectorAppearanceSpecs) checkedEdit(doc, add(shape));
  });
  const number = added.page.pathHits.find(hit => hit.source.vectorLayer).source.streamObjectNumber;
  const byStream = (page, n) => page.pathHits.find(hit => hit.source.streamObjectNumber === n).source;
  const move = (side, probes) => step(side, [...colors.outline, ...probes], (doc, page) => {
    checkedEdit(doc, order(byStream(page, number), side));
  });
  const back = await move('back', colors.behind);
  assert.equal(contents(back.ast)[0].objectNumber, number);
  const front = await move('front', colors.front);
  assert.equal(contents(front.ast).at(-1).objectNumber, number);
  for (const n of [4, 5, number]) assert.deepEqual(object(front.ast, n), object(added.ast, n));
  const deleted = await step('removed', [[40, 89, [255, 255, 255]], ...colors.front], (doc, page) => {
    checkedEdit(doc, { operation: 'deleteVectorPath', pageNumber: 1, target: byStream(page, 4) });
  });
  assert.equal(deleted.page.pathHits.some(hit => hit.source.streamObjectNumber === 4), false);
  assert.deepEqual(object(deleted.ast, 5), object(front.ast, 5));
});

test('Detaching a shared Form copies nested resources and deleting a placement preserves its sibling', async t => {
  const { baseline, step } = await sequence(t, formFixture, buildFormFixture, 'forms', formProbes.source);
  const fill = target => ({ operation: 'setFormInstanceFill', pageNumber: 1, target, fillColor: [0, .6, .25] });
  const detached = await step('detached', formProbes.source, (doc, page) => {
    assert.deepEqual(page.formHits.map(({ source: hit }) => [hit.streamObjectNumber, hit.streamIndex, hit.formObjectNumber]),
      [[4, 0, 6], [4, 2, 6]]);
    const target = page.formHits[0].source;
    const detach = { operation: 'detachFormInstance', pageNumber: 1, target };
    const base = doc.ast();
    assert.throws(() => doc.apply({ ...detach, target: { ...target, streamIndex: 1 } }), /page occurrence/u);
    assert.throws(() => doc.apply(fill(target)), /own resource/u);
    assert.strictEqual(doc.ast(), base);
    checkedEdit(doc, detach);
  });
  const [owned, sibling] = detached.page.formHits.map(hit => hit.source);
  assert.equal(owned.privateResources, true);
  assert.equal(owned.editableFill, true);
  assert.deepEqual([sibling.formObjectNumber, sibling.streamObjectNumber], [6, 4]);
  assert.notEqual(owned.streamObjectNumber, 4);
  const { ast } = detached;
  const resources = ast.model.resolve(object(ast, owned.formObjectNumber).dict.entries.Resources).entries;
  const nested = ast.model.resolve(resources.XObject).entries.Badge;
  assert.notEqual(nested.objectNumber, 8);
  assert.notEqual(ast.model.resolve(resources.ExtGState).entries.Accent.objectNumber, 9);
  assert.notEqual(ast.model.resolve(nested).dict.entries.Resources.objectNumber, 10);
  for (let i = 4; i <= 10; i++) assert.deepEqual(object(ast, i), object(baseline.ast, i));
  const changed = await step('fill', formProbes.private, (doc, page) => checkedEdit(doc, fill(page.formHits[0].source)));
  assert.deepEqual(object(changed.ast, 6).data, object(baseline.ast, 6).data);
  const one = [...formProbes.private, formProbes.authored[0]];
  const triangle = page => page.formHits.find(hit => hit.source.reusableShape === 'triangle').source;
  const created = await step('new', one, doc => checkedEdit(doc, { operation: 'addReusableForm', pageNumber: 1, ...reusable }));
  const number = triangle(created.page).formObjectNumber;
  const final = await step('repeat', [...formProbes.private, ...formProbes.authored], (doc, page) => {
    checkedEdit(doc, { operation: 'placeReusableForm', pageNumber: 1, target: triangle(page), ...repeated });
  });
  const shared = final.page.formHits.map(hit => hit.source).filter(item => item.reusableShape);
  assert.deepEqual(shared.map(item => item.formObjectNumber), [number, number]);
  const shape = object(final.ast, number);
  assert.equal(shape.dict.entries.Subtype.value, 'Form');
  assert.equal(shape.dict.entries.Resources.kind, 'dict');
  assert.equal(nodes(final.ast, number).filter(node => node.operator === 'l').length, 2);
  const deleted = await step('delete', [...one, [195, 58, [255, 255, 255]]], (doc, page) => {
    checkedEdit(doc, { operation: 'deleteFormInstance', pageNumber: 1, target: page.formHits.at(-1).source });
  });
  assert.equal(deleted.page.formHits.length, 3);
  assert.deepEqual(object(deleted.ast, number), shape);
});
