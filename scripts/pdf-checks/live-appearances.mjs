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
import * as files from 'node:fs';
import * as processes from 'node:child_process';
import { join } from 'node:path';
import test from 'node:test';
import { installed } from '../document-check.mjs';
import { formFixture, formProbes } from '../pdf-form-objects-fixture.mjs';
import { comparePage } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas, environmentBonds, raster } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { createPdfPreviewDocumentSourceFromAst: reader } = await engine('pdfEngine');
const { extractPdfDocumentStructure: structure } = await engine('document/pdfDocumentStructure');
const { applyPdfDocumentAstMutation: mutate, readPdfAstContentStream: stream,
  replacePdfContentStreamAstNodes: replace } = await engine('document/pdfDocumentAst');
const { renderPdfPageToCanvas: paint } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const { createCanvas, DOMMatrix, Image } = canvas;
const browserRuntime = { window: { DOMMatrix, DOMException, Image }, document: { createElement: () => createCanvas(1, 1) } };

function ref(id) {
  const [objectNumber, generationNumber] = id.split(':').map(Number);
  return { kind: 'ref', objectNumber, generationNumber };
}

function appearance(ast, item) {
  const id = item.appearance.normal[0].ref;
  assert.ok(ast.contentStreams.has(id.replace(':', ' ')));
  const target = ref(id);
  return { target, nodes: stream(ast, target).nodes };
}

const memo = ast => structure(ast.model).formFields.find(field => field.name === 'inspection.memo');
const annotations = ast => structure(ast.model).pageAnnotations.get(1);
const signature = ast => structure(ast.model).formFields[0];

function checkAppearance(label, file, prepare) {
  test(label + ' paints the edited AST before save and identical pixels on reopen', async t => {
    const path = join(fixtures, file), bytes = sample(file);
    const doc = open(path, bytes, { environmentBonds });
    t.after(() => doc.close());
    const before = doc.ast();
    const { command, number = 1, inspect } = prepare(before);
    assert.ok(number >= 1);
    const original = await raster(path, before, number, 1);
    const action = doc.apply(command);
    assert.equal(action.changed, true);
    const edited = doc.ast();
    const inspectSaved = inspect(edited, id => assert.ok(action.changedNodeIds.includes(id), id));
    const live = await raster(path, edited, number, 1);
    assert.notEqual(sha(live), sha(original));
    files.writeFileSync(join(out, label + '-source.png'), original);
    files.writeFileSync(join(out, label + '-unsaved.png'), live);
    doc.undo();
    assert.strictEqual(doc.ast(), before);
    doc.redo();
    assert.strictEqual(doc.ast(), edited);
    const result = join(out, label + '.pdf');
    files.writeFileSync(result, doc.serialize());
    const saved = files.readFileSync(result);
    assert.deepEqual(saved, Buffer.from(compile(edited)));
    const reopened = parse(saved);
    inspectSaved(reopened);
    const { rendered } = await comparePage(result, reopened, label, undefined, number);
    assert.equal(rendered.native, sha(live));
    assert.deepEqual(files.readFileSync(path), bytes);
    save(label, { file, number, initial: sha(original), unsaved: sha(live), rendered, changed: action.changedNodeIds });
  });
}

checkAppearance('field-widget', 'pdf-14-form-tree-and-validation.pdf', before => ({
  number: memo(before).widgets[0].pageNumber,
  command: { operation: 'setFormFieldValue', fieldName: 'inspection.memo', value: 'Bay 5\nOK' },
  inspect(ast, changed) {
    const field = memo(ast), widget = field.widgets[0];
    assert.equal(field.value, 'Bay 5\nOK');
    for (const { ref } of [field, widget]) changed('pdf:object:' + ref);
    const { target, nodes } = appearance(ast, widget);
    assert.deepEqual(nodes.filter(node => node.operator === 'Tj').map(node => node.operands[0]), ['Bay 5', 'OK']);
    for (const node of nodes) changed(node.nodeId);
    assert.equal(ast.model.resolve(target).data.length, 0);
    return saved => {
      assert.ok(saved.model.resolve(target).data.length > 0);
      assert.equal(memo(saved).value, field.value);
    };
  },
}));

checkAppearance('outline', 'pdf-18-annotation-review-and-measurement.pdf', before => {
  const outline = annotations(before).find(item => item.contents === 'Handoff outline');
  const prior = ref(outline.appearance.normal[0].ref), color = [.1, .4, .7];
  return {
    command: { operation: 'updateShapeAnnotation', pageNumber: 1, annotationId: outline.id, color },
    inspect(ast, changed) {
      const { target, nodes } = appearance(ast, annotations(ast).find(item => item.id === outline.id));
      const stroke = nodes.find(node => node.operator === 'RG');
      assert.deepEqual(stroke.operands, color);
      changed(stroke.nodeId);
      assert.deepEqual(ast.model.resolve(prior).data, before.model.resolve(prior).data);
      return saved => assert.deepEqual(stream(saved, target).nodes.find(node => node.operator === 'RG').operands, color);
    },
  };
});

checkAppearance('highlight', 'pdf-19-annotation-exchange.pdf', () => ({
  command: { operation: 'importAnnotations', dataBase64: sample('pdf-19-review-exchange.xfdf').toString('base64') },
  inspect(ast, changed) {
    const { target, nodes } = appearance(ast, annotations(ast).find(item => item.name === 'nd-highlight'));
    assert.deepEqual(nodes.slice(0, 2).map(({ operator, operands }) => [operator, operands]),
      [['q', []], ['cm', [1, 0, 0, 1, 3, 1]]]);
    changed(nodes.find(node => node.operator === 'f').nodeId);
    assert.equal(ast.model.resolve(target).data.length, 0);
    return saved => assert.ok(stream(saved, target).nodes.some(node => node.operator === 'f'));
  },
}));

checkAppearance('unsigned-mark', 'pdf-30-signature-fields-and-appearances.pdf', before => {
  const field = signature(before), widget = field.widgets[0];
  return {
    number: widget.pageNumber,
    command: { operation: 'setSignatureAppearance', fieldId: field.id, widgetId: widget.id,
      mimeType: 'image/png', dataBase64: sample('signature-30-blue-review.png').toString('base64') },
    inspect(ast, changed) {
      assert.equal(signature(ast).value, undefined);
      const { target, nodes } = appearance(ast, signature(ast).widgets[0]);
      assert.deepEqual(nodes.map(node => node.operator), ['q', 'cm', 'Do', 'Q']);
      assert.equal(nodes[2].operands[0].value, 'MokrewSignature');
      for (const node of nodes) changed(node.nodeId);
      assert.equal(ast.model.resolve(target).data.length, 0);
      return saved => {
        assert.ok(saved.model.resolve(target).data.length > 0);
        assert.equal(signature(saved).value, undefined);
      };
    },
  };
});

test('Cleanup keeps the font referenced by unsaved text in a detached copy', async t => {
  const { inspectPdfResourceCleanup: plan, createPdfResourceCleanupCopy: clean } = await engine('editing/pdfResourceCleanup');
  const file = 'pdf-72-unused-resource-witness.pdf', bytes = sample(file), text = 'UNSAVED RESOURCE TEST';
  const doc = open(file, bytes);
  t.after(() => doc.close());
  const ast = checkedEdit(doc, { operation: 'appendText', pageNumber: 1, x: 25, y: 45, text });
  const { removals } = plan(ast);
  assert.ok(removals.some(item => item.name === 'DeadFont'));
  assert.ok(!removals.some(item => /^MokrewHelvetica/u.test(item.name)));
  const copy = Buffer.from(clean(ast).base64, 'base64'), path = join(out, 'cleaned.pdf');
  files.writeFileSync(path, copy);
  const saved = parse(copy);
  assert.ok(!plan(saved).removals.some(item => item.name === 'DeadFont'));
  const { page } = await comparePage(path, saved, 'cleaned');
  assert.ok(page.textItems.some(item => item.text === text));
  assert.strictEqual(doc.ast(), ast);
  assert.equal(doc.state().dirty, true);
  assert.deepEqual(files.readFileSync(join(fixtures, file)), bytes);
});

const purple = [.56, .13, .68], purpleRgb = purple.map(value => Math.round(value * 255));

function recolor(ast, target) {
  const old = stream(ast, target);
  const i = old.nodes.findLastIndex(node => node.operator === 'rg');
  assert.ok(i >= 0);
  const nodes = old.nodes.with(i, { ...old.nodes[i], operands: purple });
  const edited = mutate(ast, { contentStreams: [{ ref: target, ast: replace(old, nodes) }] });
  const fill = stream(edited, target).nodes[i];
  assert.deepEqual(fill.operands, purple);
  assert.equal(fill.nodeId, old.nodes[i].nodeId);
  assert.strictEqual(edited.model.resolve(target), ast.model.resolve(target));
  assert.equal(edited.documentId, ast.documentId);
  assert.notEqual(edited.revision, ast.revision);
  return edited;
}

function probe(surface, points, index, stage) {
  const ctx = surface.getContext('2d');
  for (const point of points) {
    const [x, y] = point, expected = point[index];
    const pixel = [...ctx.getImageData(x, surface.height - y, 1, 1).data];
    assert.ok(pixel[3] === 255 && expected.every((channel, i) => Math.abs(pixel[i] - channel) <= 7),
      JSON.stringify({ stage, x, y, expected, pixel }));
  }
}

async function checkFill(label, file, locate) {
  const path = join(fixtures, file), bytes = sample(file), initial = parse(bytes);
  const { target, number, points } = locate(initial);
  const retained = reader(path, initial);
  async function preview(source, ast, stage, index) {
    const snapshot = await source.createPreviewSnapshot(undefined, { pageOffset: number - 1, pageLimit: 1 });
    assert.deepEqual(snapshot.astRevision, { documentId: ast.documentId, revision: ast.revision });
    const page = snapshot.pages[0];
    assert.ok(page.astSelection?.nodeId);
    const surface = createCanvas(1, 1);
    await paint({ canvas: surface, page, renderResources: snapshot.renderResources, scale: 1, browserRuntime });
    probe(surface, points, index, stage);
    const png = surface.toBuffer('image/png');
    files.writeFileSync(join(out, label + '-' + stage + '.png'), png);
    return sha(png);
  }
  const original = await preview(retained, initial, 'source', 2);
  const edited = recolor(initial, target);
  const live = await preview(reader(path, edited), edited, 'unsaved', 3);
  assert.notEqual(live, original);
  assert.equal(await preview(retained, initial, 'retained', 2), original);
  const result = join(out, label + '.pdf');
  files.writeFileSync(result, compile(edited));
  const reopened = parse(files.readFileSync(result));
  assert.equal(await preview(reader(result, reopened), reopened, 'reopened', 3), live);
  const { native, reference, rendered } = await comparePage(result, reopened, label, undefined, number);
  assert.deepEqual([native.width, native.height], [reference.width, reference.height]);
  probe(native, points, 3, 'native');
  probe(reference, points, 3, 'Poppler');
  assert.deepEqual(files.readFileSync(path), bytes);
  save(label, { file, number, target, points, original, live, rendered });
}

test('Widget fill comes from the current AST while retained readers keep their own revision', async () => {
  const { inspectPdfAnnotationAppearances } = await engine('document/pdfAnnotationAppearanceRegistry');
  await checkFill('widget', 'pdf-74-standard-annotation-appearance-atlas.pdf', ast => {
    const widget = inspectPdfAnnotationAppearances(ast.model).entries.find(row => row.name === 'Widget');
    const [x, y] = widget.rect;
    return { target: ref(widget.appearances.N.reference), number: widget.page,
      points: [[x + 73, y + 17, [46, 110, 184], purpleRgb]] };
  });
});

test('Both instances of the nested Form adopt the new fill without repainting the outer Form', () =>
  checkFill('shared-form', formFixture, () => ({
    target: ref('8:0'), number: 1,
    points: formProbes.source.filter(([, , rgb]) => rgb[0] !== 255)
      .map(([x, y, rgb]) => [x, y, rgb, y === 177 ? purpleRgb : rgb]),
  })));

test('Workbench rendering and image resource URLs share the same revision', async t => {
  const { create } = await installed('growth.document.pdf/dist/format.js');
  const file = 'pdf-29-shared-image-and-soft-mask.pdf', bytes = sample(file), id = 'pdf-render-image-source';
  const driver = create({ context: async () => canvas }, files, processes);
  await driver.open({ id, name: file, path: join(out, file), bytes, history: [], cursor: 0, cleanCursor: 0 });
  t.after(() => driver.close(id));
  async function inspect(stage) {
    const view = await driver.project(id, { page: 1, view: 'workbench' });
    const key = view.pages[0].images[0].imageUrl.replace(/^echo-resource:/u, '');
    const asset = await driver.asset(id, key);
    const { bytes } = await driver.render(id, 1, AbortSignal.timeout(8_000));
    files.writeFileSync(join(out, 'image-workbench-' + stage + '.png'), bytes);
    return { view, key, asset, hash: sha(bytes) };
  }
  const before = await inspect('initial');
  assert.deepEqual(before.view.astRevision, { documentId: id, revision: 0 });
  assert.ok(before.asset.bytes.length > 0);
  driver.apply(id, { operation: 'appendText', pageNumber: 1, x: 24, y: 26, fontSize: 12, text: 'UNSAVED AST REVISION' });
  const after = await inspect('unsaved');
  assert.ok(after.view.astRevision.revision > before.view.astRevision.revision);
  assert.notEqual(after.key, before.key);
  await assert.rejects(() => driver.asset(id, before.key), /已过期/u);
  assert.deepEqual(after.asset.bytes, before.asset.bytes);
  assert.match(after.view.pages[0].textItems.map(run => run.text).join(' '), /UNSAVED AST REVISION/u);
  assert.notEqual(after.hash, before.hash);
  assert.deepEqual(files.readFileSync(join(fixtures, file)), bytes);
});
