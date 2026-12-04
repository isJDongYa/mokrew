import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { buildVectorAppearanceFixture, buildVectorFixture, height, originalProbes, shapeSpecs, vectorAppearanceFixture,
  vectorAppearanceProbes, vectorAppearanceSpecs, vectorFixture, vectorProbes, width } from './pdf-vector-objects-fixture.mjs';
import { buildFormFixture, formFixture, formProbes, repeated, reusable } from './pdf-form-objects-fixture.mjs';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-vector-objects');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const imported = (pkg, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', path)));
const runtime = filename => imported('growth.document.pdf', 'engine/pdfRuntime/' + filename);
const { createPdfPreviewDocumentSource } = await runtime('pdfEngine.js');
const { parsePdfDocumentModel } = await runtime('document/pdfDocumentModel.js');
const { parsePdfContentStreamAst } = await runtime('content/pdfContentStream.js');
const { createPdf2DocumentSession } = await runtime('editing/pdfDocumentSession.js');
const { renderPdfPageToCanvas } = await imported('document', 'canvas/pdfCanvasDevice.js');
const ref = objectNumber => ({ kind:'ref', objectNumber, generationNumber:0 });

async function provePaint(file, bytes, phase, probes, sample = 80) {
  const view = await createPdfPreviewDocumentSource(file, bytes).createPreviewSnapshot(undefined, { textHitGeometry:true });
  const canvas = createCanvas(width, height);
  await renderPdfPageToCanvas({ canvas, page:view.pages[0], renderResources:view.renderResources, scale:1,
    browserRuntime:{ document:{ createElement:() => createCanvas(1, 1) } } });
  const background = canvas.getContext('2d');
  background.save();
  background.globalCompositeOperation = 'destination-over';
  background.fillStyle = 'white';
  background.fillRect(0, 0, width, height);
  background.restore();
  writeFileSync(join(output, `pdf-${sample}-${phase}-echo.png`), canvas.toBuffer('image/png'));
  const independent = join(output, `pdf-${sample}-${phase}-poppler`);
  execFileSync('pdftoppm', ['-png', '-r', '72', '-singlefile', file, independent]);
  const reference = createCanvas(width, height);
  reference.getContext('2d').drawImage(await loadImage(independent + '.png'), 0, 0);
  for (const [x, y, color] of probes) for (const checked of [canvas, reference]) {
    const pixel = [...checked.getContext('2d').getImageData(x, height - y, 1, 1).data];
    assert.ok(pixel[3] === 255 && color.every((component, index) => Math.abs(pixel[index] - component) < 7),
      JSON.stringify({ phase, x, y, color, pixel, renderer:checked === canvas ? 'echo' : 'poppler' }));
  }
  return view.pages[0];
}

test('Native vector insertion paints four geometries, resets inherited state and keeps selectable AST on reopen', async () => {
  mkdirSync(output, { recursive:true });
  const file = join(fixtures, vectorFixture);
  const original = readFileSync(file);
  assert.deepEqual(original, buildVectorFixture());
  await provePaint(file, original, 'original', originalProbes);
  const before = parsePdfDocumentModel(original);
  const session = createPdf2DocumentSession(file, original);
  const add = shape => ({ kind:'pdf.addVectorShape', pageNumber:1, ...shape });
  assert.throws(() => session.apply(add({ ...shapeSpecs[0], width:0 })), /finite positive region/);
  assert.throws(() => session.apply(add({ ...shapeSpecs[0], shape:'line' })), /needs a stroke/);
  assert.throws(() => session.apply(add({ ...shapeSpecs[0], fillColor:[0, , 1] })), /RGB/);
  assert.equal(session.apply({ kind:'document.batch', commands:shapeSpecs.slice(0, 2).map(add) }).changed, true);
  const intermediate = session.serialize();
  const continuation = createPdf2DocumentSession(file, intermediate);
  for (const shape of shapeSpecs.slice(2)) assert.equal(continuation.apply(add(shape)).changed, true);
  const saved = continuation.serialize();
  assert.deepEqual(saved.subarray(0, intermediate.length), intermediate);
  assert.deepEqual(saved.subarray(0, original.length), original);
  const reopened = join(output, 'pdf-80-native-vectors-reopened.pdf');
  writeFileSync(reopened, saved);
  const page = await provePaint(reopened, saved, 'reopened', [...originalProbes.slice(0, 2), ...vectorProbes]);
  const model = parsePdfDocumentModel(saved);
  const streams = model.getPages()[0].dict.entries.Contents.map(value => model.resolve(value));
  assert.deepEqual(streams.map(stream => stream.dict.entries.EchoInkVectorBoundary?.value).filter(Boolean), ['Start', 'End']);
  for (const number of [4, 5]) assert.deepEqual(model.resolve(ref(number)), before.resolve(ref(number)));
  assert.equal(page.pathHits.length, 4);
  assert.deepEqual(page.pathHits.map(({ source }) => {
    const stream = model.resolve(ref(source.streamObjectNumber));
    const ast = parsePdfContentStreamAst(stream.data);
    assert.equal(ast.nodes[0].operator, 'q');
    assert.equal(ast.nodes[source.startOperatorIndex].operator, 'm');
    assert.equal(ast.nodes.at(-1).operator, 'Q');
    return [stream.dict.entries.EchoInkVectorShape.value, ast.nodes[source.operatorIndex].operator];
  }), [['rectangle', 'B'], ['ellipse', 'f'], ['triangle', 'f'], ['line', 'S']]);
});

test('Native path outlines preserve fill holes and independent vectors move through the original paint order', async () => {
  mkdirSync(output, { recursive:true });
  const file = join(fixtures, vectorAppearanceFixture);
  const original = readFileSync(file);
  const colors = vectorAppearanceProbes;
  assert.deepEqual(original, buildVectorAppearanceFixture());
  const before = await provePaint(file, original, 'original', colors.original, 83);
  assert.equal(before.pathHits.length, 1);
  const target = before.pathHits[0].source;
  const session = createPdf2DocumentSession(file, original);
  const outline = { kind:'pdf.setVectorOutline', pageNumber:1, target, strokeColor:[1, 0, 1], strokeWidth:6 };
  assert.throws(() => session.apply({ ...outline, target:{ ...target, start:target.start+1 } }), /stale/);
  assert.throws(() => session.apply({ kind:'pdf.orderVectorShape', pageNumber:1, target, order:'front' }), /independent shape/);
  const materialize = async (current, phase, probes) => {
    const bytes = current.serialize();
    assert.deepEqual(bytes.subarray(0, original.length), original);
    const path = join(output, `pdf-83-${phase}.pdf`);
    writeFileSync(path, bytes);
    return { bytes, page:await provePaint(path, bytes, phase, probes, 83), model:parsePdfDocumentModel(bytes) };
  };
  assert.equal(session.apply(outline).changed, true);
  const outlined = await materialize(session, 'outline', colors.outline);
  const ast = parsePdfContentStreamAst(outlined.model.resolve(ref(4)).data);
  assert.deepEqual(ast.nodes.filter(node => ['h', 'B*'].includes(node.operator)).map(node => node.operator), ['h', 'h', 'B*']);
  const repeat = createPdf2DocumentSession(file, outlined.bytes);
  assert.equal(repeat.apply({ ...outline, target:outlined.page.pathHits[0].source }).changed, true);
  const repeated = await materialize(repeat, 'outline-repeat', colors.outline);
  assert.equal(parsePdfContentStreamAst(repeated.model.resolve(ref(4)).data).nodes.filter(node => node.operator === 'q').length, 1);
  for (const shape of vectorAppearanceSpecs) assert.equal(repeat.apply({ kind:'pdf.addVectorShape', pageNumber:1, ...shape }).changed, true);
  const added = await materialize(repeat, 'inserted', [...colors.outline, ...colors.inserted]);
  const layer = added.page.pathHits.find(item => item.source.vectorLayer).source;
  const editOrder = (order, bytes, source) => {
    const current = createPdf2DocumentSession(file, bytes);
    assert.equal(current.apply({ kind:'pdf.orderVectorShape', pageNumber:1, target:source, order }).changed, true);
    return current;
  };
  const back = await materialize(editOrder('back', added.bytes, layer), 'back-reopened', [...colors.outline, ...colors.behind]);
  assert.equal(back.model.getPages()[0].dict.entries.Contents[0].objectNumber, layer.streamObjectNumber);
  const moved = back.page.pathHits.find(item => item.source.streamObjectNumber === layer.streamObjectNumber);
  const front = await materialize(editOrder('front', back.bytes, moved.source), 'front-reopened', [...colors.outline, ...colors.front]);
  assert.equal(front.model.getPages()[0].dict.entries.Contents.at(-1).objectNumber, layer.streamObjectNumber);
  for (const number of [4, 5, layer.streamObjectNumber]) assert.deepEqual(front.model.resolve(ref(number)), added.model.resolve(ref(number)));
  const remove = createPdf2DocumentSession(file, front.bytes);
  const originalPath = front.page.pathHits.find(item => item.source.streamObjectNumber === 4).source;
  assert.equal(remove.apply({kind:'pdf.deleteVectorPath', pageNumber:1, target:originalPath}).changed, true);
  const deleted = await materialize(remove, 'path-deleted-reopened', [[40,89,[255,255,255]], ...colors.front]);
  assert.equal(deleted.page.pathHits.some(item => item.source.streamObjectNumber === 4), false);
  assert.deepEqual(deleted.model.resolve(ref(5)), front.model.resolve(ref(5)));
});

test('Shared Form XObjects use one native resource and detach only the selected repeated stream occurrence', async () => {
  mkdirSync(output, { recursive:true });
  const file = join(fixtures, formFixture);
  const original = readFileSync(file);
  assert.deepEqual(original, buildFormFixture());
  const before = await provePaint(file, original, 'form-original', formProbes.source, 84);
  assert.deepEqual(before.formHits.map(({source}) => [source.streamObjectNumber, source.streamIndex, source.formObjectNumber]),
    [[4, 0, 6], [4, 2, 6]]);
  const baseline = parsePdfDocumentModel(original);
  const target = before.formHits[0].source;
  const session = createPdf2DocumentSession(file, original);
  const detach = {kind:'pdf.detachFormInstance', pageNumber:1, target};
  assert.throws(() => session.apply({ ...detach, target:{ ...target, streamIndex:1 } }), /page occurrence/);
  assert.throws(() => session.apply({ ...detach, kind:'pdf.setFormInstanceFill', fillColor:[0,.6,.25] }), /own resource/);
  const save = async (current, phase, pixels) => {
    const reopened = join(output, `pdf-84-${phase}-reopened.pdf`);
    const bytes = current.serialize();
    assert.deepEqual(bytes.subarray(0, original.length), original);
    writeFileSync(reopened, bytes);
    return { bytes, model:parsePdfDocumentModel(bytes), page:await provePaint(reopened, bytes, phase, pixels, 84) };
  };
  assert.equal(session.apply(detach).changed, true);
  const detached = await save(session, 'private-resources', formProbes.source);
  const [owned, sibling] = detached.page.formHits.map(({source}) => source);
  assert.equal(owned.privateResources, true);
  assert.equal(owned.editableFill, true);
  assert.equal(sibling.formObjectNumber, 6);
  assert.equal(sibling.streamObjectNumber, 4);
  assert.notEqual(owned.streamObjectNumber, 4);
  const privateForm = detached.model.resolve(ref(owned.formObjectNumber));
  const resources = detached.model.resolve(privateForm.dict.entries.Resources).entries;
  const nestedRef = detached.model.resolve(resources.XObject).entries.Badge;
  const accentRef = detached.model.resolve(resources.ExtGState).entries.Accent;
  assert.notEqual(nestedRef.objectNumber, 8);
  assert.notEqual(accentRef.objectNumber, 9);
  assert.notEqual(detached.model.resolve(nestedRef).dict.entries.Resources.objectNumber, 10);
  for (const object of [4, 5, 6, 7, 8, 9, 10]) assert.deepEqual(detached.model.resolve(ref(object)), baseline.resolve(ref(object)));
  const edited = createPdf2DocumentSession(file, detached.bytes);
  assert.equal(edited.apply({kind:'pdf.setFormInstanceFill', pageNumber:1, target:owned, fillColor:[0,.6,.25]}).changed, true);
  const colored = await save(edited, 'private-fill', formProbes.private);
  assert.equal(colored.model.resolve(ref(6)).data.toString('ascii'), baseline.resolve(ref(6)).data.toString('ascii'));
  assert.equal(edited.apply({kind:'pdf.addReusableForm', pageNumber:1, ...reusable}).changed, true);
  const created = await save(edited, 'created', [...formProbes.private, formProbes.authored[0]]);
  const inserted = created.page.formHits.find(({source}) => source.reusableShape === 'triangle').source;
  const place = createPdf2DocumentSession(file, created.bytes);
  assert.equal(place.apply({kind:'pdf.placeReusableForm', pageNumber:1, target:inserted, ...repeated}).changed, true);
  const final = await save(place, 'shared-repeated', [...formProbes.private, ...formProbes.authored]);
  assert.deepEqual(final.page.formHits.filter(({source}) => source.reusableShape).map(({source}) => source.formObjectNumber),
    [inserted.formObjectNumber, inserted.formObjectNumber]);
  const shape = final.model.resolve(ref(inserted.formObjectNumber));
  assert.equal(shape.dict.entries.Subtype.value, 'Form');
  assert.equal(shape.dict.entries.Resources.kind, 'dict');
  assert.equal(parsePdfContentStreamAst(shape.data).nodes.filter(node => node.operator === 'l').length, 2);
  const remove = createPdf2DocumentSession(file, final.bytes);
  const selected = final.page.formHits.at(-1).source;
  assert.equal(remove.apply({kind:'pdf.deleteFormInstance', pageNumber:1, target:selected}).changed, true);
  const deleted = await save(remove, 'one-placement-deleted', [...formProbes.private, formProbes.authored[0], [195,58,[255,255,255]]]);
  assert.equal(deleted.page.formHits.length, 3);
  assert.deepEqual(deleted.model.resolve(ref(inserted.formObjectNumber)), shape);
});
