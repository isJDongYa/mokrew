import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';
import { formFixture, formProbes } from './pdf-form-objects-fixture.mjs';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-ast-render');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = (pkg, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', path)));
const pdf = path => load('growth.document.pdf', 'engine/pdfRuntime/' + path);
const { parsePdfDocumentAst, applyPdfDocumentAstMutation, readPdfAstContentStream, replacePdfContentStreamAstNodes,
  compilePdfDocumentAst } = await pdf('document/pdfDocumentAst.js');
const { inspectPdfAnnotationAppearances } = await pdf('document/pdfAnnotationAppearanceRegistry.js');
const { createPdfPreviewDocumentSourceFromAst } = await pdf('pdfEngine.js');
const { renderPdfPageToCanvas } = await load('document', 'canvas/pdfCanvasDevice.js');

const reference = (objectNumber, generationNumber = 0) => ({ kind:'ref', objectNumber, generationNumber });
const revisedColor = [0.56, 0.13, 0.68];
const revisedRgb = revisedColor.map(channel => Math.round(channel * 255));
const browserRuntime = { window:{ Image, DOMMatrix, DOMException }, document:{ createElement:() => createCanvas(1, 1) } };

async function render(source, pageNumber, name, revision) {
  const preview = await source.createPreviewSnapshot(undefined, { pageOffset:pageNumber - 1, pageLimit:1 });
  assert.deepEqual(preview.astRevision, revision);
  assert.ok(preview.pages[0].astSelection?.nodeId);
  const canvas = createCanvas(1, 1);
  await renderPdfPageToCanvas({ canvas, page:preview.pages[0], renderResources:preview.renderResources, scale:1, browserRuntime });
  writeFileSync(join(output, name + '.png'), canvas.toBuffer('image/png'));
  return canvas;
}

function checkPixel(canvas, { x, y, color }, stage) {
  const pixel = [...canvas.getContext('2d').getImageData(x, canvas.height - y, 1, 1).data];
  assert.ok(pixel[3] === 255 && color.every((channel, index) => Math.abs(pixel[index] - channel) <= 7),
    JSON.stringify({ stage, x, y, expected:color, actual:pixel }));
}

function replaceFill(ast, ref) {
  const before = readPdfAstContentStream(ast, ref);
  const index = before.nodes.findLastIndex(node => node.operator === 'rg');
  assert.ok(index >= 0);
  const nodes = before.nodes.map((node, position) => position === index ? { ...node, operands:revisedColor } : node);
  const next = replacePdfContentStreamAstNodes(before, nodes);
  const after = applyPdfDocumentAstMutation(ast, { contentStreams:[{ ref, ast:next }] });
  const decoded = readPdfAstContentStream(after, ref);
  assert.deepEqual(decoded.nodes[index].operands, revisedColor);
  assert.equal(decoded.nodes[index].nodeId, before.nodes[index].nodeId);
  assert.strictEqual(after.model.resolve(ref), ast.model.resolve(ref), 'The new rendering must use committed operations over the original stream bytes');
  return after;
}

async function verify(spec) {
  mkdirSync(output,{ recursive:true });
  const file = join(fixtures, spec.fixture);
  const bytes = readFileSync(file);
  const original = parsePdfDocumentAst(bytes);
  const { ref, page, probes } = spec.locate(original);
  const originalSource = createPdfPreviewDocumentSourceFromAst(file, original);
  const identity = ast => ({ documentId:ast.documentId, revision:ast.revision });
  const before = await render(originalSource, page, spec.stem + '-initial', identity(original));
  for (const { x, y, initial } of probes) checkPixel(before, { x, y, color:initial }, 'initial');
  const edited = replaceFill(original, ref);
  assert.equal(edited.documentId, original.documentId);
  assert.notEqual(edited.revision, original.revision);
  const updated = createPdfPreviewDocumentSourceFromAst(file, edited);
  const unsaved = await render(updated, page, spec.stem + '-unsaved', identity(edited));
  const oldSnapshot = await render(originalSource, page, spec.stem + '-retained-snapshot', identity(original));
  for (const { x, y, initial, final } of probes) {
    checkPixel(unsaved, { x, y, color:final }, 'unsaved');
    checkPixel(oldSnapshot, { x, y, color:initial }, 'retained snapshot');
  }
  assert.deepEqual(readFileSync(file), bytes);
  const written = join(output, spec.stem + '-reopened.pdf');
  writeFileSync(written, compilePdfDocumentAst(edited));
  const reopened = parsePdfDocumentAst(readFileSync(written));
  const reopenedSource = createPdfPreviewDocumentSourceFromAst(written, reopened);
  const actual = await render(reopenedSource, page, spec.stem + '-native-reopen', identity(reopened));
  const referencePath = join(output, spec.stem + '-poppler-reopen');
  execFileSync('pdftoppm', ['-r', '72', '-png', '-f', String(page), '-l', String(page), '-singlefile', written, referencePath]);
  const image = await loadImage(referencePath + '.png');
  assert.deepEqual([image.width, image.height], [actual.width, actual.height]);
  const independent = createCanvas(image.width, image.height);
  independent.getContext('2d').drawImage(image, 0, 0);
  for (const { x, y, final } of probes) {
    checkPixel(actual, { x, y, color:final }, 'native reopen');
    checkPixel(independent, { x, y, color:final }, 'Poppler reopen');
  }
}

test('Unserialized changes to a widget appearance produce the new pixels and survive native and Poppler reopen', () => verify({
  fixture:'pdf-74-standard-annotation-appearance-atlas.pdf',
  stem:'widget-appearance',
  locate(ast) {
    const widget = inspectPdfAnnotationAppearances(ast.model).entries.find(row => row.name === 'Widget');
    const [num, gen] = widget.appearances.N.reference.split(':').map(Number);
    const [left, bottom] = widget.rect;
    return {
      ref:reference(num, gen),
      page:widget.page,
      probes:[{ x:left + 73, y:bottom + 17, initial:[46,110,184], final:revisedRgb }],
    };
  },
}));

test('Both occurrences of a nested shared Form resource paint its committed AST before serialization', () => verify({
  fixture:formFixture,
  stem:'shared-form',
  locate() {
    return {
      ref:reference(8),
      page:1,
      probes:formProbes.source.filter(([, , color]) => color[0] !== 255).map(([x, y, initial]) => ({
        x, y, initial, final:y === 177 ? revisedRgb : initial,
      })),
    };
  },
}));

test('The workbench renders and resolves image resources from a single PDF AST revision', async () => {
  const { create } = await load('growth.document.pdf', 'format.js');
  const source = join(fixtures, 'pdf-29-shared-image-and-soft-mask.pdf');
  const bytes = readFileSync(source);
  const driver = create({ context:async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, { spawn });
  const id = 'pdf-render-image-source';
  await driver.open({ id, name:source, bytes, history:[], cursor:0, cleanCursor:0 });
  const assetName = projection => projection.pages[0].images[0].imageUrl.replace(/^echo-resource:/u, '');
  const before = await driver.project(id, { page:1, view:'workbench' });
  const firstAsset = await driver.asset(id, assetName(before));
  const beforeRaster = await driver.render(id, 1, AbortSignal.timeout(8_000));
  assert.deepEqual(before.astRevision, { documentId:id, revision:0 });
  assert.ok(firstAsset.bytes.length > 0);
  driver.apply(id, { kind:'pdf.appendText', pageNumber:1, x:24, y:26, fontSize:12, text:'UNSAVED AST REVISION' });
  const after = await driver.project(id, { page:1, view:'workbench' });
  assert.ok(after.astRevision.revision > before.astRevision.revision);
  assert.notEqual(assetName(after), assetName(before));
  await assert.rejects(() => driver.asset(id, assetName(before)), /已过期/u);
  assert.deepEqual((await driver.asset(id, assetName(after))).bytes, firstAsset.bytes);
  assert.match(after.pages[0].textItems.map(run => run.text).join(' '), /UNSAVED AST REVISION/u);
  const latestRaster = await driver.render(id, 1, AbortSignal.timeout(8_000));
  assert.notDeepEqual(latestRaster.bytes, beforeRaster.bytes);
  writeFileSync(join(output, 'image-workbench-initial.png'), beforeRaster.bytes);
  writeFileSync(join(output, 'image-workbench-unsaved.png'), latestRaster.bytes);
  assert.deepEqual(readFileSync(source), bytes);
  driver.close(id);
});
