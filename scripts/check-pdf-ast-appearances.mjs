import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import test from 'node:test';
import { createCanvas, DOMMatrix, Image, Path2D } from '@napi-rs/canvas';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-ast-appearances');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = (pkg, file) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', file)).href);
const runtime = file => load('growth.document.pdf', 'engine/pdfRuntime/' + file);
const { createPdf2DocumentSession } = await runtime('editing/pdfDocumentSession.js');
const { createPdfPreviewDocumentSourceFromAst, readPdfDocumentBuffer } = await runtime('pdfEngine.js');
const { readPdfAstContentStream } = await runtime('document/pdfDocumentAst.js');
const { extractPdfDocumentStructure } = await runtime('document/pdfDocumentStructure.js');
const { inspectPdfResourceCleanup, createPdfResourceCleanupCopy } = await runtime('editing/pdfResourceCleanup.js');
const { renderPdfPageToCanvas } = await load('document', 'canvas/pdfCanvasDevice.js');
const { replacePdfImageUrls } = await load('document', 'canvas/images.js');

const browserRuntime = { window: { Image, DOMMatrix, DOMException, Path2D }, document: { createElement: () => createCanvas(1, 1) } };
const environmentBonds = { requireById: id => ({
  'mokrew.trait.environment.filesystem': { existsSync, readFileSync },
  'mokrew.trait.environment.module': { createRequire },
}[id]) };
globalThis.Path2D ??= Path2D;

function open(number) {
  const name = readdirSync(fixtures).find(file => file.startsWith('pdf-' + number + '-') && file.endsWith('.pdf'));
  assert.ok(name, 'missing PDF-' + number + ' witness');
  const file = join(fixtures, name);
  const bytes = readFileSync(file);
  return { file, name, bytes, editor: createPdf2DocumentSession(file, bytes) };
}

function ref(id) {
  const [objectNumber, generationNumber] = id.split(':').map(Number);
  return { kind: 'ref', objectNumber, generationNumber };
}

async function raster(editor, page = 1) {
  const reader = createPdfPreviewDocumentSourceFromAst('appearance.pdf', editor.ast(), { environmentBonds });
  const snapshot = await reader.createPreviewSnapshot((_file, id) => 'echo-resource:' + id, { pageOffset: page - 1, pageLimit: 1 });
  const prepared = await replacePdfImageUrls(snapshot.pages[0], async id => {
    const { buffer, mimeType } = await reader.readImageResourceBuffer(id);
    return 'data:' + mimeType + ';base64,' + buffer.toString('base64');
  });
  const canvas = createCanvas(1, 1);
  await renderPdfPageToCanvas({ canvas, page: prepared, renderResources: prepared.renderResources ?? snapshot.renderResources, scale: 1, browserRuntime });
  return canvas.toBuffer('image/png');
}

async function proveRender(witness, slug, original, page = 1) {
  const beforeSave = await raster(witness.editor, page);
  assert.notDeepEqual(beforeSave, original, 'the current AST paints the new appearance before save');
  const bytes = witness.editor.serialize();
  const reopened = createPdf2DocumentSession(witness.name, bytes);
  const reopenedImage = await raster(reopened, page);
  assert.deepEqual(reopenedImage, beforeSave, 'native save/reopen produces the same actual pixels');
  assert.deepEqual(readFileSync(witness.file), witness.bytes);
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, slug + '-source.png'), original);
  writeFileSync(join(output, slug + '-before-save.png'), beforeSave);
  writeFileSync(join(output, slug + '-reopened.png'), reopenedImage);
  writeFileSync(join(output, slug + '-reopened.pdf'), bytes);
  return reopened;
}

test('PDF-E517 updates the field, widget, and its typed appearance before rendering and compiling', async () => {
  const witness = open('14');
  const { editor } = witness;
  const findField = () => extractPdfDocumentStructure(editor.ast().model).formFields.find(item => item.name === 'inspection.memo');
  const page = findField().widgets[0].pageNumber;
  assert.ok(page >= 1);
  const original = await raster(editor, page);
  const action = editor.apply({ kind: 'pdf.setFormFieldValue', fieldName: 'inspection.memo', value: 'Bay 5\nOK' });
  const field = findField();
  const appearance = field.widgets[0].appearance.normal[0].ref;
  const content = readPdfAstContentStream(editor.ast(), ref(appearance));
  assert.equal(field.value, 'Bay 5\nOK');
  assert.ok(action.changedNodeIds.includes('pdf:object:' + field.ref));
  assert.ok(action.changedNodeIds.includes('pdf:object:' + field.widgets[0].ref));
  assert.ok(editor.ast().contentStreams.has(appearance.replace(':', ' ')));
  assert.deepEqual(content.nodes.filter(node => node.operator === 'Tj').map(node => node.operands[0]), ['Bay 5', 'OK']);
  assert.ok(content.nodes.every(node => action.changedNodeIds.includes(node.nodeId)));
  assert.equal(editor.ast().model.resolve(ref(appearance)).data.length, 0);
  const reopened = await proveRender(witness, 'field-widget-appearance', original, page);
  assert.ok(reopened.ast().model.resolve(ref(appearance)).data.length > 0);
});

test('PDF-E155 paints the new authored annotation from the same typed geometry operators before and after save', async () => {
  const witness = open('18');
  const { editor } = witness;
  const before = editor.ast();
  const outline = extractPdfDocumentStructure(before.model).pageAnnotations.get(1).find(item => item.contents === 'Handoff outline');
  const original = await raster(editor);
  const update = editor.apply({ kind: 'pdf.updateShapeAnnotation', pageNumber: 1, annotationId: outline.id, color: [.1, .4, .7] });
  const after = editor.ast();
  const annotation = extractPdfDocumentStructure(after.model).pageAnnotations.get(1).find(item => item.id === outline.id);
  const appearance = annotation.appearance.normal[0].ref;
  const content = readPdfAstContentStream(after, ref(appearance));
  const stroke = content.nodes.find(node => node.operator === 'RG');
  assert.deepEqual(stroke.operands, [.1, .4, .7]);
  assert.ok(update.changedNodeIds.includes(stroke.nodeId));
  assert.ok(after.contentStreams.has(appearance.replace(':', ' ')));
  const imported = ref(outline.appearance.normal[0].ref);
  assert.deepEqual(after.model.resolve(imported).data, before.model.resolve(imported).data);
  const reopened = await proveRender(witness, 'native-annotation-appearance', original);
  assert.deepEqual(readPdfAstContentStream(reopened.ast(), ref(appearance)).nodes.find(node => node.operator === 'RG').operands, stroke.operands);
});

test('PDF-E165 preserves drawing operations inside an XFDF highlight with a loose annotation rectangle', async () => {
  const witness = open('19');
  const { editor } = witness;
  const before = await raster(editor);
  const xfdf = readFileSync(join(fixtures, 'pdf-19-review-exchange.xfdf'));
  const result = editor.apply({ kind: 'pdf.importAnnotations', dataBase64: xfdf.toString('base64') });
  const item = extractPdfDocumentStructure(editor.ast().model).pageAnnotations.get(1).find(annotation => annotation.name === 'nd-highlight');
  const appearance = ref(item.appearance.normal[0].ref);
  const content = readPdfAstContentStream(editor.ast(), appearance);
  assert.deepEqual(content.nodes.slice(0, 2).map(({ operator, operands }) => [operator, operands]),
    [['q', []], ['cm', [1, 0, 0, 1, 3, 1]]]);
  const fill = content.nodes.find(node => node.operator === 'f');
  assert.ok(fill && result.changedNodeIds.includes(fill.nodeId));
  assert.equal(editor.ast().model.resolve(appearance).data.length, 0);
  const reopened = await proveRender(witness, 'xfdf-highlight-appearance', before);
  assert.ok(readPdfAstContentStream(reopened.ast(), appearance).nodes.some(node => node.operator === 'f'));
});

test('PDF-E234 paints the new unsigned signature appearance from typed operations before and after saving', async () => {
  const witness = open('30');
  const { editor } = witness;
  const getField = () => extractPdfDocumentStructure(editor.ast().model).formFields[0];
  const widget = getField().widgets[0];
  const before = await raster(editor, widget.pageNumber);
  const image = readFileSync(join(fixtures, 'signature-30-blue-review.png'));
  const result = editor.apply({ kind: 'pdf.setSignatureAppearance', fieldId: getField().id, widgetId: widget.id,
    mimeType: 'image/png', dataBase64: image.toString('base64') });
  const field = getField();
  assert.equal(field.value, undefined);
  const appearance = ref(field.widgets[0].appearance.normal[0].ref);
  const ast = editor.ast();
  const content = readPdfAstContentStream(ast, appearance);
  assert.deepEqual(content.nodes.map(node => node.operator), ['q', 'cm', 'Do', 'Q']);
  assert.equal(content.nodes[2].operands[0].value, 'MokrewSignature');
  assert.ok(content.nodes.every(node => result.changedNodeIds.includes(node.nodeId)));
  assert.equal(ast.model.resolve(appearance).data.length, 0);
  const reopened = await proveRender(witness, 'unsigned-signature-appearance', before, widget.pageNumber);
  assert.ok(reopened.ast().model.resolve(appearance).data.length > 0);
});

test('PDF-E218 cleanup counts current AST font usage through both the AST and legacy live model entry points', async () => {
  const witness = open('72');
  const text = 'UNSAVED RESOURCE TEST';
  witness.editor.apply({ kind: 'pdf.appendText', pageNumber: 1, x: 25, y: 45, text });
  const ast = witness.editor.ast();
  for (const source of [ast, ast.model]) {
    const plan = inspectPdfResourceCleanup(source);
    assert.ok(plan.removals.some(item => item.name === 'DeadFont'));
    assert.equal(plan.removals.some(item => /^MokrewHelvetica/u.test(item.name)), false);
    const { base64 } = createPdfResourceCleanupCopy(source);
    const cleaned = Buffer.from(base64, 'base64');
    const reopened = await readPdfDocumentBuffer(basename(witness.file), cleaned, { pageLimit: 1 });
    assert.ok(reopened.pages[0].textItems.some(item => item.text === text));
  }
  assert.equal(witness.editor.ast(), ast);
  assert.equal(witness.editor.state().dirty, true);
});
