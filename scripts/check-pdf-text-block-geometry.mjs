import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, Path2D } from '@napi-rs/canvas';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-text-block-geometry');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const pdfPath = resolve(process.env.MOKREW_PDF_NATIVE_PACKAGE ?? join(tree, 'node_modules/@mokrew/growth.document.pdf'));
const readModule = path => import(pathToFileURL(join(pdfPath, 'dist/engine/pdfRuntime', path)));
const { createPdf2DocumentSession } = await readModule('editing/pdfDocumentSession.js');
const { createPdfPreviewDocumentSourceFromAst } = await readModule('pdfEngine.js');
const { readPdfAgentAst } = await readModule('document/pdfAgentAst.js');
const { renderPdfPageToCanvas } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/document/dist/canvas/pdfCanvasDevice.js')));
const browserRuntime = { window: { DOMMatrix, DOMException, Image, Path2D }, document: { createElement: () => createCanvas(1, 1) } };
const environmentBonds = { requireById: id => ({
  'mokrew.trait.environment.filesystem': { existsSync, readFileSync },
  'mokrew.trait.environment.module': { createRequire },
}[id]) };
globalThis.Path2D ??= Path2D;
mkdirSync(output, { recursive: true });

const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const almost = (left, right) => assert.ok(Math.abs(left - right) < .0001, `Expected ${left} ≈ ${right}`);
const open = name => {
  const file = join(fixtures, name);
  return createPdf2DocumentSession(file, readFileSync(file), { environmentBonds });
};
const operation = (editor, block) => readPdfAgentAst(editor.ast(), { scope: 'node', nodeId: block.target.nodeId }).node;
const edit = (editor, block, change) => editor.apply({ operation: 'setTextBlockGeometry', pageNumber: 1, target: block.target, ...change });
const find = (page, prefix) => {
  const block = page.textBlocks.find(candidate => candidate.text.startsWith(prefix));
  assert.ok(block, prefix);
  return block;
};
const project = async editor => {
  const source = createPdfPreviewDocumentSourceFromAst('text-geometry-test.pdf', editor.ast(), { environmentBonds });
  return {source, view:await source.createPreviewSnapshot(String, { textHitGeometry: true, pageLimit: 1 })};
};
async function paint({ view, source }, name) {
  const page = view.pages[0];
  for (const image of page.images) {
    const asset = await source.readImageResourceBuffer(image.resourceId);
    image.imageUrl = 'data:' + asset.mimeType + ';base64,' + asset.buffer.toString('base64');
  }
  const canvas = createCanvas(1, 1);
  await renderPdfPageToCanvas({ canvas, page, renderResources: view.renderResources, scale: 1, browserRuntime });
  const bytes = canvas.toBuffer('image/png');
  writeFileSync(join(output, name + '.png'), bytes);
  return bytes;
}
function reopen(editor, name) {
  const file = join(output, name + '.pdf');
  writeFileSync(file, editor.serialize());
  return createPdf2DocumentSession(file, readFileSync(file), { environmentBonds });
}

test('a real PDF text block moves and reflows in one undoable AST mutation', async () => {
  const editor = open('pdf-01-operations-report.pdf');
  const base = await project(editor);
  const before = base.view.pages[0];
  const target = find(before, 'Record NB-001');
  const unaffected = find(before, 'Operations report');
  assert.equal(target.canMove, true);
  assert.equal(target.canResize, true);
  const { documentId, nodeId, revision, ...legacyPosition } = target.target;
  assert.throws(() => editor.apply({ operation: 'setTextBlockGeometry', pageNumber: 1, target: legacyPosition, dx: 1 }),
    /current PDF AST/u);
  const original = await paint(base, 'before');
  const width = (target.bounds[2] - target.bounds[0]) * .58;
  const moved = edit(editor, target, { dx: 45, dy: -87, width });
  assert.equal(moved.changed, true);
  assert.ok(moved.changedNodeIds.includes(target.target.nodeId));
  assert.equal(editor.cursor, 1);
  assert.throws(() => edit(editor, target, { dx: 1 }), /stale/u);
  const current = await project(editor);
  const after = current.view.pages[0];
  const shifted = find(after, 'Record NB-001');
  assert.equal(shifted.text, target.text);
  assert.equal(shifted.target.nodeId, target.target.nodeId);
  almost(shifted.bounds[0], target.bounds[0] + 45);
  almost(shifted.bounds[3], target.bounds[3] - 87);
  almost(shifted.bounds[2] - shifted.bounds[0], width);
  const runs = after.textItems.filter(item => item.textBlockId === shifted.id);
  assert.ok(runs.length >= 2);
  assert.equal(new Set(runs.map(run => run.fontName)).size, 1);
  assert.ok(runs[0].y > runs.at(-1).y);
  assert.deepEqual(find(after, 'Operations report').bounds, unaffected.bounds);
  assert.equal(find(after, 'Operations report').target.nodeId, unaffected.target.nodeId);
  const updatedPng = await paint(current, 'draft');
  assert.notEqual(hash(updatedPng), hash(original));
  assert.equal(editor.undo(), true);
  assert.deepEqual(find((await project(editor)).view.pages[0], 'Record NB-001').bounds, target.bounds);
  assert.equal(editor.redo(), true);
  const durable = reopen(editor, 'moved-reopened');
  const loaded = await project(durable);
  const loadedTarget = find(loaded.view.pages[0], 'Record NB-001');
  assert.equal(loadedTarget.text, target.text);
  loadedTarget.bounds.forEach((value, index) => almost(value, shifted.bounds[index]));
  assert.deepEqual(await paint(loaded, 'moved-reopened'), updatedPng);
  assert.equal(edit(durable, loadedTarget, { width }).changed, false);
  assert.equal(edit(durable, loadedTarget, { width: 400 }).changed, true);
  const widened = (await project(durable)).view.pages[0];
  assert.equal(widened.textItems.filter(item => item.textBlockId === find(widened, 'Record NB-001').id).length, 1);
  durable.close();
  editor.close();
});

test('moving a rotated source-page text block preserves the source quote operator and neighboring objects', async () => {
  const editor = open('pdf-27-rotated-text-and-native-ocr-redaction.pdf');
  const original = await project(editor);
  const before = original.view.pages[0];
  assert.equal(before.rotation, 90);
  const target = find(before, 'LEFT SPACED');
  const quote = operation(editor, target);
  assert.equal(quote.operator, '"');
  const unaffected = find(before, 'LEFT QUOTE');
  assert.equal(target.canMove, true);
  assert.equal(target.canResize, false);
  assert.throws(() => edit(editor, target, { width: 120 }), /重排/u);
  assert.equal(editor.cursor, 0);
  assert.equal(edit(editor, target, { dx: -24, dy: 36 }).changed, true);
  const moved = await project(editor);
  const changed = find(moved.view.pages[0], 'LEFT SPACED');
  assert.deepEqual(operation(editor, changed).operands, quote.operands);
  assert.equal(changed.target.nodeId, target.target.nodeId);
  assert.deepEqual(find(moved.view.pages[0], 'LEFT QUOTE').bounds, unaffected.bounds);
  for (const [index, coordinate] of changed.bounds.entries()) almost(coordinate, target.bounds[index] + (index % 2 ? 36 : -24));
  const result = await paint(moved, 'rotated-draft');
  assert.notEqual(hash(result), hash(await paint(original, 'rotated-before')));
  const durable = reopen(editor, 'rotated-reopened');
  assert.deepEqual(await paint(await project(durable), 'rotated-reopened'), result);
  durable.close();
  editor.close();
});

test('a block text edit keeps blank lines, absolute frame width, and source caret offsets through reflow and reopen', async () => {
  const editor = open('pdf-01-operations-report.pdf');
  let before = (await project(editor)).view.pages[0];
  const source = find(before, 'Record NB-001');
  assert.equal(source.canEditText, true);
  const savedWidth = source.bounds[2] - source.bounds[0];
  const newText = '\nAlpha one\n\nAlpha one\n';
  // The two new baselines at 599.6 and 570.8 pt would overlap two other
  // paragraphs. Check rejection first, then explicitly use the blank below.
  const unchanged=editor.ast();
  assert.throws(()=>edit(editor,source,{text:newText}),error=>error.code==='PDF_TEXT_COLLISION'
    && error.conflict.obstacle.kind==='相邻文字');
  assert.equal(editor.ast(),unchanged);
  assert.equal(edit(editor, source, { text: newText,dy:-102 }).changed, true);
  assert.equal(editor.cursor, 1);
  const draft = await project(editor);
  const selected = find(draft.view.pages[0], '\nAlpha one');
  assert.equal(selected.text, newText);
  assert.equal(selected.id, source.id);
  almost(selected.bounds[2] - selected.bounds[0], savedWidth);
  const runs = draft.view.pages[0].textItems.filter(item => item.textBlockId === source.id);
  assert.deepEqual(runs.map(run => [run.text, run.textBlockStart, run.textBlockEnd]),
    [['Alpha one', 1, 10], ['Alpha one', 12, 21]]);
  const original = await paint(draft, 'typed-block-draft');
  const reopened = reopen(editor, 'typed-block-reopened');
  const fresh = await project(reopened);
  const persisted = find(fresh.view.pages[0], '\nAlpha one');
  assert.deepEqual(await paint(fresh, 'typed-block-reopened'), original);
  assert.equal(persisted.text, newText);
  assert.equal(edit(reopened, persisted, { width: savedWidth * .7 }).changed, true);
  const shrunk = find((await project(reopened)).view.pages[0], '\nAlpha one');
  assert.equal(shrunk.text, newText);
  almost(shrunk.bounds[3], selected.bounds[3]);
  reopened.close();
  editor.close();
});

test('existing typography supports isolated relative text and retains the neighboring source block', async () => {
  const editor = open('pdf-01-operations-report.pdf');
  const original = await project(editor);
  const old = find(original.view.pages[0], 'Record NB-001');
  const neighboring = find(original.view.pages[0], 'Operations report');
  const color = [.75, .15, .35];
  const selected = editor.apply({ operation: 'setTextStyle', pageNumber: 1, target: old.target,
    start: 0, end: old.text.length, style: { color } });
  assert.equal(selected.changed, true);
  const current = await project(editor);
  const changed = find(current.view.pages[0], 'Record NB-001');
  assert.equal(changed.id, old.id);
  assert.deepEqual(changed.bounds, old.bounds);
  assert.deepEqual(find(current.view.pages[0], 'Operations report').bounds, neighboring.bounds);
  assert.ok(current.view.pages[0].renderOps.some(op => op.type === 'setFillColor'
    && color.every((channel, index) => op.color[index] === channel)));
  const styled = await paint(current, 'relative-style-draft');
  assert.notEqual(hash(styled), hash(await paint(original, 'relative-style-source')));
  const reopened = reopen(editor, 'relative-style-reopened');
  assert.deepEqual(await paint(await project(reopened), 'relative-style-reopened'), styled);
  reopened.close();
  editor.close();
});

test('TJ runs with multiple strings use one geometry block while disallowing unsafe single-run style changes', async () => {
  const editor = open('pdf-26-native-removal-and-revisions.pdf');
  const before = await project(editor);
  const block = find(before.view.pages[0], 'PUBLIC A ARRAY');
  assert.equal(operation(editor, block).operator, 'TJ');
  assert.ok(before.view.pages[0].textItems.filter(item => item.textBlockId === block.id).length > 1);
  assert.equal(block.canResize, true);
  assert.throws(() => editor.apply({ operation: 'setTextStyle', pageNumber: 1, target: block.target,
    start: 0, end: 4, style: { color: [1, 0, 0] } }), /共享文字格式块/u);
  assert.equal(editor.cursor, 0);
  const width=(block.bounds[2]-block.bounds[0])*.60;
  const unchanged=editor.ast();
  assert.throws(()=>edit(editor,block,{width}),error=>error.code==='PDF_TEXT_COLLISION'
    && error.conflict.obstacle.kind==='批注或表单域');
  assert.equal(editor.ast(),unchanged);
  assert.equal(editor.cursor,0);
  assert.ok(edit(editor, block, { width,dy:-105 }).changed);
  const current = await project(editor);
  const resized = find(current.view.pages[0], 'PUBLIC A ARRAY');
  assert.equal(resized.text, block.text);
  assert.equal(resized.id, block.id);
  assert.equal(operation(editor, resized).operator, 'Tj');
  const updated = await paint(current, 'tj-block-draft');
  assert.notEqual(hash(updated), hash(await paint(before, 'tj-block-source')));
  const reopened = reopen(editor, 'tj-block-reopened');
  assert.deepEqual(await paint(await project(reopened), 'tj-block-reopened'), updated);
  reopened.close();
  editor.close();
});
