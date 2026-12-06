import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import test from 'node:test';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load = file => import(pathToFileURL(join(runtime, file)).href);
const { createPdf2DocumentSession } = await load('editing/pdfDocumentSession.js');
const { createPdfFile } = await load('document/pdfIncrementalUpdate.js');
const { applyPdfDocumentAstMutation, parsePdfDocumentAst, readPdfAstContentStream, readPdfAstOperation, replacePdfContentStreamAstNodes } = await load('document/pdfDocumentAst.js');
const { createPdfPreviewDocumentSourceFromAst, readPdfDocumentBuffer } = await load('pdfEngine.js');
const { pdfDict, pdfName, pdfRef, pdfStream } = await load('editing/pdfSessionMutationValues.js');

const catalog = pdfRef(1);
const pageTree = pdfRef(2);
const page = pdfRef(3);
const font = pdfRef(4);
const stream = pdfRef(5);
const filename = 'native-ast-editor-witness.pdf';

function fixture() {
  return createPdfFile([
    { ref: catalog, value: pdfDict({ Type: pdfName('Catalog'), Pages: pageTree }) },
    { ref: pageTree, value: pdfDict({ Type: pdfName('Pages'), Kids: [page], Count: 1 }) },
    { ref: page, value: pdfDict({ Type: pdfName('Page'), Parent: pageTree, MediaBox: [0, 0, 200, 200],
      Contents: stream, Resources: pdfDict({ Font: pdfDict({ F1: font }) }) }) },
    { ref: font, value: pdfDict({ Type: pdfName('Font'), Subtype: pdfName('Type1'), BaseFont: pdfName('Helvetica') }) },
    { ref: stream, value: pdfStream(Buffer.from('BT /F1 12 Tf 20 40 Td (Original) Tj ET\n')) },
  ], catalog);
}

function selection(ast) {
  return { documentId: ast.documentId, revision: ast.revision,
    nodeId: readPdfAstContentStream(ast, stream).nodes.find(node => node.operator === 'Tj').nodeId };
}

function replace(target, text) {
  return { kind: 'pdf.replaceText', pageNumber: 1, target, text };
}

test('the Editor applies scoped selections atomically and preserves replay targets, revisions, and history', () => {
  const bytes = fixture();
  const digest = createHash('sha256').update(bytes).digest('hex');
  const editor = createPdf2DocumentSession(filename, bytes);
  const before = editor.ast();
  const original = selection(before);
  assert.equal(editor.apply(replace(original, 'Original')).changed, false);
  assert.equal(editor.ast(), before);
  assert.throws(() => editor.apply(replace({ ...original, documentId: 'another PDF' }, 'Other')),
    { code: 'PDF_AST_INVALID_SELECTION' });

  const tag = { kind: 'pdf.tagContent', pageNumber: 1, target: original, role: 'Span' };
  assert.throws(() => editor.apply({ kind: 'document.batch', commands: [
    tag, replace({ ...original, nodeId: 'deleted' }, 'Never applied'),
  ] }), { code: 'PDF_AST_INVALID_SELECTION' });
  assert.equal(editor.ast(), before);
  assert.equal(editor.state().canUndo, false);

  const result = editor.apply({ kind: 'document.batch', commands: [tag, replace(original, 'Updated')] });
  const after = editor.ast();
  const current = readPdfAstOperation(after, original.nodeId);
  assert.equal(current.operation.operands[0], 'Updated');
  assert.equal(current.contentAst.nodes[current.operatorIndex - 1].operator, 'BDC');
  assert.ok(result.changedNodeIds.includes(original.nodeId));
  assert.ok(result.structuralChanges.some(change => change.kind === 'insert-operation'));
  assert.equal(readPdfAstOperation(before, original.nodeId).operation.operands[0], 'Original');
  assert.equal(createHash('sha256').update(bytes).digest('hex'), digest);
  assert.throws(() => editor.apply(replace(original, 'Expired')), { code: 'PDF_AST_REVISION_CONFLICT' });

  const replay = createPdf2DocumentSession(filename, bytes);
  replay.apply(result.replayCommand);
  assert.ok(Buffer.from(replay.serialize()).equals(Buffer.from(editor.serialize())));
  assert.equal(editor.undo(), true);
  assert.equal(editor.ast(), before);
  assert.equal(editor.redo(), true);
  assert.equal(editor.ast(), after);
  editor.acceptSaved();
  assert.equal(editor.undo(), true);
  const alternative = editor.apply(replace(selection(editor.ast()), 'Divergent'));
  assert.ok(alternative.revision > result.revision);
  assert.equal(editor.state().dirty, true);
  assert.equal(editor.redo(), false);
});

test('duplicating an edited page copies the current content nodes with a separate identity before compiling', async () => {
  const editor = createPdf2DocumentSession(filename, fixture());
  editor.apply(replace(selection(editor.ast()), 'Unsaved'));
  const edited = editor.ast();
  editor.apply({ kind: 'pdf.duplicatePage', pageNumber: 1, position: 2 });
  const duplicated = editor.ast();
  const copyRef = duplicated.pages[1].dict.entries.Contents;
  const copy = readPdfAstContentStream(duplicated, copyRef).nodes.find(node => node.operator === 'Tj');
  assert.equal(copy.operands[0], 'Unsaved');
  assert.notEqual(copy.nodeId, selection(edited).nodeId);
  const saved = editor.save();
  const reopened = parsePdfDocumentAst(saved);
  const copyStream = reopened.pages[1].dict.entries.Contents;
  assert.equal(readPdfAstContentStream(reopened, copyStream).nodes.find(node => node.operator === 'Tj').operands[0], 'Unsaved');
  const visible = await readPdfDocumentBuffer(filename, saved);
  assert.deepEqual(visible.pages.map(page => page.textItems.map(item => item.text)), [['Unsaved'], ['Unsaved']]);
});

test('the same native Editor and content identities hold for a saved test1 file', async () => {
  const sample = join(resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf'),
    'pdf-50-canal-native-links-bookmarks-and-text.pdf');
  const bytes = readFileSync(sample);
  const editor = createPdf2DocumentSession(sample, bytes);
  const original = editor.ast();
  const preview = await createPdfPreviewDocumentSourceFromAst(sample, original).createPreviewSnapshot(undefined, { pageLimit: 1 });
  const run = preview.pages[0].textItems.find(item => item.text === 'UPPER RED TIDE LOWER');
  const operation = readPdfAstOperation(original, run.editTarget.nodeId);
  assert.equal(operation.operation.operator, 'Tj');
  const selection = { documentId: original.documentId, revision: original.revision, nodeId: operation.operation.nodeId };
  const command = text => replace(selection, text);
  assert.equal(editor.apply(command(run.text)).changed, false);
  assert.equal(editor.ast(), original);
  const tag = { kind: 'pdf.tagContent', pageNumber: 1, target: selection, role: 'Span' };
  assert.throws(() => editor.apply({ kind: 'document.batch', commands: [
    tag, replace({ ...selection, nodeId: 'deleted' }, 'Rejected'),
  ] }), { code: 'PDF_AST_INVALID_SELECTION' });
  assert.equal(editor.ast(), original);
  const result = editor.apply({ kind: 'document.batch', commands: [tag, command('UPPER BLUE TIDE LOWER')] });
  assert.equal(result.changed, true);
  const changed = editor.ast();
  assert.equal(changed.documentId, original.documentId);
  const updated = readPdfAstOperation(changed, selection.nodeId);
  assert.equal(updated.operation.operands[0], 'UPPER BLUE TIDE LOWER');
  assert.equal(updated.contentAst.nodes[updated.operatorIndex - 1].operator, 'BDC');
  assert.ok(result.changedNodeIds.includes(selection.nodeId));
  assert.throws(() => editor.apply(command('Stale')), { code: 'PDF_AST_REVISION_CONFLICT' });
  assert.equal(editor.undo(), true);
  assert.equal(editor.ast(), original);
  assert.equal(editor.redo(), true);
  assert.equal(editor.ast(), changed);
  const saved = editor.serialize();
  assert.match((await readPdfDocumentBuffer(sample, saved)).pages[0].text,/UPPER BLUE TIDE LOWER/u);
  assert.deepEqual(readFileSync(sample), bytes);
  assert.equal(editor.undo(), true);
  assert.equal(editor.apply(command('UPPER GREEN TIDE LOWER')).changed, true);
  assert.equal(editor.redo(), false);

  const siblings = operation.contentAst.nodes.filter(node => node.operator === 'Tj');
  assert.ok(siblings.length >= 2);
  assert.equal(new Set(siblings.map(node => node.nodeId)).size, siblings.length);
  const [first, second] = siblings;
  const inserted = replacePdfContentStreamAstNodes(operation.contentAst, operation.contentAst.nodes.flatMap(node =>
    node === first ? [{ operator:'n', operands:[] }, node] : [node]));
  const withInsertion = applyPdfDocumentAstMutation(original, { contentStreams:[{ ref:operation.ref, ast:inserted }] });
  assert.notEqual(readPdfAstOperation(withInsertion, second.nodeId).operatorIndex, readPdfAstOperation(original, second.nodeId).operatorIndex);
  assert.equal(readPdfAstOperation(withInsertion, second.nodeId).operation, second);
  const swapped = replacePdfContentStreamAstNodes(operation.contentAst,
    operation.contentAst.nodes.map(node => node === first ? second : node === second ? first : node));
  const withMove = applyPdfDocumentAstMutation(original, { contentStreams:[{ ref:operation.ref, ast:swapped }] });
  assert.notEqual(readPdfAstOperation(withMove, second.nodeId).operatorIndex, readPdfAstOperation(original, second.nodeId).operatorIndex);
  assert.equal(readPdfAstOperation(withMove, second.nodeId).operation, second);
  const removed = replacePdfContentStreamAstNodes(operation.contentAst, operation.contentAst.nodes.filter(node => node !== first));
  const withRemoval = applyPdfDocumentAstMutation(original, { contentStreams:[{ ref:operation.ref, ast:removed }] });
  assert.equal(readPdfAstOperation(withRemoval, first.nodeId), undefined);
  assert.equal(readPdfAstOperation(withRemoval, second.nodeId).operation, second);

  editor.apply({ kind:'pdf.duplicatePage', pageNumber:1, position:2 });
  const duplicate = editor.ast();
  assert.notEqual(duplicate.pages[1].meta.nodeId, duplicate.pages[0].meta.nodeId);
  assert.match((await readPdfDocumentBuffer(sample, editor.serialize())).pages[1].text,/UPPER GREEN TIDE LOWER/u);
});
