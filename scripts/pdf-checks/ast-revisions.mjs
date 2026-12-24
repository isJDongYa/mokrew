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
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { deflateSync } from 'node:zlib';
import { checkedEdit } from './support/history.mjs';
import { raster } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { applyPdfDocumentAstMutation: mutate, createPdfAuthoredContentStreamAst: author,
  pdfAstCompilationChanges: changes, readPdfAstContentStream: content, readPdfAstOperation: lookup,
  replacePdfContentStreamAstNodes: replace } = await engine('document/pdfDocumentAst');
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { pdfRef: ref, pdfDict: dict, pdfName: name, pdfStream: stream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { createPdfPreviewDocumentSourceFromAst: preview, readPdfDocumentBuffer: readBuffer } = await engine('pdfEngine');
const { extractPdfLogicalStructure } = await engine('document/pdfLogicalStructure');
const { decodePdfEmbeddedStreamData } = await engine('filters/pdfEmbeddedStreamData');

const object = (number, value) => ({ ref: ref(number), value });
const specimenText = [
  '% leading-source-mark',
  'BX  /Private#20Operand   +00012 VendorExtension EX',
  'BT /F1 16 Tf 20 75 Td',
  '(Harbor before) Tj',
  '0 -21 Td (Stable companion) Tj ET',
  '% trailing-source-mark',
  '',
].join('\n');

// Keep the raw filter and the pre-edit spelling intact, including intentionally invalid inputs.
function specimen(contents = stream(deflateSync(specimenText), { Filter: name('FlateDecode') }), page = {}) {
  return createPdfFile([
    object(1, dict({ Type: name('Catalog'), Pages: ref(2) })),
    object(2, dict({ Type: name('Pages'), Kids: [ref(3)], Count: 1, MediaBox: [0, 0, 200, 100],
      Resources: dict({ Font: dict({ F1: ref(5) }) }) })),
    object(3, dict({ Type: name('Page'), Parent: ref(2), Contents: ref(4), ...page })),
    object(4, contents),
    object(5, dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica') })),
  ], ref(1));
}

function operations(ast, index = 0) {
  const entry = ast.pages[index].dict.entries.Contents;
  const resolved = ast.model.resolve(entry);
  return (Array.isArray(resolved) ? resolved : [entry]).flatMap(item => content(ast, item).nodes);
}

const textNodes = nodes => nodes.filter(node => node.operator === 'Tj');
const texts = ast => textNodes(operations(ast)).map(node => node.operands[0]);
const editText = (target, text) => ({ operation: 'replaceText', pageNumber: 1, target, text });
const duplicate = { operation: 'duplicatePage', pageNumber: 1, position: 2 };
const plain = () => specimen(stream(Buffer.from('BT /F1 12 Tf 20 40 Td (Original) Tj ET\n')));
const native = 'pdf-50-canal-native-links-bookmarks-and-text.pdf';

function checkSiblings(ast, { contentAst, ref }) {
  const { nodes } = contentAst;
  const siblings = textNodes(nodes), [first, second] = siblings;
  assert.ok(siblings.length >= 2);
  assert.equal(new Set(siblings.map(node => node.nodeId)).size, siblings.length);
  function check(next) {
    const edited = mutate(ast, { contentStreams: [{ ref, ast: replace(contentAst, next) }] });
    const moved = lookup(edited, second.nodeId);
    assert.notEqual(moved.operatorIndex, lookup(ast, second.nodeId).operatorIndex);
    assert.strictEqual(moved.operation, second);
    return edited;
  }
  check(nodes.flatMap(node => node === first ? [{ operator: 'n', operands: [] }, node] : [node]));
  check(nodes.map(node => node === first ? second : node === second ? first : node));
  const without = check(nodes.filter(node => node !== first));
  assert.equal(lookup(without, first.nodeId), undefined);
}

for (const [file, original, updated, branch] of [
  ['plain.pdf', 'Original', 'Updated', 'Divergent'],
  [native, 'UPPER RED TIDE LOWER', 'UPPER BLUE TIDE LOWER', 'UPPER GREEN TIDE LOWER'],
]) test('Atomic selection edits, replay and divergent page copies in ' + file, async t => {
  const bytes = file === native ? sample(file) : plain(), digest = sha(bytes);
  const doc = open(file, bytes), replay = open(file, bytes);
  t.after(() => { doc.close(); replay.close() });
  const before = doc.ast();
  const view = await preview(file, before).createPreviewSnapshot(undefined, { pageLimit: 1 });
  const run = view.pages[0].textItems.find(row => row.text === original);
  const nodeId = run.editTarget.nodeId, operation = lookup(before, nodeId);
  assert.equal(operation.operation.operator, 'Tj');
  assert.equal(operation.operation.operands[0], original);
  const target = { nodeId, documentId: before.documentId, revision: before.revision };
  const tag = { operation: 'tagContent', pageNumber: 1, target, role: 'Span' };
  const batch = change => ({ operation: 'batch', edits: [tag, change] });
  const invalid = { code: 'PDF_AST_INVALID_SELECTION' };
  assert.equal(doc.apply(editText(target, original)).changed, false);
  assert.strictEqual(doc.ast(), before);
  assert.throws(() => doc.apply(editText({ ...target, documentId: 'another PDF' }, 'Other')), invalid);
  assert.throws(() => doc.apply(batch(editText({ ...target, nodeId: 'deleted' }, 'Rejected'))), invalid);
  assert.strictEqual(doc.ast(), before);
  assert.equal(doc.state().canUndo, false);

  const result = doc.apply(batch(editText(target, updated))), after = doc.ast();
  assert.equal(result.changed, true);
  assert.equal(after.documentId, before.documentId);
  assert.ok(result.changedNodeIds.includes(nodeId));
  assert.ok(result.structuralChanges.some(change => change.kind === 'insert-operation'));
  const current = lookup(after, nodeId);
  assert.equal(current.operation.operands[0], updated);
  assert.equal(current.contentAst.nodes[current.operatorIndex - 1].operator, 'BDC');
  assert.equal(lookup(before, nodeId).operation.operands[0], original);
  assert.throws(() => doc.apply(editText(target, 'Expired')), { code: 'PDF_AST_REVISION_CONFLICT' });
  replay.replay(result.replayCommand);
  const saved = doc.serialize();
  assert.deepEqual(Buffer.from(replay.serialize()), Buffer.from(saved));
  assert.ok((await readBuffer(file, saved)).pages[0].text.includes(updated));
  writeFileSync(join(out, 'edited-' + file), saved);
  assert.equal(doc.undo(), true);
  assert.strictEqual(doc.ast(), before);
  assert.equal(doc.redo(), true);
  assert.strictEqual(doc.ast(), after);
  doc.acceptSaved(doc.outputReceipt());
  assert.equal(doc.state().dirty, false);
  assert.equal(doc.undo(), true);
  const alternative = doc.apply(editText(target, branch));
  assert.equal(alternative.changed, true);
  assert.ok(alternative.revision > result.revision);
  assert.equal(doc.state().dirty, true);
  assert.equal(doc.redo(), false);
  if (file === native) checkSiblings(before, operation);
  const duplicated = checkedEdit(doc, duplicate);
  assert.notEqual(duplicated.pages[0].meta.nodeId, duplicated.pages[1].meta.nodeId);
  const copy = textNodes(operations(duplicated, 1)).find(node => node.operands[0] === branch);
  assert.notEqual(copy.nodeId, nodeId);
  const published = doc.save(), reopened = parse(published);
  assert.ok(textNodes(operations(reopened, 1)).some(node => node.operands[0] === branch));
  const visible = (await readBuffer(file, published)).pages;
  assert.ok(visible[1].text.includes(branch));
  if (file !== native) assert.deepEqual(visible.map(page => page.textItems.map(item => item.text)), [[branch], [branch]]);
  writeFileSync(join(out, 'duplicate-' + file), published);
  assert.equal(sha(bytes), digest);
  if (file === native) assert.deepEqual(readFileSync(join(fixtures, file)), bytes);
});

test('Compressed operators retain exact source spans, read-only identities and inherited resources', () => {
  const ast = parse(specimen()), other = parse(specimen());
  assert.equal(ast.kind, 'pdf.document-ast');
  assert.equal(ast.source.format, 'pdf');
  assert.equal(ast.source.headerVersion, '1.7');
  assert.equal(ast.source.effectiveVersion, '1.7');
  assert.equal(ast.documentId, other.documentId);
  assert.equal(ast.revision, 0);
  assert.equal(ast.pages[0].inheritance.attributes.Resources.objectRef.objectNumber, 2);
  const first = content(ast, ref(4));
  assert.strictEqual(first, content(ast, ref(4)));
  assert.deepEqual(first.nodes.map(node => node.nodeId), operations(other).map(node => node.nodeId));
  const special = first.nodes.find(node => node.operator === 'VendorExtension');
  assert.ok(special.ignoredInCompatibility);
  assert.equal(specimenText.slice(special.sourceSpan.start, special.sourceSpan.end), '/Private#20Operand   +00012 VendorExtension');
  assert.deepEqual(first.diagnostics, []);
  assert.ok(ast.objectNodes.get('4 0').meta.sourceAnchor.sourceSpan.end > 0);
  assert.throws(() => ast.objectNodes.clear(), /read-only/u);
  assert.throws(() => { ast.objectNodes.get('3 0').value.entries.Contents = ref(7); }, TypeError);
  assert.throws(() => { first.nodes[0].operands[0] = 'change'; }, TypeError);
});

test('Archive revisions resolve tags, compressed overrides and the generation selected by the xref', () => {
  const tagged = parse(sample('pdf-08-tagged-incremental.pdf'));
  assert.ok(tagged.model.xref.revisions.length > 1);
  const tagTree = tagged.model.resolve(tagged.model.catalog.entries.StructTreeRoot);
  assert.equal(tagTree.entries.Type.value, 'StructTreeRoot');
  assert.ok(tagTree.entries.ParentTree);
  assert.ok(operations(tagged).some(node => node.operator === 'BDC'));

  const bytes = sample('pdf-37-hybrid-reference-and-filter-pipeline.pdf'), hybrid = parse(bytes);
  const offset = hybrid.model.xref.revisions.at(-1).startOffset;
  const historical = parse(bytes.subarray(0, bytes.indexOf('%%EOF', offset) + 6));
  assert.equal(historical.objectNodes.get('21 0').value.entries.BaseFont.value, 'Courier');
  assert.equal(historical.model.xref.revisions.length, 1);
  const compressed = hybrid.objectNodes.get('21 0');
  assert.equal(compressed.source.kind, 'compressed');
  assert.equal(compressed.source.revisionIndex, 0);
  assert.equal(compressed.meta.sourceAnchor.containerId, 'pdf:object:25:0');
  assert.equal(compressed.value.entries.BaseFont.value, 'Helvetica');
  assert.deepEqual(content(hybrid, ref(7)).nodes.find(node => node.operator === 're').operands, [153, 145, 108, 37]);

  const lexical = parse(sample('pdf-36-lexical-objects-and-extensions.pdf'));
  assert.equal(lexical.source.headerVersion, '1.7');
  assert.equal(lexical.source.catalogVersion, '2.0');
  assert.equal(lexical.source.effectiveVersion, '2.0');
  assert.ok(lexical.source.extensions.some(item => item.prefix === 'ISO_'));
  assert.equal(lexical.objectNodes.get('7 3').ref.generationNumber, 3);
  assert.equal(lexical.objectNodes.get('7 0'), undefined);
});

test('Damaged and opaque inputs keep diagnostics and unedited source bytes', () => {
  const bytes = specimen(undefined, { MissingWitness: ref(99) });
  const missing = parse(bytes).diagnostics.find(item => item.code === 'pdf-reference.unresolved');
  assert.deepEqual(missing.path, ['MissingWitness']);
  assert.equal(missing.ref.objectNumber, 99);
  assert.equal(missing.source.objectNumber, 3);
  assert.ok(missing.source.objectSpan.endOffset > missing.source.objectSpan.startOffset);
  assert.throws(() => parse(bytes.subarray(0, bytes.length - 100)), error =>
    error.name === 'PdfSyntaxError' && Number.isSafeInteger(error.offset));
  const raw = Buffer.from('unexpected filter');
  const opaque = parse(specimen(stream(raw, { Filter: name('VendorFilter') })));
  const source = content(opaque, ref(4));
  assert.equal(source.opaque, true);
  assert.equal(source.diagnostics[0].code, 'pdf-content.decode');
  assert.deepEqual(opaque.objectNodes.get('4 0').value.data, raw);
  assert.throws(() => replace(source, []), /opaque/u);
  assert.deepEqual(compile(opaque), opaque.model.originalBytes);
  const external = parse(specimen(stream(Buffer.alloc(0), { F: 'local-ungranted.dat' })));
  assert.equal(external.objectNodes.get('4 0').value.dict.entries.F, 'local-ungranted.dat');
  assert.match(content(external, ref(4)).diagnostics[0].message, /no embedded data/u);
  assert.deepEqual(compile(external), external.model.originalBytes);
});

const update = (ast, nodes) => mutate(ast, {
  contentStreams: [{ ref: ref(4), ast: replace(content(ast, ref(4)), nodes) }],
});
const rename = node => ({ ...node, operands: ['Harbor after'] });

test('Content edits survive dictionary changes, alternative branches and a fork with fresh identities', () => {
  const base = parse(specimen(), { documentId: 'session-witness' });
  const source = content(base, ref(4)), [first, second] = textNodes(source.nodes);
  assert.notEqual(first.nodeId, second.nodeId);
  assert.strictEqual(base, mutate(base, { contentStreams: [{ ref: ref(4), ast: source }] }));
  assert.strictEqual(base, mutate(base, { objects: [object(3, base.objectNodes.get('3 0').value)] }));
  const next = update(base, source.nodes.flatMap(node => node === first
    ? [{ operator: 'n', operands: [] }, rename(node)] : [node]));
  assert.equal(next.documentId, 'session-witness');
  assert.equal(next.revision, 1);
  assert.notEqual(lookup(next, second.nodeId).operatorIndex, lookup(base, second.nodeId).operatorIndex);
  assert.strictEqual(lookup(next, second.nodeId).operation, second);
  assert.equal(lookup(next, first.nodeId).operation.operands[0], 'Harbor after');
  assert.equal(lookup(base, first.nodeId).operation.operands[0], 'Harbor before');
  const raw = next.model.resolve(ref(4));
  assert.strictEqual(raw, base.model.resolve(ref(4)));
  const adjusted = mutate(next, {
    objects: [object(4, stream(Buffer.from(raw.data), { ...raw.dict.entries, PreservedName: name('Updated') }))],
  });
  assert.equal(lookup(adjusted, first.nodeId).operation.operands[0], 'Harbor after');
  assert.equal(adjusted.model.resolve(ref(4)).dict.entries.PreservedName.value, 'Updated');
  assert.deepEqual(texts(parse(compile(adjusted))), texts(next));
  const alternative = update(base, source.nodes.filter(node => node !== first).reverse());
  assert.equal(alternative.revision, 3);
  assert.equal(lookup(alternative, first.nodeId), undefined);
  assert.strictEqual(lookup(alternative, second.nodeId).operation, second);

  const changed = content(next, ref(4)), forked = author(next.model, ref(6), changed.nodes, changed);
  assert.deepEqual(forked.nodes.map(node => node.operator), changed.nodes.map(node => node.operator));
  assert.ok(forked.nodes.every(node => !lookup(next, node.nodeId)));
  const page = next.objectNodes.get('3 0').value;
  const fork = mutate(next, {
    objects: [object(6, stream(Buffer.alloc(0))), object(3, dict({ ...page.entries, Contents: ref(6) }))],
    contentStreams: [{ ref: ref(6), ast: forked }],
  });
  assert.strictEqual(content(fork, ref(6)), forked);
  assert.deepEqual(texts(fork), ['Harbor after', 'Stable companion']);
  assert.deepEqual(texts(parse(compile(fork))), texts(fork));
});

// The archived checks sample page one at 96 dpi. Compare revisions within each renderer.
async function frame(label, bytes) {
  const path = join(out, label + '.pdf');
  writeFileSync(path, bytes);
  const native = await raster(path, parse(bytes), 1, 96 / 72);
  const independent = execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '96', '-png', '-f', '1', '-l', '1', '-singlefile', path], { maxBuffer: 32 * 1024 * 1024, timeout: 30000 });
  writeFileSync(join(out, label + '-native.png'), native);
  writeFileSync(join(out, label + '-poppler.png'), independent);
  const rendered = { native: sha(native), poppler: sha(independent) };
  save(label, { pdf: sha(bytes), rendered });
  return rendered;
}

function different(before, after) {
  assert.notEqual(before.native, after.native);
  assert.notEqual(before.poppler, after.poppler);
}

test('Both compilation modes publish the new text with matching pixels and preserve untouched tokens', async () => {
  const bytes = specimen(), before = parse(bytes), nodes = operations(before), [first] = textNodes(nodes);
  const edited = update(before, nodes.map(node => node === first ? rename(node) : node));
  assert.deepEqual(changes(edited), { objects: ['4 0'], contentStreams: ['4 0'], trailerEntries: [] });
  assert.deepEqual(compile(before), bytes);
  const partial = compile(edited), full = compile(edited, { mode: 'full' });
  assert.deepEqual(partial.subarray(0, bytes.length), bytes);
  const increment = parse(partial), rewritten = parse(full);
  assert.equal(increment.model.xref.revisions[1].startOffset, before.model.xref.revisions[0].startOffset);
  assert.equal(increment.objectNodes.get('4 0').source.revisionIndex, 0);
  assert.equal(increment.objectNodes.get('5 0').source.revisionIndex, 1);
  assert.equal(rewritten.model.xref.revisions.length, 1);
  assert.deepEqual(rewritten.diagnostics, []);
  assert.deepEqual(texts(increment), ['Harbor after', 'Stable companion']);
  assert.deepEqual(texts(rewritten), texts(increment));
  const published = increment.model.resolve(ref(4));
  assert.equal(published.dict.entries.Length, published.data.length);
  assert.equal(decodePdfEmbeddedStreamData(increment.model.objects, published).toString('latin1'),
    specimenText.replace('(Harbor before)', '(Harbor after)'));
  const precise = update(before, [{ operator: 'w', operands: [0.0000000012345678901] }, ...nodes]);
  const precision = parse(compile(precise));
  assert.equal(operations(precision)[0].operands[0], 0.0000000012345678901);
  assert.match(precision.model.resolve(ref(4)).data.toString('latin1'), /0\.0000000012345678901 w/u);
  const initial = await frame('source', bytes), result = await frame('incremental', partial);
  different(initial, result);
  assert.deepEqual(await frame('full', full), result);
});

test('A full rewrite drops obsolete linearization hints and preserves page operations and rendering', async () => {
  const bytes = sample('pdf-38-linearized-first-window-and-hints.pdf'), ast = parse(bytes);
  assert.equal(ast.source.linearization.status, 'valid');
  const written = compile(ast, { mode: 'full' }), rewritten = parse(written);
  const sequence = tree => operations(tree).map(({ operator, operands }) => ({ operator, operands }));
  assert.ok(sequence(ast).length > 0);
  assert.equal(rewritten.source.linearization, undefined);
  assert.equal(rewritten.pages.length, ast.pages.length);
  assert.deepEqual(sequence(rewritten), sequence(ast));
  assert.deepEqual(rewritten.diagnostics, []);
  assert.deepEqual(await frame('linearized-full', written), await frame('linearized-source', bytes));
});

test('A changed heading and new painted annotation survive one atomic save', async t => {
  const file = 'arlington-layout-navigation/pdf-survey-qualified-layout-v20.pdf', bytes = sample(file);
  const doc = open(file, bytes);
  t.after(() => doc.close());
  const heading = ast => extractPdfLogicalStructure(ast.model).elements.find(element => element.type === 'H1');
  const description = 'Handover review for the harbor survey', text = 'PDF AST review';
  function verify(ast) {
    assert.equal(heading(ast).alternateDescription, description);
    const annotation = ast.model.resolve(ast.pages[0].dict.entries.Annots)
      .map(item => ast.model.resolve(item).entries)
      .find(candidate => candidate.Subtype.value === 'FreeText' && candidate.Contents === text);
    assert.ok(annotation);
    assert.deepEqual(annotation.P, ast.pages[0].pageRef);
    assert.ok(content(ast, annotation.AP.entries.N).nodes.some(node => node.operator === 'Tj'));
  }
  verify(checkedEdit(doc, { operation: 'batch', edits: [
    { operation: 'setStructureElement', elementId: heading(doc.ast()).id, alternateDescription: description },
    { operation: 'addFreeTextAnnotation', pageNumber: 1, x: 30, y: 26, width: 138, height: 22,
      text, fontSize: 12, color: [.12, .21, .32], fillColor: [.98, .88, .62] },
  ] }));
  const saved = doc.serialize();
  assert.deepEqual(saved.subarray(0, bytes.length), bytes);
  verify(parse(saved));
  different(await frame('tag-source', bytes), await frame('tag-saved', saved));
  assert.deepEqual(readFileSync(join(fixtures, file)), bytes);
});
