import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { deflateSync } from 'node:zlib';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-ast-model');
const runtime = resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load = member => import(pathToFileURL(join(runtime, member)).href);
const {
  applyPdfDocumentAstMutation, compilePdfDocumentAst, createPdfAuthoredContentStreamAst, parsePdfDocumentAst,
  pdfAstCompilationChanges, readPdfAstContentStream, readPdfAstOperation, replacePdfContentStreamAstNodes,
} = await load('document/pdfDocumentAst.js');
const { createPdfFile } = await load('document/pdfIncrementalUpdate.js');
const { createPdf2DocumentSession } = await load('editing/pdfDocumentSession.js');
const { extractPdfLogicalStructure } = await load('document/pdfLogicalStructure.js');
const { decodePdfEmbeddedStreamData } = await load('filters/pdfEmbeddedStreamData.js');
const ref = (objectNumber, generationNumber = 0) => ({ kind: 'ref', objectNumber, generationNumber });
const name = value => ({ kind: 'name', value });
const dict = entries => ({ kind: 'dict', entries });
const stream = (data, entries = {}) => ({ kind: 'stream', dict: dict(entries), data });
const record = (number, value) => ({ ref: ref(number), value });
const specimenText = [
  '% leading-source-mark',
  'BX  /Private#20Operand   +00012 VendorExtension EX',
  'BT /F1 16 Tf 20 75 Td',
  '(Harbor before) Tj',
  '0 -21 Td (Stable companion) Tj ET',
  '% trailing-source-mark',
  '',
].join('\n');

function specimen({ contents = stream(deflateSync(specimenText), { Filter: name('FlateDecode') }), extraPageEntries = {} } = {}) {
  return createPdfFile([
    record(1, dict({ Type: name('Catalog'), Pages: ref(2) })),
    record(2, dict({ Type: name('Pages'), Kids: [ref(3)], Count: 1, MediaBox: [0, 0, 200, 100],
      Resources: dict({ Font: dict({ F1: ref(5) }) }) })),
    record(3, dict({ Type: name('Page'), Parent: ref(2), Contents: ref(4), ...extraPageEntries })),
    record(4, contents),
    record(5, dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Helvetica') })),
  ], ref(1));
}

function pageOperations(ast) {
  const raw = ast.pages[0].dict.entries.Contents;
  const resolved = ast.model.resolve(raw);
  const contents = Array.isArray(resolved) ? resolved : raw === undefined ? [] : [raw];
  return contents.flatMap(item => readPdfAstContentStream(ast, item).nodes);
}

function texts(ast) {
  return pageOperations(ast).filter(op => op.operator === 'Tj').map(op => op.operands[0]);
}

function render(bytes, basename) {
  mkdirSync(output, { recursive: true });
  const prefix = join(output, basename);
  writeFileSync(prefix + '.pdf', bytes);
  execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-f', '1', '-singlefile', '-r', '96', '-png', prefix + '.pdf', prefix]);
  return readFileSync(prefix + '.png');
}

test('parser identities, original sources, inheritance, lazy filtering and two real fixture families', () => {
  const ordinary = parsePdfDocumentAst(specimen());
  const reread = parsePdfDocumentAst(specimen());
  assert.equal(ordinary.kind, 'pdf.document-ast');
  assert.equal(ordinary.source.format, 'pdf');
  assert.equal(ordinary.source.headerVersion, '1.7');
  assert.equal(ordinary.source.effectiveVersion, '1.7');
  assert.equal(ordinary.documentId, reread.documentId);
  assert.equal(ordinary.revision, 0);
  assert.equal(ordinary.pages[0].inheritance.attributes.Resources.objectRef.objectNumber, 2);
  const first = readPdfAstContentStream(ordinary, ref(4));
  assert.equal(first, readPdfAstContentStream(ordinary, ref(4)));
  assert.deepEqual(first.nodes.map(node => node.nodeId), readPdfAstContentStream(reread, ref(4)).nodes.map(node => node.nodeId));
  const special = first.nodes.find(node => node.operator === 'VendorExtension');
  assert.ok(special.ignoredInCompatibility);
  assert.equal(specimenText.slice(special.sourceSpan.start, special.sourceSpan.end), '/Private#20Operand   +00012 VendorExtension');
  assert.deepEqual(first.diagnostics, []);
  assert.ok(ordinary.objectNodes.get('4 0').meta.sourceAnchor.sourceSpan.end > 0);
  assert.throws(() => ordinary.objectNodes.clear(), /read-only/u);
  assert.throws(() => { ordinary.objectNodes.get('3 0').value.entries.Contents = ref(7); }, TypeError);
  assert.throws(() => { first.nodes[0].operands[0] = 'change'; }, TypeError);

  const tagged = parsePdfDocumentAst(readFileSync(join(fixtures, 'pdf-08-tagged-incremental.pdf')));
  assert.ok(tagged.model.xref.revisions.length > 1);
  const tagTree = tagged.model.resolve(tagged.model.catalog.entries.StructTreeRoot);
  assert.equal(tagTree.entries.Type.value, 'StructTreeRoot');
  assert.ok(tagTree.entries.ParentTree);
  assert.ok(pageOperations(tagged).some(node => node.operator === 'BDC'));
  const hybridBytes = readFileSync(join(fixtures, 'pdf-37-hybrid-reference-and-filter-pipeline.pdf'));
  const hybrid = parsePdfDocumentAst(hybridBytes);
  const priorXrefOffset = hybrid.model.xref.revisions.at(-1).startOffset;
  const priorEof = hybridBytes.indexOf('%%EOF', priorXrefOffset) + 6;
  const historical = parsePdfDocumentAst(hybridBytes.subarray(0, priorEof));
  assert.equal(historical.objectNodes.get('21 0').value.entries.BaseFont.value, 'Courier');
  assert.equal(historical.model.xref.revisions.length, 1);
  const compressed = hybrid.objectNodes.get('21 0');
  assert.equal(compressed.source.kind, 'compressed');
  assert.equal(compressed.source.revisionIndex, 0);
  assert.equal(compressed.meta.sourceAnchor.containerId, 'pdf:object:25:0');
  assert.equal(compressed.value.entries.BaseFont.value, 'Helvetica');
  assert.deepEqual(readPdfAstContentStream(hybrid, ref(7)).nodes.find(node => node.operator === 're').operands,
    [153, 145, 108, 37]);
  const lexical = parsePdfDocumentAst(readFileSync(join(fixtures, 'pdf-36-lexical-objects-and-extensions.pdf')));
  assert.equal(lexical.source.headerVersion, '1.7');
  assert.equal(lexical.source.catalogVersion, '2.0');
  assert.equal(lexical.source.effectiveVersion, '2.0');
  assert.ok(lexical.source.extensions.some(item => item.prefix === 'ISO_'));
  assert.equal(lexical.objectNodes.get('7 3').ref.generationNumber, 3);
  assert.equal(lexical.objectNodes.get('7 0'), undefined);
});

test('failure and opaque source records preserve structural diagnostics and original bytes', () => {
  const bytes = specimen({ extraPageEntries: { MissingWitness: ref(99) } });
  const parsed = parsePdfDocumentAst(bytes);
  const missing = parsed.diagnostics.find(item => item.code === 'pdf-reference.unresolved');
  assert.deepEqual(missing.path, ['MissingWitness']);
  assert.equal(missing.ref.objectNumber, 99);
  assert.equal(missing.source.objectNumber, 3);
  assert.ok(missing.source.objectSpan.endOffset > missing.source.objectSpan.startOffset);
  assert.throws(() => parsePdfDocumentAst(bytes.subarray(0, bytes.length - 100)), error =>
    error.name === 'PdfSyntaxError' && Number.isSafeInteger(error.offset));

  const raw = Buffer.from('unexpected filter');
  const opaque = parsePdfDocumentAst(specimen({ contents: stream(raw, { Filter: name('VendorFilter') }) }));
  const content = readPdfAstContentStream(opaque, ref(4));
  assert.equal(content.opaque, true);
  assert.equal(content.diagnostics[0].code, 'pdf-content.decode');
  assert.deepEqual(opaque.objectNodes.get('4 0').value.data, raw);
  assert.throws(() => replacePdfContentStreamAstNodes(content, []), /opaque/u);
  assert.deepEqual(compilePdfDocumentAst(opaque), opaque.model.originalBytes);
  const external = parsePdfDocumentAst(specimen({ contents: stream(Buffer.alloc(0), { F: 'local-ungranted.dat' }) }));
  assert.equal(external.objectNodes.get('4 0').value.dict.entries.F, 'local-ungranted.dat');
  assert.match(readPdfAstContentStream(external, ref(4)).diagnostics[0].message, /no embedded data/u);
  assert.deepEqual(compilePdfDocumentAst(external), external.model.originalBytes);
});

test('persistent command nodes survive edits, insertions and moves with immutable prior revisions', () => {
  const base = parsePdfDocumentAst(specimen(), { documentId: 'session-witness' });
  const operations = readPdfAstContentStream(base, ref(4));
  const prior = operations.nodes.filter(operation => operation.operator === 'Tj');
  assert.notEqual(prior[0].nodeId, prior[1].nodeId);
  assert.equal(base, applyPdfDocumentAstMutation(base, { contentStreams: [{ ref: ref(4), ast: operations }] }));
  assert.equal(base, applyPdfDocumentAstMutation(base, { objects: [{ ref: ref(3), value: base.objectNodes.get('3 0').value }] }));
  const changed = replacePdfContentStreamAstNodes(operations, operations.nodes.flatMap(operation =>
    operation.nodeId === prior[0].nodeId
      ? [{ operator: 'n', operands: [] }, { ...operation, operands: ['Harbor after'] }]
      : [operation]));
  const next = applyPdfDocumentAstMutation(base, { contentStreams: [{ ref: ref(4), ast: changed }] });
  assert.equal(next.documentId, 'session-witness');
  assert.equal(next.revision, 1);
  assert.notEqual(readPdfAstOperation(next, prior[1].nodeId).operatorIndex, readPdfAstOperation(base, prior[1].nodeId).operatorIndex);
  assert.equal(readPdfAstOperation(next, prior[1].nodeId).operation, prior[1]);
  assert.equal(readPdfAstOperation(next, prior[0].nodeId).operation.operands[0], 'Harbor after');
  assert.equal(readPdfAstOperation(base, prior[0].nodeId).operation.operands[0], 'Harbor before');
  assert.equal(next.model.resolve(ref(4)), base.model.resolve(ref(4)), 'encoded source stream stays untouched during edit');
  const raw = next.model.resolve(ref(4));
  const adjustedDictionary = applyPdfDocumentAstMutation(next, {
    objects: [record(4, stream(Buffer.from(raw.data), { ...raw.dict.entries, PreservedName: name('Updated') }))],
  });
  assert.equal(readPdfAstOperation(adjustedDictionary, prior[0].nodeId).operation.operands[0], 'Harbor after');
  assert.equal(adjustedDictionary.model.resolve(ref(4)).dict.entries.PreservedName.value, 'Updated');
  assert.deepEqual(texts(parsePdfDocumentAst(compilePdfDocumentAst(adjustedDictionary))), texts(next));
  const draft = replacePdfContentStreamAstNodes(operations, operations.nodes.filter(node => node.nodeId !== prior[0].nodeId).reverse());
  const alternative = applyPdfDocumentAstMutation(base, { contentStreams: [{ ref: ref(4), ast: draft }] });
  assert.equal(alternative.revision, 3);
  assert.equal(readPdfAstOperation(alternative, prior[0].nodeId), undefined);
  assert.equal(readPdfAstOperation(alternative, prior[1].nodeId).operation, prior[1]);

  const forked = createPdfAuthoredContentStreamAst(next.model, ref(6), changed.nodes, changed);
  assert.deepEqual(forked.nodes.map(node => node.operator), changed.nodes.map(node => node.operator));
  assert.ok(forked.nodes.every(node => !readPdfAstOperation(next, node.nodeId)));
  const page = next.objectNodes.get('3 0').value;
  const forkRevision = applyPdfDocumentAstMutation(next, {
    objects: [record(6, stream(Buffer.alloc(0))), record(3, dict({ ...page.entries, Contents: ref(6) }))],
    contentStreams: [{ ref: ref(6), ast: forked }],
  });
  assert.equal(readPdfAstContentStream(forkRevision, ref(6)), forked);
  assert.deepEqual(texts(forkRevision), ['Harbor after', 'Stable companion']);
  assert.deepEqual(texts(parsePdfDocumentAst(compilePdfDocumentAst(forkRevision))), texts(forkRevision));
});

test('specified versions compile incrementally or fully and reopen with the same visible result', () => {
  const bytes = specimen();
  const before = parsePdfDocumentAst(bytes);
  const original = readPdfAstContentStream(before, ref(4));
  const nextStream = replacePdfContentStreamAstNodes(original, original.nodes.map(node =>
    node.operator === 'Tj' && node.operands[0] === 'Harbor before'
      ? { ...node, operands: ['Harbor after'] } : node));
  const updated = applyPdfDocumentAstMutation(before, { contentStreams: [{ ref: ref(4), ast: nextStream }] });
  assert.deepEqual(pdfAstCompilationChanges(updated), { objects: ['4 0'], contentStreams: ['4 0'], trailerEntries: [] });
  assert.deepEqual(compilePdfDocumentAst(before), bytes);
  const partial = compilePdfDocumentAst(updated);
  assert.deepEqual(partial.subarray(0, bytes.length), bytes);
  const full = compilePdfDocumentAst(updated, { mode: 'full' });
  const reopenedPartial = parsePdfDocumentAst(partial);
  const reopenedFull = parsePdfDocumentAst(full);
  assert.equal(reopenedPartial.model.xref.revisions[1].startOffset, before.model.xref.revisions[0].startOffset);
  assert.equal(reopenedPartial.objectNodes.get('4 0').source.revisionIndex, 0);
  assert.equal(reopenedPartial.objectNodes.get('5 0').source.revisionIndex, 1);
  assert.equal(reopenedFull.model.xref.revisions.length, 1);
  assert.deepEqual(reopenedFull.diagnostics, []);
  assert.deepEqual(texts(reopenedPartial), ['Harbor after', 'Stable companion']);
  assert.deepEqual(texts(reopenedFull), texts(reopenedPartial));
  const reopenedStream = reopenedPartial.model.resolve(ref(4));
  assert.equal(reopenedStream.dict.entries.Length, reopenedStream.data.length);
  assert.equal(decodePdfEmbeddedStreamData(reopenedPartial.model.objects, reopenedStream).toString('latin1'),
    specimenText.replace('(Harbor before)', '(Harbor after)'));
  const precisionStream = replacePdfContentStreamAstNodes(original, [
    { operator: 'w', operands: [0.0000000012345678901] }, ...original.nodes,
  ]);
  const precise = applyPdfDocumentAstMutation(before, { contentStreams: [{ ref: ref(4), ast: precisionStream }] });
  const preciseReopen = parsePdfDocumentAst(compilePdfDocumentAst(precise));
  assert.equal(readPdfAstContentStream(preciseReopen, ref(4)).nodes[0].operands[0], 0.0000000012345678901);
  assert.match(preciseReopen.model.resolve(ref(4)).data.toString('latin1'), /0\.0000000012345678901 w/u);
  const oldPixels = render(bytes, 'source');
  const partialPixels = render(partial, 'incremental-reopen');
  const fullPixels = render(full, 'full-reopen');
  assert.notDeepEqual(partialPixels, oldPixels);
  assert.deepEqual(fullPixels, partialPixels);
});

test('complete compile rewrites a linearized PDF without publishing stale hint data', () => {
  const file = readFileSync(join(fixtures, 'pdf-38-linearized-first-window-and-hints.pdf'));
  const ast = parsePdfDocumentAst(file);
  assert.equal(ast.source.linearization.status, 'valid');
  const written = compilePdfDocumentAst(ast, { mode: 'full' });
  const rewritten = parsePdfDocumentAst(written);
  const operations = pageOperations(ast).map(({ operator, operands }) => ({ operator, operands }));
  assert.ok(operations.length > 0);
  assert.equal(rewritten.source.linearization, undefined);
  assert.equal(rewritten.pages.length, ast.pages.length);
  assert.deepEqual(pageOperations(rewritten).map(({ operator, operands }) => ({ operator, operands })), operations);
  assert.deepEqual(rewritten.diagnostics, []);
  assert.deepEqual(render(written, 'linearized-full-reopen'), render(file, 'linearized-source'));
});


test('PDF-V519 independently reopens a file with both a changed tag and a painted annotation', () => {
  const source = join(fixtures, 'arlington-layout-navigation', 'pdf-survey-qualified-layout-v20.pdf');
  const bytes = readFileSync(source);
  const edit = createPdf2DocumentSession(source, bytes);
  const heading = extractPdfLogicalStructure(edit.ast().model).elements.find(element => element.type === 'H1');
  const description = 'Handover review for the harbor survey';
  const annotation = 'PDF AST review';
  try {
    const result = edit.apply({ kind: 'document.batch', commands: [
      { kind: 'pdf.setStructureElement', elementId: heading.id, alternateDescription: description },
      { kind: 'pdf.addFreeTextAnnotation', pageNumber: 1, x: 30, y: 26, width: 138, height: 22,
        text: annotation, fontSize: 12, color: [0.12, 0.21, 0.32], fillColor: [0.98, 0.88, 0.62] },
    ] });
    assert.equal(result.changed, true);
    const verify = ast => {
      const heading = extractPdfLogicalStructure(ast.model).elements.find(element => element.type === 'H1');
      assert.equal(heading.alternateDescription, description);
      const entries = ast.model.resolve(ast.pages[0].dict.entries.Annots)
        .map(ref => ast.model.resolve(ref).entries)
        .find(candidate => candidate.Subtype.value === 'FreeText' && candidate.Contents === annotation);
      assert.ok(entries);
      assert.deepEqual(entries.P, ast.pages[0].pageRef);
      assert.ok(readPdfAstContentStream(ast, entries.AP.entries.N).nodes.some(node => node.operator === 'Tj'));
    };
    verify(edit.ast());
    const saved = edit.serialize();
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    verify(parsePdfDocumentAst(saved));
    assert.notDeepEqual(render(saved, 'tag-annotation-reopened'), render(bytes, 'tag-annotation-source'));
    assert.deepEqual(readFileSync(source), bytes);
  } finally {
    edit.close();
  }
});
