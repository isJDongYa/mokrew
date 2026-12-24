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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-49-native-office-math-and-subexpressions.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-office-math');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { compilePptxArchive } = await load('growth.document.pptx/dist/engine/pptxRuntime/compiler/package.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } = await load('document/dist/opc/ooxml/namespaces.js');
const { parseOoxmlXml, visitOoxmlElements } = await load('document/dist/opc/ooxml/xmlAst.js');
const { processMarkupCompatibility } = await load('document/dist/opc/ooxml/mce.js');
const path = join(fixtures,name);
const bytes = readFileSync(path);
const archive = readOoxmlArchive(bytes);
const open = (source = bytes) => createPptxDocumentSession(path,source);
const elements = node => node.children.filter(child => child.kind === 'element');
function at(node, name) {
  const child = elements(node).find(candidate => candidate.name === name);
  assert.ok(child,'Missing equation component ' + name);
  return child;
}
const slides = session => session.ast().presentation.slides;
const equations = slide => slide.elements.flatMap(shape => shape.textBody?.paragraphs?.flatMap(paragraph =>
  paragraph.runs.filter(run => run.math).map(run => ({ shape, run, root: run.math.ast }))) ?? []);
const text = node => node.kind === 'text' ? node.text : (node.children ?? []).map(text).join('');
const read = (session, shapeId, selector = {}, scope = 'math') => session.preview({
  view: 'pptx-agent-ast', selector: { scope, slideId: slides(session)[0].id, shapeId, ...selector },
});

test('PPTX-P192 resolves the MCE math shape and retains native fractions, superscripts, radicals and matrix entries', () => {
  const session = open();
  try {
    const [[fraction], [sqrt,matrix]] = slides(session).map(equations);
    assert.equal(fraction.shape.id, '4');
    assert.equal(fraction.root.name, 'oMathPara');
    const formula = at(at(fraction.root,'oMath'),'f');
    assert.deepEqual([text(at(at(at(formula,'num'),'sSup'),'e')),text(at(at(at(formula,'num'),'sSup'),'sup')),
      text(at(formula,'den'))],['x','2','4']);
    assert.equal(text(at(at(at(sqrt.root,'oMath'),'rad'),'e')),'t');
    const cells = elements(at(at(matrix.root,'oMath'),'m')).map(row => elements(row).map(text));
    assert.deepEqual(cells,[['1','2'],['3','4']]);
    assert.equal(slides(session)[0].elements.filter(shape => shape.id === '4').length, 1);
    assert.ok(Object.isFrozen(fraction.root) && Object.isFrozen(fraction.root.children));
    assert.ok(Object.isFrozen(at(formula, 'num').attributes));
    const overview = read(session, '4').pptx.equations;
    assert.deepEqual(overview.items.map(({ paragraph, equation, name, display }) => [paragraph, equation, name, display]),
      [[0, 0, 'oMathPara', 'block']]);
    const source = read(session, '4', { paragraph: 0, equation: 0, address: '0.0', snapshot: session.preview({ view: 'pptx-agent-ast' }).snapshot, offset: 1, limit: 1 }).pptx;
    assert.equal(source.node.name, 'f');
    assert.equal(source.children.total, 2);
    assert.deepEqual(source.children.items.map(({ address, name }) => [address, name]), [['0.0.1', 'den']]);
    const literal = read(session, '4', { paragraph: 0, equation: 0, address: '0.0.1.0.2' }).pptx.node;
    assert.deepEqual([literal.name, literal.expected, literal.editable], ['t', '4', true]);
    const runSummary = read(session, '4', {}, 'text').pptx.paragraphs.items[0].runs.items.find(run => run.math);
    assert.equal(runSummary.math.name, 'oMathPara');
    assert.equal(runSummary.math.ast, undefined);
    assert.throws(() => read(session, '4', { address: '40.9' }), /子式已失效/u);
    assert.ok(session.serialize().equals(bytes));
  } finally { session.close() }
});

test('PPTX-E129 PPTX-E130 add OMML and edit selected subexpressions through native AST with exact save and reopen', async () => {
  const session = open();
  try {
    const slideId = slides(session)[0].id;
    const otherSlide = slides(session)[1];
    const initial = session.ast();
    const originalPart = new TextDecoder().decode(archive.get(slides(session)[0].partPath));
    const original = equations(slides(session)[0])[0];
    const originalDenominator = at(at(at(original.root,'oMath'),'f'),'den');
    const shapeTarget = { slideId, shapeId: '4', paragraph: 0, equation: 0 };
    const edit = (address, expected, text) => session.apply({ kind: 'presentation.setMathSlot', ...shapeTarget, address, expected, text });
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    assert.throws(() => edit('0.0.1.0.2','stale value','7'),/source math slot changed/u);
    assert.throws(() => session.apply({ kind: 'presentation.setShapeText', slideId, shapeId: '4', paragraphs: [{ runs: [{ text: 'Flatten the native equation' }] }] }),
      /native equation editor/u);
    assert.equal(edit('0.0.1.0.2','4','7').changed,true);
    assert.strictEqual(session.ast().source, initial.source);
    assert.strictEqual(slides(session)[1], otherSlide);
    assert.deepEqual(session.ast().dirtyFields[`pptx:shape:${slideId}:4`], ['nativeTextBody']);
    assert.equal(edit('0.0.0','x^2','x^3').changed,true);
    const liveDenominator = read(session, '4', { equation: 0, address: '0.0.1.0.2' });
    assert.equal(liveDenominator.revision, session.state().revision);
    assert.equal(liveDenominator.pptx.node.expected, '7');
    const insert = session.apply({ kind: 'presentation.insertMath', slideId, text: '\\sqrt(y)/8' });
    assert.equal(insert.changed,true);
    const addedId = slides(session)[0].elements.at(-1).id;
    const insertion = session.ast().shapeStructureEdits.find(edit => edit.shapeId === addedId);
    assert.equal(insertion.syntax.name.localName, 'AlternateContent');
    assert.strictEqual(session.ast().source, initial.source);
    const addedDenominator = read(session, addedId, { equation: 0, address: '0.1' }).pptx.node;
    assert.deepEqual([addedDenominator.name, addedDenominator.expected], ['den', '8']);
    assert.equal(session.apply({ kind: 'presentation.setMathSlot', slideId, shapeId: addedId,
      paragraph: 0, equation: 0, address: addedDenominator.address, expected: addedDenominator.expected, text: '9' }).changed, true);
    assert.deepEqual(session.ast().dirtyFields[`pptx:shape:${slideId}:${addedId}`], ['nativeTextBody', 'mathFallback']);
    assert.equal(read(session, addedId, { equation: 0, address: '0.1' }).pptx.node.expected, '9');
    assert.strictEqual(session.ast().source, initial.source);
    assert.strictEqual(slides(session)[1], otherSlide);
    assert.equal(session.state().canUndo,true);
    assert.deepEqual(readFileSync(path), bytes);
    const compiled = compilePptxArchive(session.ast(), archive);
    assert.deepEqual(compiled.changedParts, ['ppt/slides/slide1.xml']);
    const written = session.serialize();
    assert.deepEqual(written, compiled.bytes);
    const saved = readOoxmlArchive(written);
    for (const [part,content] of archive) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(saved.get(part),content,part);
    const source = new TextDecoder().decode(saved.get('ppt/slides/slide1.xml'));
    assert.match(source,/<mc:Choice xmlns:a14=[^>]+ Requires="a14">/u);
    assert.match(source,/<a14:m xmlns:m=[^>]+><m:oMath><m:f><m:num><m:rad>/u);
    assert.match(source,/<mc:Fallback>[\s\S]*?Compatibility equation text/u);
    assert.match(source,/<mc:Fallback>[\s\S]*?<a:t>\(√\(y\)\)\/9<\/a:t>/u);
    const authoredFallback = originalPart.match(/<mc:Fallback>[\s\S]*?Compatibility equation text[\s\S]*?<\/mc:Fallback>/u)?.[0];
    assert.ok(authoredFallback && source.includes(authoredFallback), 'preserve the existing authored fallback bytes');
    const reopened = open(written);
    try {
      const schema = await reopened.validateSchema({});
      assert.ok(schema.checkedParts > 0);
      assert.equal(schema.invalidParts, 0, JSON.stringify(schema));
      const [updated, added] = equations(slides(reopened)[0]);
      const fraction = at(at(updated.root,'oMath'),'f');
      assert.deepEqual([text(at(at(fraction,'num'),'sSup')),text(at(fraction,'den'))],['x3','7']);
      const nativeRun = at(at(fraction,'den'),'r');
      assert.deepEqual(elements(nativeRun).slice(0,2),elements(at(originalDenominator,'r')).slice(0,2));
      assert.equal(text(at(at(at(at(added.root,'f'),'num'),'rad'),'e')),'y');
      assert.equal(text(at(at(added.root,'f'),'den')),'9');
      assert.deepEqual(equations(slides(reopened)[1]),equations(otherSlide));
      assert.equal(read(reopened, addedId, { equation: 0, address: '0.1' }).pptx.node.expected, '9');
      mkdirSync(output,{recursive:true});
      writeFileSync(join(output, 'pptx-49-native-equation-evidence.json'), JSON.stringify({
        retainedSourceIdentity: true, untouchedSlideRetained: true, schema, changedParts: compiled.changedParts,
        sourceEquation: original.root.name, authoredFallbackPreserved: true,
        liveDenominator: liveDenominator.pptx.node, stagedEquationId: addedId,
        coldDenominator: read(reopened, addedId, { equation: 0, address: '0.1' }).pptx.node,
      }, null, 2) + '\n');
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-49-office-math-native-reopened.pptx'),written);
  } finally { session.close() }
});

test('deleting a saved math drawing also removes the same inactive compatibility drawing', async () => {
  const path = 'ppt/slides/slide1.xml';
  const compatibility = new Set(SUPPORTED_PPTX_NAMESPACES);
  compatibility.delete(OOXML_NAMESPACE.drawing2010);
  const legacyShapeIds = source => {
    const parsed = parseOoxmlXml(source, path);
    const projected = processMarkupCompatibility(parsed, compatibility);
    const ids = [];
    visitOoxmlElements(projected, node => {
      if (node.name.localName === 'cNvPr' && node.name.namespaceUri === OOXML_NAMESPACE.presentationml)
        ids.push(node.attributes.find(attribute => attribute.name.localName === 'id')?.value);
    });
    return ids;
  };
  const session = open();
  try {
    const slideId = slides(session)[0].id;
    assert.equal(session.apply({ kind: 'presentation.insertMath', slideId, text: '\\sqrt(y)/8' }).changed, true);
    const shapeId = slides(session)[0].elements.at(-1).id;
    const saved = open(session.serialize());
    try {
      const before = new TextDecoder().decode(saved.entries().get(path));
      assert.ok(legacyShapeIds(before).includes(shapeId));
      assert.equal(saved.apply({ kind: 'presentation.deleteShape', slideId, shapeId }).changed, true);
      const after = open(saved.serialize());
      try {
        const xml = new TextDecoder().decode(after.entries().get(path));
        assert.ok(!legacyShapeIds(xml).includes(shapeId));
        assert.ok(legacyShapeIds(xml).includes('4'));
        const existingFallback = before.match(/<mc:Fallback>[\s\S]*?Compatibility equation text[\s\S]*?<\/mc:Fallback>/u)?.[0];
        assert.ok(existingFallback && xml.includes(existingFallback));
        assert.equal(slides(after)[0].elements.some(shape => shape.id === shapeId), false);
        assert.equal((await after.validateSchema({})).invalidParts, 0);
        mkdirSync(output, { recursive: true });
        writeFileSync(join(output, 'pptx-49-math-deletion-compatibility.json'), JSON.stringify({
          removedShapeId: shapeId, before: legacyShapeIds(before), after: legacyShapeIds(xml), retainedAuthoredFallback: true,
        }, null, 2) + '\n');
      } finally { after.close() }
    } finally { saved.close() }
  } finally { session.close() }
});
