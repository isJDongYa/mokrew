import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-49-native-office-math-and-subexpressions.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-office-math');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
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
    assert.ok(session.serialize().equals(bytes));
  } finally { session.close() }
});

test('PPTX-E129 and E130 add OMML and edit selected subexpressions through native AST with exact save and reopen', () => {
  const session = open();
  try {
    const slideId = slides(session)[0].id;
    const otherSlide = slides(session)[1];
    const original = equations(slides(session)[0])[0];
    const originalDenominator = at(at(at(original.root,'oMath'),'f'),'den');
    const shapeTarget = { slideId, shapeId: '4', paragraph: 0, equation: 0 };
    const edit = (address, expected, text) => session.apply({ kind: 'presentation.setMathSlot', ...shapeTarget, address, expected, text });
    assert.throws(() => edit('0.0.1.0.2','stale value','7'),/source math slot changed/u);
    assert.throws(() => session.apply({ kind: 'presentation.setShapeText', slideId, shapeId: '4', paragraphs: [{ runs: [{ text: 'Flatten the native equation' }] }] }),
      /native equation editor/u);
    assert.equal(edit('0.0.1.0.2','4','7').changed,true);
    assert.equal(edit('0.0.0','x^2','x^3').changed,true);
    const insert = session.apply({ kind: 'presentation.insertMath', slideId, text: '\\sqrt(y)/8',
      bounds: { x: 3700000, y: 4000000, width: 4650000, height: 1660000 } });
    assert.equal(insert.changed,true);
    assert.equal(session.state().legacyFallbackCount,0);
    assert.equal(session.state().canUndo,true);
    const written = session.serialize();
    const saved = readOoxmlArchive(written);
    for (const [part,content] of archive) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(saved.get(part),content,part);
    const source = new TextDecoder().decode(saved.get('ppt/slides/slide1.xml'));
    assert.match(source,/<mc:Choice xmlns:a14=[^>]+ Requires="a14">/u);
    assert.match(source,/<a14:m xmlns:m=[^>]+><m:oMath><m:f><m:num><m:rad>/u);
    assert.match(source,/<mc:Fallback>[\s\S]*?Compatibility equation text/u);
    assert.match(source,/<mc:Fallback>[\s\S]*?<a:t>\(√\(y\)\)\/8<\/a:t>/u);
    const reopened = open(written);
    try {
      const [updated, added] = equations(slides(reopened)[0]);
      const fraction = at(at(updated.root,'oMath'),'f');
      assert.deepEqual([text(at(at(fraction,'num'),'sSup')),text(at(fraction,'den'))],['x3','7']);
      const nativeRun = at(at(fraction,'den'),'r');
      assert.deepEqual(elements(nativeRun).slice(0,2),elements(at(originalDenominator,'r')).slice(0,2));
      assert.equal(text(at(at(at(at(added.root,'f'),'num'),'rad'),'e')),'y');
      assert.equal(text(at(at(added.root,'f'),'den')),'8');
      assert.deepEqual(equations(slides(reopened)[1]),equations(otherSlide));
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-49-office-math-native-reopened.pptx'),written);
  } finally { session.close() }
});
