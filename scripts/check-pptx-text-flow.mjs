import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-45-native-text-flow-and-fit.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-text-flow');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { childOoxmlElements, getOoxmlAttribute, parseOoxmlXml } = await load('document/dist/opc/ooxml/xmlAst.js');
const path = join(fixtures, name);
const data = readFileSync(path);
const shape = (session, page, id) => session.ast().presentation.slides[page-1].elements.find(shape => shape.id === id);
const edit = (session, page, shapeId, properties) =>
  session.apply({ kind: 'presentation.setTextBoxProperties', slideId: session.ast().presentation.slides[page-1].id, shapeId, properties });
const open = (bytes = data) => createPptxDocumentSession(path,bytes);
const prs = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const draw = 'http://schemas.openxmlformats.org/drawingml/2006/main';

test('PPTX-P166 reads vertical text, column count, spacing and right-to-left flow separately', () => {
  const session = open();
  try {
    const box = shape(session,1,'7').textBody;
    assert.deepEqual([box.properties.vertical, box.properties.columns, box.properties.columnSpacing, box.properties.rightToLeftColumns],
      ['east-asian-vertical',2,30,true]);
    assert.equal(box.properties.verticalOverflow, 'clip');
    assert.equal(box.properties.horizontalOverflow, 'clip');
    assert.equal(box.paragraphs[0].text, '北岸観測記録');
    assert.equal(box.paragraphs[1].text, '南側連絡経路');
  } finally { session.close() }
});

test('native PPTX keeps authored CJK break choices and bidirectional run language metadata', () => {
  const session = open();
  try {
    const cjks = shape(session,1,'4').textBody.paragraphs;
    assert.deepEqual(cjks.map(paragraph => [paragraph.eastAsianLineBreak, paragraph.latinLineBreak, paragraph.hangingPunctuation,
      paragraph.runs[0].language]), [[true,true,false,'ja-JP'],[true,true,false,'zh-CN'],[true,true,false,'ko-KR']]);
    const bidi = shape(session,1,'5').textBody.paragraphs;
    assert.ok(bidi.every(paragraph => paragraph.rightToLeft && paragraph.runs[0].rightToLeft === true
      && paragraph.runs[1].rightToLeft === false && paragraph.runs[2].rightToLeft === true));
    assert.deepEqual(bidi[0].runs.map(run => [run.text,run.language]), [
      ['ممر الشمال ','ar-SA'],['A12-34','en-US'],[' بوابة التشغيل','ar-SA'],
    ]);
  } finally { session.close() }
});

test('PPTX-E161 PPTX-E163 PPTX-E164 writes text layout choices into native body properties and reopens', () => {
  const session = open();
  const original = readOoxmlArchive(data);
  const originalText = shape(session,2,'4').textBody.text;
  try {
    for (const bad of [
      { columns: 0 }, { columns: 17 }, { columnSpacing: -1 }, { rightToLeftColumns: 'true' },
      { overflow: 'none', fontScale: 65 }, { overflow: 'text-autofit', fontScale: 101 }, { vertical: 'sideways-lr' },
    ]) assert.throws(() => edit(session,2,'4',bad), /PPTX/u);
    assert.equal(session.state().dirty,false);
    assert.equal(edit(session,2,'4',{ overflow: 'text-autofit' }).changed,true);
    assert.equal(edit(session,2,'4',{ fontScale: 71.5, lineSpaceReduction: 8 }).changed,true);
    assert.equal(edit(session,2,'4',{ fontScale: 71.5 }).changed,false);
    assert.equal(edit(session,2,'5',{ overflow: 'shape-autofit' }).changed,true);
    assert.equal(edit(session,2,'5',{ overflow: 'none' }).changed,true);
    assert.equal(edit(session,2,'7',{ columns: 2, columnSpacing: 14.5, rightToLeftColumns: true }).changed,true);
    assert.equal(edit(session,2,'8',{ vertical: 'east-asian-vertical' }).changed,true);
    assert.equal(session.state().legacyFallbackCount,0);
    session.undo();
    assert.equal(shape(session,2,'8').textBody.properties.vertical,undefined);
    session.redo();
    assert.equal(shape(session,2,'8').textBody.properties.vertical,'east-asian-vertical');
    const written = session.serialize();
    const saved = readOoxmlArchive(written);
    for (const [part, content] of original) if (part !== 'ppt/slides/slide2.xml') assert.deepEqual(saved.get(part),content,part);
    const partName = 'ppt/slides/slide2.xml';
    const xml = new TextDecoder().decode(saved.get(partName));
    const root = parseOoxmlXml(xml,partName).children.find(child => child.kind === 'element');
    const child = (node, namespace, localName) => childOoxmlElements(node,namespace,localName)[0];
    const tree = child(child(root,prs,'cSld'),prs,'spTree');
    const shapes = childOoxmlElements(tree,prs,'sp');
    const layout = id => child(child(shapes.find(shape => getOoxmlAttribute(child(child(shape,prs,'nvSpPr'),prs,'cNvPr'),'','id') === id),prs,'txBody'),draw,'bodyPr');
    const attrs = node => Object.fromEntries(node.attributes.filter(attr => !attr.name.namespaceUri).map(attr => [attr.name.localName,attr.value]));
    const scale = child(layout('4'),draw,'normAutofit');
    assert.deepEqual(attrs(scale),{ fontScale:'71500', lnSpcReduction:'8000' });
    assert.equal(childOoxmlElements(layout('4'),draw,'noAutofit').length,0);
    assert.equal(childOoxmlElements(layout('5'),draw,'noAutofit').length,1);
    assert.equal(childOoxmlElements(layout('5'),draw,'normAutofit').length,0);
    assert.deepEqual([attrs(layout('7')).numCol, attrs(layout('7')).spcCol, attrs(layout('7')).rtlCol],
      ['2','184150','1']);
    assert.equal(attrs(layout('8')).vert,'eaVert');
    const reopened = open(written);
    try {
      assert.equal(reopened.state().dirty,false);
      assert.equal(shape(reopened,2,'4').textBody.text,originalText);
      assert.deepEqual([shape(reopened,2,'4').textBody.properties.overflow, shape(reopened,2,'4').textBody.properties.fontScale],
        ['text-autofit',71.5]);
      assert.equal(shape(reopened,2,'5').textBody.properties.overflow,'none');
      assert.equal(shape(reopened,2,'7').textBody.properties.columns,2);
      assert.equal(shape(reopened,2,'8').textBody.properties.vertical,'east-asian-vertical');
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-45-text-flow-native-reopened.pptx'),written);
  } finally { session.close() }
});
