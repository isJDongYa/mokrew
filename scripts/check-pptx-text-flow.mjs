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

const name = 'pptx-45-native-text-flow-and-fit.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-text-flow');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readPptxAgentView } = await load('growth.document.pptx/dist/engine/pptxRuntime/ast/agentView.js');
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

test('PPTX-P167 distinguishes the three authored DrawingML autofit strategies in the text AST', () => {
  const session = open();
  try {
    const properties = ['4','5','6'].map(id => shape(session,2,id).textBody.properties);
    assert.deepEqual(properties.map(layout => layout.overflow), ['none','text-autofit','shape-autofit']);
    assert.equal(properties[1].fontScale,80);
    assert.deepEqual(readPptxAgentView(session.ast(), { scope: 'text', page: 2, shapeId: '5' }).pptx.properties, properties[1]);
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

test('PPTX-E161 PPTX-E163 PPTX-E164 edits live text layout AST and compiles only the changed slide', () => {
  const session = open();
  const original = readOoxmlArchive(data);
  const originalText = shape(session,2,'4').textBody.text;
  const initial = session.ast();
  const paragraphSnapshot = shape(session,2,'4').textBody.paragraphs;
  const otherBoxes = initial.textBodiesBySlide[initial.presentation.slides[1].id].boxes;
  try {
    for (const bad of [
      { columns: 0 }, { columns: 17 }, { columnSpacing: -1 }, { rightToLeftColumns: 'true' },
      { overflow: 'none', fontScale: 65 }, { overflow: 'text-autofit', fontScale: 101 }, { vertical: 'sideways-lr' },
    ]) assert.throws(() => edit(session,2,'4',bad), /PPTX/u);
    assert.equal(session.state().dirty,false);
    const fit = edit(session,2,'4',{ overflow: 'text-autofit' });
    assert.deepEqual(fit.changedParts, ['ppt/slides/slide2.xml']);
    assert.equal(fit.structuralChanges[0].property, 'textBody.properties');
    assert.equal(fit.structuralChanges[0].after.overflow, 'text-autofit');
    assert.equal(edit(session,2,'4',{ fontScale: 71.5, lineSpaceReduction: 8 }).changed,true);
    assert.strictEqual(session.ast().source, initial.source);
    assert.strictEqual(session.ast().presentation.slides[0], initial.presentation.slides[0]);
    assert.strictEqual(shape(session,2,'4').textBody.paragraphs, paragraphSnapshot);
    assert.strictEqual(session.ast().textBodiesBySlide[initial.presentation.slides[1].id].boxes['8'], otherBoxes['8']);
    assert.ok(Object.isFrozen(session.ast().textBodiesBySlide[initial.presentation.slides[1].id].boxes['4'].syntax));
    assert.equal(edit(session,2,'4',{ fontScale: 71.5 }).changed,false);
    assert.equal(edit(session,2,'5',{ overflow: 'shape-autofit' }).changed,true);
    assert.equal(edit(session,2,'5',{ overflow: 'none' }).changed,true);
    assert.equal(edit(session,2,'7',{ columns: 2, columnSpacing: 14.5, rightToLeftColumns: true }).changed,true);
    assert.equal(edit(session,2,'8',{ vertical: 'east-asian-vertical' }).changed,true);
    assert.deepEqual(readFileSync(path), data);
    assert.equal(session.preview().presentation.slides[1].elements.find(item => item.id === '8').textBody.properties.vertical,
      'east-asian-vertical');
    const selection = readPptxAgentView(session.ast(), { scope: 'text', page: 2, shapeId: '7', limit: 2 }).pptx;
    assert.equal(selection.properties.columns, 2);
    assert.equal(selection.properties.columnSpacing, 14.5);
    assert.equal(selection.properties.rightToLeftColumns, true);
    assert.equal(selection.paragraphs.items.length, 2);
    const noChange = session.ast();
    const revision = session.state().revision;
    assert.equal(edit(session,2,'7',{ columns: 2, columnSpacing: 14.5, rightToLeftColumns: true }).changed,false);
    assert.strictEqual(session.ast(), noChange);
    assert.equal(session.state().revision, revision);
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

test('PPTX-E504 PPTX-E505 compose a native text range with replacement, layout and undo in one session', async () => {
  const session = open();
  try {
    const original = session.ast();
    const schema = await session.validateSchema({});
    const initialIssues = new Set(schema.issues.map(({ part, detail, xpath }) => JSON.stringify([part, detail, xpath])));
    const slide = original.presentation.slides[1];
    const shapeId = '8';
    const commands = [
      { kind: 'presentation.setShapeText', slideId: slide.id, shapeId, paragraphs: [{ runs: [{ text: 'Port status' }] }] },
      { kind: 'presentation.formatTextRange', slideId: slide.id, shapeId, range: { start: 0, end: 4 }, style: { bold: true } },
      { kind: 'presentation.setTextBoxProperties', slideId: slide.id, shapeId, properties: { columns: 2, columnSpacing: 12 } },
      { kind: 'presentation.replaceText', slideId: slide.id, search: 'status', replacement: 'ready' },
      { kind: 'presentation.setParagraphProperties', slideId: slide.id, shapeId, properties: { alignment: 'right' } },
    ];
    const apply = nested => session.apply({ kind: 'document.batch', commands: nested });
    assert.throws(() => apply([...commands, { ...commands[2], properties: { columns: 0 } }]), /columns/u);
    assert.strictEqual(session.ast(), original);
    assert.deepEqual(session.serialize(), data);
    const receipt = apply(commands);
    assert.equal(receipt.changed, true);
    assert.strictEqual(session.ast().source, original.source);
    const edited = shape(session,2,shapeId).textBody;
    assert.equal(edited.text, 'Port ready');
    assert.deepEqual(edited.paragraphs[0].runs.map(run => [run.text, run.bold]), [['Port', true], [' ready', undefined]]);
    assert.equal(edited.properties.columns, 2);
    assert.equal(edited.paragraphs[0].alignment, 'right');
    const editedSchema = await session.validateSchema({});
    const introduced = editedSchema.issues.filter(({ part, detail, xpath }) => !initialIssues.has(JSON.stringify([part, detail, xpath])));
    assert.deepEqual(introduced, [], 'existing compatibility diagnostics are preserved without adding a schema error');
    const bytes = session.serialize();
    const restored = open(bytes);
    try { assert.deepEqual(shape(restored,2,shapeId).textBody, edited); }
    finally { restored.close(); }
    assert.ok(session.undo());
    assert.strictEqual(session.ast(), original);
    assert.ok(session.redo());
    assert.strictEqual(shape(session,2,shapeId).textBody, edited);
    assert.deepEqual(readFileSync(path), data);
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-45-mixed-text-transaction-reopened.pptx'),bytes);
  } finally { session.close() }
});

test('PPTX shaped text reads UTF-8 cluster boundaries and rejects incomplete backend runs', async () => {
  const { visualPositions } = await load('growth.document.pptx/dist/engine/pptxRuntime/render/shapedText.js');
  const line = { x:2, rtl:true, pieces:[{ text:'你', width:12 }, { text:'A', width:8 }] };
  const run = { family:'Test', x:[0,8], clusters:[3,0], glyphs:[7,8] };
  const positions = raw => {
    let depth = 0;
    const ctx = { save() { depth++ }, restore() { depth-- }, __debugTextLine() { return raw } };
    const result = visualPositions(ctx,line);
    assert.equal(depth,0);
    return result;
  };
  const response = item => JSON.stringify({ width:20, runs:[item] });
  assert.deepEqual(positions(response(run)),[10,2]);
  for (const invalid of [null, {}, { ...run, x:[0] }, { ...run, x:[0,'8'] },
    { ...run, clusters:[1,0] }, { ...run, glyphs:[7,0] }]) {
    assert.equal(positions(response(invalid)),undefined);
  }
  assert.equal(positions('{'),undefined);
});
