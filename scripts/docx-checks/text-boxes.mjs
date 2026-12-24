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
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';

const checkFiles = documentCheck('docx', 'text-boxes');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const name = 'docx-71-spillway-textbox-dispatch.docx';
const input = readFileSync(join(checkFiles.root,
  '__echoink_document_fixtures__', 'docx', name));
const output = checkFiles.output;
const source = () => open(name, input);
const boxes = session => session.ast().word.blocks.flatMap(block =>
  (block.runs ?? []).map(run => run.image).filter(image => image?.box));
const byName = (session, title) => boxes(session).find(box => box.name === title);
const body = session => Buffer.from(session.readPart('word/document.xml')).toString();

test('DOCX-P248 reads a linked native text-box story and continuation sequence', () => {
  const session = source();
  const [first, continuation] = boxes(session);
  assert.deepEqual([first.box.story, first.box.sequence, continuation.box.story, continuation.box.sequence], [7, 0, 7, 1]);
  assert.equal(first.box.paragraphs.length, 5);
  assert.equal(first.box.paragraphs[0].runs[0].color, '#356567');
  assert.equal(continuation.box.continuation, true);
  assert.equal(continuation.box.paragraphs.length, 0);
  assert.deepEqual(session.serialize(), input);
});

test('DOCX-P249 reads actual box padding and rotated writing direction', () => {
  const session = source();
  const [first, , last] = boxes(session);
  assert.deepEqual(first.box.insets, { left: 15, right: 6, top: 5, bottom: 3 });
  assert.equal(last.box.direction, 'vert270');
  assert.equal(last.box.insets.left, 8);
  assert.deepEqual([first.width, first.height], [252, 55]);
});

function add(session, title, text) {
  const command = { kind: 'word.insertTextBox', name: title, text, width: 172, height: 45 };
  assert.ok(session.apply(command).changed);
  return byName(session, title).drawingId;
}

test('DOCX-E178 inserts and edits native WordprocessingDrawing text boxes', () => {
  const session = source();
  const drawingId = add(session, 'Receiver note', 'Initial release');
  assert.ok(session.apply({ kind: 'word.setTextBoxText', drawingId, text: 'Flow verified\nLog transferred' }).changed);
  const reopened = open(name, session.serialize());
  assert.deepEqual(byName(reopened, 'Receiver note').box.paragraphs.map(paragraph => paragraph.text),
    ['Flow verified', 'Log transferred']);
  assert.match(body(reopened), /name="Receiver note".*?<[\w.-]+:txbx><w:txbxContent>[\s\S]*?Flow verified/u);
  assert.deepEqual(reopened.readPart('word/styles.xml'), source().readPart('word/styles.xml'));
});
test('DOCX-E179 links two text boxes without duplicating or discarding story text', () => {
  const session = source();
  const sourceDrawingId = add(session, 'Start one', 'First entry\nSecond entry\nThird entry');
  const targetDrawingId = add(session, 'Continue one', '');
  assert.ok(session.apply({ kind: 'word.linkTextBoxes', drawingId: sourceDrawingId, targetDrawingId }).changed);
  const serialized = session.serialize();
  const reopened = open(name, serialized);
  const start = byName(reopened, 'Start one').box;
  const follow = byName(reopened, 'Continue one').box;
  assert.ok(Number.isSafeInteger(start.story) && start.story !== 7);
  assert.equal(start.story, follow.story);
  assert.equal(follow.sequence, 1);
  assert.deepEqual(start.paragraphs.map(paragraph => paragraph.text), ['First entry', 'Second entry', 'Third entry']);
  assert.equal(follow.paragraphs.length, 0);
  assert.equal((body(reopened).match(/Third entry/gu) ?? []).length, 1);
  assert.ok(session.undo());
  assert.equal(byName(session, 'Continue one').box.continuation, false);
  assert.ok(session.redo());
  assert.deepEqual(session.serialize(), serialized);
  writeFileSync(join(output, 'docx-71-textboxes-linked.docx'), serialized);
});

test('DOCX local text box presets preserve editable stories, shape geometry and RGB paint', () => {
  const session = source();
  const presets = ['rect','roundRect','ellipse','wedgeRoundRectCallout','hexagon','snip2DiagRect'];
  const insets={left:14,right:14,top:12,bottom:12};
  for (const [i, geometry] of presets.entries()) {
    const title='Preset '+geometry;
    const direction=i%2===0?'horz':'eaVert';
    assert.ok(session.apply({kind:'word.insertTextBox', name:title, text:'待核', width:174, height:96,
      insets, direction, geometry, fill:'#cef5dc', border:'21594b'}).changed);
    const {drawingId}=byName(session,title);
    assert.ok(session.apply({kind:'word.setTextBoxText', drawingId, text:'留档 '+i}).changed);
  }
  const reopened = open(name,session.serialize());
  for (const [i, geometry] of presets.entries()) {
    const drawing=byName(reopened,'Preset '+geometry);
    assert.equal(drawing.drawingKind,'text-box');
    const {box}=drawing;
    assert.equal(box.editable,true);
    assert.equal(box.paragraphs[0].text,'留档 '+i);
    assert.deepEqual([box.geometry,box.direction,box.fill,box.border,box.insets],
      [geometry,i%2===0?'horz':'eaVert','#CEF5DC','#21594B',insets]);
    if(geometry!=='rect') assert.ok(box.geometryDetail.paths[0].d.length>0);
  }
  assert.equal(reopened.state().format,'docx');
  assert.deepEqual(reopened.readPart('word/styles.xml'),source().readPart('word/styles.xml'));
});

test('DOCX text box presets reject unsupported geometry and malformed paint without mutation', () => {
  const session=source();
  const before=body(session);
  for(const extra of [{geometry:'line'},{geometry:'custom'},{fill:'#73F'},{border:123456},{border:'#7ADD9A80'}]){
    assert.throws(()=>session.apply({kind:'word.insertTextBox',name:'Invalid',text:'Test',...extra}),/text box (?:geometry|color)/u);
    assert.equal(body(session),before);
  }
});

test('DOCX independent text frames resolve paragraph, character and direct formats without materializing inherited values', () => {
  const filename = 'docx-90-spillway-separate-stories.docx';
  const raw = readFileSync(join(checkFiles.fixtures,filename));
  const source = unzipSync(raw);
  const main = 'word/document.xml', styles = 'word/styles.xml';
  const original = strFromU8(source[main]);
  const tx = s => byName(s,'Radio dispatch text box');
  const first = s => tx(s).box.paragraphs[0];
  const story = s => tx(s).box.paragraphs.map(p => p.text);
  const doc = open(filename,raw);
  try {
    assert.deepEqual(doc.serialize(),raw);
    const p = first(doc);
    assert.deepEqual(p.directParagraphFormat,{});
    assert.equal(p.paragraphFormat.spaceAfter,10);
    assert.equal(p.paragraphFormat.lineSpacing,1.15);
    assert.equal(p.paragraphFormat.lineRule,'auto');
    assert.equal(p.runs[0].fontSize,13);
    assert.equal(p.runs[0].fontFamily,'Arial');
    assert.deepEqual(p.runs[0].directFormat,{});
    assert.deepEqual(tx(doc).box.insets,{left:7.2,right:7.2,top:3.6,bottom:3.6});
    assert.deepEqual([tx(doc).width,tx(doc).height],[172,35]);
    const before = doc.ast();
    assert.ok(doc.apply({kind:'word.editTextBoxParagraph',drawingId:tx(doc).drawingId,
      paragraphIndex:0,startOffset:12,endOffset:12,split:true,text:''}).changed);
    const after = doc.ast();
    assert.deepEqual(story(doc),['Independent ','radio dispatch.']);
    assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
    assert.ok(doc.redo());assert.strictEqual(doc.ast(),after);
    const bytes = doc.save(), archived = unzipSync(bytes);
    for (const [key,value] of Object.entries(source)) if (key !== main && !key.endsWith('/')) {
      assert.deepEqual(archived[key],value,key);
    }
    const xml = strFromU8(archived[main]);
    const inner = xml.match(/<w:txbxContent>([\s\S]+?)<\/w:txbxContent>/u)[1];
    assert.doesNotMatch(inner,/<w:(?:sz|spacing|rFonts)\b/u);
    assert.equal(xml.slice(xml.indexOf('<wp:inline'),xml.indexOf('<w:txbxContent>')),
      original.slice(original.indexOf('<wp:inline'),original.indexOf('<w:txbxContent>')));
    const cold = open(filename,bytes);
    try { assert.deepEqual(tx(cold).box,tx(doc).box); } finally { cold.close(); }
  } finally { doc.close(); }

  const style = '<w:style w:type="paragraph" w:styleId="LabelBase"><w:basedOn w:val="Normal"/>' +
    '<w:pPr><w:spacing w:after="140"/></w:pPr><w:rPr><w:sz w:val="32"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Label"><w:basedOn w:val="LabelBase"/></w:style>' +
    '<w:style w:type="character" w:styleId="Tag"><w:rPr><w:i/><w:sz w:val="24"/></w:rPr></w:style>';
  const extension = '<a:extLst><a:ext uri="urn:frame-note"><n:data xmlns:n="urn:annotation" key="4">opaque</n:data></a:ext></a:extLst>';
  const derived = zipSync({...source,
    [styles]:strToU8(strFromU8(source[styles]).replace('</w:styles>',style+'</w:styles>')),
    [main]:strToU8(original.replace('</wps:spPr>',extension + '</wps:spPr>').replace('<w:r><w:t>Independent radio dispatch.</w:t></w:r>',
      '<w:pPr><w:pStyle w:val="Label"/><w:spacing w:line="360" w:lineRule="exact"/></w:pPr>' +
      '<w:r><w:t>Independent</w:t></w:r><w:r><w:rPr><w:rStyle w:val="Tag"/></w:rPr><w:t>radio</w:t></w:r>' +
      '<w:r><w:rPr><w:rStyle w:val="Tag"/><w:i w:val="0"/><w:sz w:val="20"/></w:rPr><w:t>dispatch.</w:t></w:r>'))
  });
  const named = open(filename,derived);
  try {
    const {runs,paragraphFormat:p,directParagraphFormat:q} = first(named);
    assert.deepEqual([p.spaceAfter,p.lineRule,p.lineSpacing,q.spaceAfter],[7,'exact',18,undefined]);
    assert.deepEqual(runs.map(r=>[r.fontSize,!!r.italic,r.fontFamily]),[[16,false,'Arial'],[12,true,'Arial'],[10,false,'Arial']]);
    assert.deepEqual(runs.map(r=>r.directFormat.fontSize),[undefined,undefined,10]);
    assert.deepEqual(named.serialize(),Buffer.from(derived));
    assert.ok(named.apply({kind:'word.editTextBoxParagraph',drawingId:tx(named).drawingId,
      paragraphIndex:0,startOffset:0,endOffset:1,text:'A'}).changed);
    const saved = named.save();
    const zipped = unzipSync(saved);
    assert.deepEqual(zipped[styles],unzipSync(derived)[styles]);
    assert.ok(strFromU8(zipped[main]).includes(extension));
    const cold = open(filename,saved);
    try {
      assert.equal(first(cold).text,'Andependentradiodispatch.');
      assert.deepEqual(tx(cold).box,tx(named).box);
    } finally { cold.close(); }
  } finally { named.close(); }
});
