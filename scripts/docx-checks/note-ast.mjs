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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { strToU8, unzipSync, zipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'note-ast');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { createDocxDocumentSession } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtureRoot = checkFiles.root;
const output = checkFiles.output;
const file = name => join(fixtureRoot, '__echoink_document_fixtures__', 'docx', name);
const open = name => createDocxDocumentSession(name, readFileSync(file(name)));
const raw = bytes => Buffer.from(bytes).toString('utf8');
const nodes = element => element.children.flatMap(child => child.kind === 'element' ? [child, ...nodes(child)] : []);
const attribute = (element, name) => element.attributes.find(item => item.name.localName === name)?.value;

function witness(name, bytes) {

  writeFileSync(join(output, name), bytes);
}

function noteMarker(word, paragraphId, type, id, offset) {
  const paragraph = word.blocks.find(block => block.id === paragraphId);
  const index = paragraph.runs.findIndex(run => run.noteReference?.noteType === type && run.noteReference.noteId === id);
  assert.ok(index >= 0, type + ':' + id);
  assert.equal(paragraph.runs.slice(0, index).reduce((end, run) => end + run.text.length, 0), offset);
  return paragraph;
}

function assertChangedParts(ast, expected) {
  assert.deepEqual(ast.xmlParts.filter(part => part.modified).map(part => part.path).sort(), [...expected].sort());
}

test('D008 normal note zero survives alternate renumbering, editing and deletion', () => {
  const name = 'docx-01-operations-handbook.docx';
  const original = readFileSync(file(name));
  const entries = unzipSync(original);
  // Reproduce the three IDs for the alternate note numbering scheme.
  const notes = 'word/footnotes.xml', doc = 'word/document.xml';
  entries[doc] = strToU8(raw(entries[doc]).replace('<w:footnoteReference w:id="1"', '<w:footnoteReference w:id="0"'));
  entries[notes] = strToU8(raw(entries[notes])
    .replace('w:type="separator" w:id="-1"', 'w:type="separator" w:id="2"')
    .replace('w:type="continuationSeparator" w:id="0"', 'w:type="continuationSeparator" w:id="3"')
    .replace('<w:footnote w:id="1"', '<w:footnote w:id="0"'));
  const sample = process.env.MOKREW_DOCX_EXTERNAL_NOTE ? readFileSync(process.env.MOKREW_DOCX_EXTERNAL_NOTE) : zipSync(entries);
  const session = createDocxDocumentSession(name,sample);
  const originalText = open(name).ast().word.footnotes[0].text.trim();
  function verify(source,text) {
    const { footnotes, noteSpecialStories, blocks } = source.ast().word;
    assert.deepEqual(footnotes.map(n=>[n.id,n.text.trim()]),[['0',text]]);
    assert.deepEqual(noteSpecialStories.filter(n=>n.noteType==='footnote').map(n=>n.id).sort(),['2','3']);
    const ref = blocks.find(b=>b.id===footnotes[0].paragraphId);
    assert.ok(ref.runs.some(run=>run.noteReference?.noteId==='0'));
    const detail = source.read({scope:'paragraph',id:ref.id}).word;
    assert.ok(detail.objects.some(obj=>obj.noteReference?.noteId==='0'));
  }
  verify(session,originalText);
  const target = {noteType:'footnote',noteId:'0'};
  const text = 'Gauge calibration completed.';
  for (const noteId of ['2','3']) assert.throws(()=>session.apply({kind:'word.updateNote',...target,noteId,text}));
  session.apply({kind:'word.updateNote',...target,text});
  verify(session,text);
  assert.ok(session.undo());
  verify(session,originalText);
  assert.ok(session.redo());
  verify(session,text);
  const edited = session.serialize();
  verify(createDocxDocumentSession(name,edited),text);
  assert.deepEqual(unzipSync(edited)[doc],unzipSync(sample)[doc]);
  session.apply({kind:'word.deleteNote',...target});
  const removed = createDocxDocumentSession(name,session.serialize()).ast().word;
  assert.deepEqual(removed.footnotes,[]);
  assert.ok(!removed.blocks.some(b=>b.runs?.some(r=>r.noteReference?.noteType==='footnote')));
  assert.ok(session.undo());
  verify(session,text);
  assert.deepEqual(readFileSync(file(name)),original);
  witness('docx-zero-note-edited.docx',edited);
});

test('DOCX native note transaction edits linked custom footnote and endnote parts and their settings snapshot', async () => {
  const name = 'docx-90-spillway-separate-stories.docx';
  const session = open(name);
  const footnotes = 'word/annotations/field-notes.xml';
  const endnotes = 'word/notes/closing-record.xml';
  const settings = 'word/settings.xml';
  const source = unzipSync(readFileSync(file(name)));
  const original = session.ast();
  const paragraph = original.word.blocks.find(block => block.id === 'word:para:00009002');
  assert.ok(paragraph?.text.length >= 8);
  assert.equal(original.word.footnotes[0].id, '9');
  assert.equal(original.word.endnotes[0].id, '11');
  const commands = [
    { kind: 'word.insertNote', paragraphId: paragraph.id, offset: 2, noteType: 'footnote', text: 'Record leaf calibration.' },
    { kind: 'word.insertNote', paragraphId: paragraph.id, offset: 5, noteType: 'footnote', text: 'Removed draft note.' },
    { kind: 'word.insertNote', paragraphId: paragraph.id, offset: 8, noteType: 'endnote', text: 'Archived calibration memorandum.' },
    { kind: 'word.updateNote', noteType: 'footnote', noteId: '10', text: 'Record the approved leaf calibration.' },
    { kind: 'word.updateNoteSpecialStory', noteType: 'footnote', storyKind: 'continuation-separator', text: 'Calibrations continued' },
    { kind: 'word.updateNoteSpecialStory', noteType: 'endnote', storyKind: 'continuation-notice', text: 'Archive continues' },
    { kind: 'word.deleteNote', noteType: 'footnote', noteId: '11' },
  ];
  const expectedParts = [original.mainPart.path, footnotes, endnotes, settings].sort();
  const changed = session.apply({ kind: 'document.batch', commands });
  assert.deepEqual([...changed.changedParts].sort(), expectedParts);
  const savedAst = session.ast();
  assertChangedParts(savedAst, expectedParts);
  assert.ok(Object.isFrozen(savedAst) && Object.isFrozen(savedAst.xmlParts));
  assert.ok(savedAst.xmlParts.filter(part => part.modified).every(part => Object.isFrozen(part.tree)));

  const verify = doc => {
    const { word } = doc.preview();
    assert.deepEqual(word.footnotes.map(note => note.id), ['9', '10']);
    assert.deepEqual(word.endnotes.map(note => note.id), ['11', '12']);
    assert.equal(word.footnotes[0].text, original.word.footnotes[0].text);
    assert.equal(word.footnotes[1].text, commands[3].text);
    assert.equal(word.endnotes[0].text, original.word.endnotes[0].text);
    assert.equal(word.endnotes[1].text, commands[2].text);
    assert.equal(noteMarker(word, paragraph.id, 'footnote', '10', 2).text, paragraph.text);
    assert.equal(noteMarker(word, paragraph.id, 'endnote', '12', 8).text, paragraph.text);
    for (const [kind, partPath, id] of [['footnote', footnotes, '10'], ['endnote', endnotes, '12']]) {
      assert.ok(word.stories.some(story => story.kind === kind && story.partPath === partPath
        && story.anchorParagraphId === paragraph.id && story.id.endsWith(':' + id)));
    }
    assert.ok(word.noteSpecialStories.some(note => note.kind === 'continuation-separator' && note.text === 'Calibrations continued'));
    assert.ok(word.noteSpecialStories.some(note => note.kind === 'continuation-notice' && note.text === 'Archive continues'));
    assert.ok(!word.blocks.find(block => block.id === paragraph.id).runs
      .some(run => run.noteReference?.noteType === 'footnote' && run.noteReference.noteId === '11'));
  };
  verify(session);
  const settingsNodes = savedAst.xmlParts.find(part => part.path === settings).tree.children.find(node => node.kind === 'element').children
    .filter(node => node.kind === 'element');
  assert.deepEqual(settingsNodes.filter(node => ['footnotePr', 'endnotePr', 'compat'].includes(node.name.localName))
    .map(node => node.name.localName), ['footnotePr', 'endnotePr', 'compat']);
  const saved = session.serialize();
  const parts = unzipSync(saved);
  const compiled = unzipSync(compileDocxArchive(savedAst, new Map(Object.entries(source))));
  assert.deepEqual(compiled, parts);
  assert.deepEqual(Object.keys(parts).filter(path => !Buffer.from(parts[path]).equals(Buffer.from(source[path]))).sort(), expectedParts);
  assert.doesNotMatch(raw(parts[footnotes]), /Removed draft note/u);
  assert.doesNotMatch(raw(parts[original.mainPart.path]), /footnoteReference[^>]+w:id="11"/u);
  const reopened = createDocxDocumentSession(name, saved);
  verify(reopened);
  assert.deepEqual((await reopened.validateSchema()).issues, (await open(name).validateSchema()).issues);
  assert.ok(session.undo());
  assert.deepEqual(session.serialize(), readFileSync(file(name)));
  assert.ok(session.redo());
  verify(session);
  witness('docx-90-native-note-transaction.docx', saved);
});

test('DOCX converts a footnote across AST parts, retains its external link and extension, and reopens with intact adjacent notes', async () => {
  const name = 'docx-52-caption-note-register.docx';
  const session = open(name);
  const original = session.ast();
  const partPath = 'word/endnotes.xml';
  const expectedParts = [original.mainPart.path, 'word/footnotes.xml', partPath, 'word/_rels/endnotes.xml.rels'];
  session.apply({ kind: 'word.convertFootnoteToEndnote', noteId: '7' });
  assertChangedParts(session.ast(), expectedParts);
  const verify = doc => {
    const { word } = doc.preview();
    assert.deepEqual(word.footnotes.map(note => note.id), ['8']);
    assert.deepEqual(word.endnotes.map(note => note.id), ['7', '8']);
    assert.equal(word.endnotes[0].text, original.word.endnotes[0].text);
    const converted = word.endnotes[1];
    assert.match(converted.text, /Quality assurance excerpt/u);
    assert.equal(converted.paragraphId, original.word.footnotes[0].paragraphId);
    const rels = doc.ast().container.relationshipSets.find(set => set.sourcePart === partPath);
    assert.ok(rels.relationships.some(relation => relation.targetMode === 'External' && relation.target === 'https://example.org/inspection-note'));
    const endnotesTree = doc.ast().xmlParts.find(part => part.path === partPath).tree;
    const native = nodes(endnotesTree).find(node => node.name.localName === 'endnote' && attribute(node, 'id') === '8');
    const content = nodes(native);
    assert.ok(content.some(node => node.name.localName === 'endnoteRef'));
    assert.ok(content.some(node => node.name.localName === 'p' && attribute(node, 'ledger') === 'QA-21'));
    assert.ok(content.some(node => node.name.localName === 'pStyle' && attribute(node, 'val') === 'EndnoteText'));
  };
  verify(session);
  const saved = session.serialize();
  const reopened = createDocxDocumentSession(name, saved);
  verify(reopened);
  assert.deepEqual((await reopened.validateSchema()).issues, (await open(name).validateSchema()).issues);
  witness('docx-52-native-note-conversion.docx', saved);
});

test('DOCX creates valid Strict note parts and unifies package changes with the native body snapshot', async () => {
  const name = 'docx-37-canal-service-notice-strict.docx';
  const session = open(name);
  const original = session.ast();
  assert.equal(original.word.documentFamily, 'strict');
  const paragraph = original.word.blocks.find(block => block.type === 'paragraph' && block.text.length >= 7);
  const foot = { kind: 'word.insertNote', paragraphId: paragraph.id, offset: 2, noteType: 'footnote', text: 'Calibrated at the upstream gate.' };
  const end = { kind: 'word.insertNote', paragraphId: paragraph.id, offset: 6, noteType: 'endnote', text: 'The certificate is on record.' };
  assert.throws(() => session.apply({ kind: 'document.batch', commands: [foot, { ...end, offset: -1 }] }), /note offset|offset/u);
  assert.strictEqual(session.ast(), original);
  session.apply({ kind: 'document.batch', commands: [foot, end] });
  assertChangedParts(session.ast(), ['[Content_Types].xml', '_rels/brief.xml.rels', 'brief.xml', 'footnotes.xml', 'endnotes.xml', 'settings.xml']);
  const saved = session.serialize();
  const parts = unzipSync(saved);
  const rels = raw(parts['_rels/brief.xml.rels']);
  for (const role of ['footnotes', 'endnotes', 'settings']) {
    assert.ok(rels.includes(`Type="http://purl.oclc.org/ooxml/officeDocument/relationships/${role}" Target="${role}.xml"`));
  }
  const reopened = createDocxDocumentSession(name, saved);
  const { word } = reopened.preview();
  noteMarker(word, paragraph.id, 'footnote', '1', 2);
  noteMarker(word, paragraph.id, 'endnote', '1', 6);
  assert.equal(word.footnotes[0].text, foot.text);
  assert.equal(word.endnotes[0].text, end.text);
  assert.deepEqual((await reopened.validateSchema()).issues, []);
  witness('docx-37-strict-new-note-parts.docx', saved);
});

test('WM-22 moving ordinary references and visible custom marks keeps each original story, resource and diagnostic', async () => {
  const name = 'docx-90-spillway-separate-stories.docx';
  const parts = unzipSync(readFileSync(file(name)));
  const png = unzipSync(readFileSync(file('docx-23-valve-marker-pictures.docx')));
  const original = open(name);
  const issues = (await original.validateSchema()).issues;
  original.close();
  const foot = 'word/annotations/field-notes.xml', end = 'word/notes/closing-record.xml';
  const storyPaths = {footnote:foot,endnote:end};
  const diagnostics = issues.filter(issue=>[foot,end].includes(issue.part));
  assert.deepEqual(diagnostics.map(issue=>issue.part).sort(),[foot,end].sort());
  for(const issue of diagnostics)assert.match(issue.detail,/paraId.*not allowed/u);
  for(const [part,id] of [[foot,'00009031'],[end,'00009032']])
    assert.ok(raw(parts[part]).includes('w14:paraId="'+id+'"'));
  const relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const inline = raw(png['word/document.xml']).match(/<w:drawing>[\s\S]*?<\/w:drawing>/u)[0];
  const picture = 'word/media/note-image.png';
  const rels = 'word/annotations/_rels/field-notes.xml.rels';
  parts[picture] = png['word/media/image1.png'];
  parts['[Content_Types].xml'] = strToU8(raw(parts['[Content_Types].xml']).replace('</Types>',
    '<Override PartName="/'+picture+'" ContentType="image/png"/></Types>'));
  parts[foot] = strToU8(raw(parts[foot]).replace('<w:footnotes ',
    '<w:footnotes xmlns:r="'+relation+'" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ')
    .replace('before use.</w:t></w:r>', 'before use.</w:t></w:r><w:r>'+inline+'</w:r>'));
  parts[rels] = strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="rId9" Type="'+relation+'/image" Target="../media/note-image.png"/></Relationships>');
  const s = createDocxDocumentSession(name,zipSync(parts));
  const first = 'word:para:00009002', middle = 'word:para:00009005', anchor = 'word:para:00009007';
  const kinds = ['footnote','endnote'];
  const change = (noteType,noteId,paragraphId,offset) => ({kind:'word.updateNote',noteType,noteId,moveTo:{paragraphId,offset}});
  const prepare = [];
  for (const noteType of kinds) {
    prepare.push({kind:'word.insertNote',noteType,paragraphId:first,offset:2,customMark:noteType==='footnote'?'※':'†',
      brackets:noteType==='endnote',text:'Check '+noteType});
    for (const storyKind of ['continuation-separator','continuation-notice'])
      prepare.push({kind:'word.updateNoteSpecialStory',noteType,storyKind,text:noteType+' '+storyKind});
  }
  s.apply({kind:'document.batch',commands:prepare});
  const prior = s.serialize();
  const baseline = unzipSync(prior);
  const reserved = word => word.noteSpecialStories.map(({kind,id,noteType,text})=>({kind,id,noteType,text}));
  const stories = reserved(s.ast().word);
  for(const type of kinds)assert.deepEqual(stories.filter(story=>story.noteType===type).map(story=>story.kind).sort(),
    ['continuation-notice','continuation-separator','separator']);
  const observations = [];
  const check = (doc, expected) => {
    const {word}=doc.ast();
    assert.deepEqual(reserved(word),stories);
    for(const [noteType,id,paragraphId,mark] of expected){
      const part=storyPaths[noteType];
      const notes=word[noteType+'s'].filter(note=>note.id===id);
      assert.equal(notes.length,1);
      assert.equal(notes[0].paragraphId,paragraphId);
      assert.equal(doc.preview().word.stories.filter(story=>story.kind===noteType && story.partPath===part && story.id.endsWith(':'+id)
        && story.anchorParagraphId===paragraphId).length,1);
      const anchors=word.blocks.flatMap(p=>(p.runs??[]).filter(r=>r.noteReference?.noteType===noteType && r.noteReference.noteId===id)
        .map(r=>[p.id,r.noteReference.customMark]));
      assert.deepEqual(anchors,[[paragraphId,mark]]);
      if(mark)assert.equal(notes[0].text,mark+'Check '+noteType);
    }
    const image=word.footnotes.find(note=>note.id==='9').blocks[0].runs.find(run=>run.image)?.image;
    assert.equal(image?.resourceId,picture);
    assert.deepEqual(doc.readPreviewResource(picture).bytes,Buffer.from(parts[picture]));
    assert.deepEqual(doc.readPart(rels),Buffer.from(parts[rels]));
  };
  const before=[['footnote','9',anchor],['endnote','11',anchor],['footnote','10',first,'※'],['endnote','12',first,'[†]']];
  const after=[['footnote','9',first],['endnote','11',first],['footnote','10',middle,'※'],['endnote','12',middle,'[†]']];
  check(s,before);
  assert.throws(()=>s.apply(change('footnote','9',first,3)),/inside a note mark/u);
  check(s,before);
  const changes=s.apply({kind:'document.batch',commands:[
    change('endnote','12',middle,6),change('footnote','10',middle,2),
    change('footnote','9',first,1),change('endnote','11',first,5),
  ]});
  assert.deepEqual(changes.changedParts,['word/document.xml']);
  check(s,after);
  const p=()=>s.ast().word.blocks.find(block=>block.id===middle);
  const length=p().text.length;
  s.apply(change('endnote','12',middle,length));
  assert.ok(p().text.endsWith('[†]'));
  s.apply(change('endnote','12',middle,0));
  assert.ok(p().text.startsWith('[†]'));
  check(s,after);
  for(let i=0;i<3;i++)assert.ok(s.undo());
  check(s,before);
  assert.deepEqual(s.serialize(),prior);
  for(let i=0;i<3;i++)assert.ok(s.redo());
  check(s,after);
  const saved=s.serialize(), next=unzipSync(saved);
  const modified=Object.keys(next).filter(path=>!Buffer.from(next[path]).equals(Buffer.from(baseline[path])));
  assert.deepEqual(modified,['word/document.xml']);
  assert.deepEqual(Object.keys(next).sort(),Object.keys(baseline).sort());
  const cold=createDocxDocumentSession(name,saved);
  check(cold,after);
  const reopened=(await cold.validateSchema()).issues;
  assert.deepEqual(reopened,issues);
  for(const [noteType,id,paragraphId,mark] of after) {
    const p=cold.ast().word.blocks.find(block=>block.id===paragraphId);
    const i=p.runs.findIndex(r=>r.noteReference?.noteType===noteType && r.noteReference.noteId===id);
    const offset=p.runs.slice(0,i).reduce((sum,run)=>sum+run.text.length,0);
    observations.push({noteType,id,paragraphId,mark,offset});
  }
  witness('WM-22.json',JSON.stringify({name,diagnostics,stories,resources:[rels,picture],before,observations,
    modified,undo:3,redo:3,diagnosticsUnchanged:true},null,2)+'\n');
  witness('WM-22-moved.docx',saved);
  cold.close();
  s.close();
});
