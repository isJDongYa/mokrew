import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { wordStatistics } from '../dist/tree/node_modules/@mokrew/document/dist/docx/word-statistics.js';
import { generatedIndex, referenceEntryFixtures, referenceResults } from './docx-reference-entry-cases.mjs';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const fixtureRoot = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const savedRoot = process.argv[3] && resolve(process.argv[3]);
const [path] = referenceEntryFixtures;
const bytes = readFileSync(join(fixtureRoot, '__echoink_document_fixtures__', 'docx', path));
const original = unzipSync(bytes);

function paragraph(session, prefix) {
  const result = session.ast().word.blocks.find(block => block.text?.startsWith(prefix));
  assert.ok(result, prefix);
  return result;
}
function field(session, prefix, opcode) {
  const block = paragraph(session, prefix);
  const result = session.ast().word.fields.find(field => field.paragraphId === block.id && (!opcode || field.instruction.startsWith(opcode)));
  assert.ok(result, prefix);
  const projected = session.preview().word.blocks.find(block => block.id === result.paragraphId);
  const painted = projected.runs.filter(run => run.fieldId === result.id).map(run => run.text).join('');
  return { ...result, painted };
}
function pagination(session) {
  let page = 1;
  const paragraphs = {};
  for (const block of session.ast().word.blocks) {
    if (block.type === 'paragraph') {
      paragraphs[block.id] = { label: String(page), section: 1, sectionPages: 3, physical: page };
      if (block.runs?.some(run => run.break?.kind === 'page')) page++;
    } else if (block.type === 'break' && block.kind === 'page') page++;
  }
  assert.ok(paragraphs[paragraph(session, 'Canal permissions').id]);
  assert.equal(paragraphs[paragraph(session, 'Floodgate protocols').id].label, '2');
  assert.equal(paragraphs[paragraph(session, 'Reference registers').id].label, '3');
  return { count: 3, paragraphs };
}
function verifyUnchanged(saved) {
  const edited = unzipSync(saved);
  assert.deepEqual(Object.keys(edited).sort(), Object.keys(original).sort());
  for (const name of Object.keys(original).filter(name => name !== 'word/document.xml')) assert.deepEqual(edited[name], original[name], name);
  return Buffer.from(edited['word/document.xml']).toString();
}

test('DOCX-V092 XE reads index types, subentries, cross-references and bookmarked range without painting marker text', () => {
  const session = open(path, bytes);
  const { referenceEntry, result, painted } = field(session, 'Gauge calibration', 'XE');
  assert.deepEqual(referenceEntry.entry, ['Gauge', 'Calibration']);
  assert.equal(field(session, 'Alternative wording', 'XE').referenceEntry.crossReference, 'See Inspection');
  assert.equal(field(session, 'Keep the permit application', 'XE').referenceEntry.bookmark, 'PermitRange');
  assert.equal(result, '');
  assert.equal(painted, '');
});

test('DOCX-V082 TA ties short and long citations to classifications without emitting standalone result text', () => {
  const session = open(path, bytes);
  const long = field(session, 'The commission charter', 'TA');
  const short = field(session, 'The Commission Charter', 'TA');
  assert.equal(long.referenceEntry.long, 'Canal Commission Charter (2018)');
  assert.equal(short.referenceEntry.short, long.referenceEntry.short);
  assert.equal(long.referenceEntry.category, 2);
  assert.equal(short.referenceEntry.category, 2);
  assert.equal(short.painted, '');
});

test('DOCX-V083 TC preserves the entry type, indentation level and omitted page number in the native field', () => {
  const session = open(path, bytes);
  const entry = field(session, 'Use the marked inspection', 'TC');
  assert.deepEqual(entry.referenceEntry, { kind: 'contents', text: 'Inspection route', identifier: 'p', level: 2, omitPage: true });
  assert.equal(entry.painted, '');
});

for (const [id, label, opcode] of [['V049', 'Subject index', 'INDEX'], ['V087', 'Authority register', 'TOA'], ['V088', 'Training contents', 'TOC']]) {
  test('DOCX-' + id + ' ' + opcode + ' evaluates its passed source markers and native result cache', () => {
    const session = open(path, bytes);
    const before = field(session, label, opcode);
    assert.equal(before.dirty, true);
    const operation = session.apply({ kind: 'word.refreshFields', fieldIds: [before.id], pagination: pagination(session) });
    assert.deepEqual(operation.changedParts, ['word/document.xml']);
    assert.equal(session.state().legacyFallbackCount, 0);
    const saved = session.save();
    const reopened = open(path, saved);
    const after = field(reopened, label, opcode);
    assert.equal(after.instruction, before.instruction);
    assert.equal(after.dirty, undefined);
    assert.equal(after.result, referenceResults[label]);
    assert.equal(after.painted, referenceResults[label]);
    assert.match(verifyUnchanged(saved), /<w:br\/>/u);
  });
}

test('DOCX-E211 saves a native hidden XE field without modifying nearby text', () => {
  const session = open(path, bytes);
  const source = paragraph(session, 'Floodgate protocols');
  session.apply({ kind: 'word.markIndexEntry', paragraphId: source.id, offset: source.text.length, entry: 'Floodgate protocols' });
  assert.equal(session.state().legacyFallbackCount, 0);
  const saved = session.save();
  const reopened = open(path, saved);
  const marker = field(reopened, 'Floodgate protocols', 'XE');
  assert.deepEqual(marker.referenceEntry.entry, ['Floodgate protocols']);
  assert.equal(marker.instruction, 'XE "Floodgate protocols"');
  assert.equal(marker.result, '');
  assert.equal(paragraph(reopened, 'Floodgate protocols').text, source.text);
  assert.match(verifyUnchanged(saved), /<w:vanish\/><\/w:rPr><w:instrText[^>]*>XE "Floodgate protocols"<\/w:instrText>/u);
});

test('DOCX-E212 builds the native INDEX with actual page locations for all matching entries', () => {
  const session = open(path, bytes);
  const source = paragraph(session, 'Floodgate protocols');
  session.apply({ kind: 'word.markIndexEntry', paragraphId: source.id, offset: source.text.length, entry: 'Floodgate protocols' });
  const target = paragraph(session, 'Expanded index');
  session.apply({ kind: 'word.insertIndex', paragraphId: target.id, offset: target.text.length, runIn: true, pagination: pagination(session) });
  assert.equal(session.state().legacyFallbackCount, 0);
  const saved = session.save();
  const reopened = open(path, saved);
  const listing = field(reopened, 'Expanded index', 'INDEX');
  assert.equal(listing.instruction, 'INDEX \\r');
  assert.equal(listing.result, generatedIndex);
  assert.equal(listing.painted, generatedIndex);
  assert.match(verifyUnchanged(saved), /<w:instrText[^>]*>INDEX \\r<\/w:instrText>[\s\S]{0,430}<w:br\/>/u);
  if (savedRoot) {
    mkdirSync(savedRoot, { recursive: true });
    writeFileSync(join(savedRoot, 'reference-handbook-native-saved.docx'), saved);
  }
});

test('DOCX-P196 parses and retains both endpoints of a cross-paragraph bookmark', () => {
  const session = open(path, bytes);
  const begin = paragraph(session, 'Keep the permit application');
  const end = paragraph(session, 'Keep the route packet');
  const expected = { id: '9', name: 'PermitRange', startParagraphId: begin.id, startOffset: begin.text.length,
    endParagraphId: end.id, endOffset: end.text.length };
  assert.notEqual(begin.id, end.id);
  assert.deepEqual(session.ast().word.bookmarks.find(item => item.name === 'PermitRange'), expected);
  const index = field(session, 'Subject index', 'INDEX');
  session.apply({ kind: 'word.refreshFields', fieldIds: [index.id], pagination: pagination(session) });
  const reopened = open(path, session.save());
  assert.deepEqual(reopened.ast().word.bookmarks.find(item => item.name === 'PermitRange'), expected);
  assert.match(field(reopened, 'Subject index', 'INDEX').painted, /Permit requirements • 1 to 2/u);
});

test('WC-123 WC-124 hidden nested XE entries do not count as body text and repeated page references collapse',()=>{
  const session=open(path,bytes);
  const stats=s=>wordStatistics(s.ast().word,'',undefined,false);
  const baseline=stats(session);
  const source=paragraph(session,'Floodgate protocols');
  const apply=command=>{
    const before=session.serialize();
    session.apply(command);
    const edited=session.serialize();
    assert.notDeepEqual(edited,before);
    assert.ok(session.undo());assert.deepEqual(session.serialize(),before);
    assert.ok(session.redo());assert.deepEqual(session.serialize(),edited);
  };
  for(const entry of [{entry:'Inspection'},{entry:'Gauge',subentry:'Calibration'},{entry:'Gauge',subentry:'Reading'}]){
    apply({kind:'word.markIndexEntry',paragraphId:source.id,offset:source.text.length,...entry});
    assert.deepEqual(stats(session),baseline);
    assert.equal(paragraph(session,'Floodgate protocols').text,source.text);
  }
  const marked=session.save();
  const check=open(path,marked);
  assert.deepEqual(stats(check),baseline);
  const markers=check.ast().word.fields.filter(f=>f.paragraphId===source.id && f.instruction.startsWith('XE '));
  assert.equal(markers.length,3);assert.ok(markers.every(f=>f.result===''));
  assert.match(verifyUnchanged(marked),/<w:vanish\/><\/w:rPr><w:instrText[^>]*>XE "Gauge:Reading"/u);
  const target=paragraph(session,'Expanded index');
  apply({kind:'word.insertIndex',paragraphId:target.id,offset:target.text.length,pagination:pagination(session)});
  const saved=session.save();
  const reopened=open(path,saved);
  const result=field(reopened,'Expanded index','INDEX');
  assert.equal(result.result,'Checks. See Inspection\nGauge\n  Calibration, 2\n  Reading, 2\nInspection, 1, 2\nPermit requirements, 1–2');
  assert.equal(result.painted,result.result);
  if(savedRoot){
    mkdirSync(savedRoot,{recursive:true});
    writeFileSync(join(savedRoot,'WC124-marked.docx'),marked);
    writeFileSync(join(savedRoot,'WC123-index.docx'),saved);
    writeFileSync(join(savedRoot,'index-counts.json'),JSON.stringify({baseline,after:stats(check),result:result.result},null,2));
  }
  check.close();reopened.close();session.close();
});
