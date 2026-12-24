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
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';
import { generatedIndex, referenceEntryFixtures, referenceResults } from '../docx-reference-entry-cases.mjs';

const checkFiles = documentCheck('docx', 'reference-entries');
const { wordStatistics } = await installed('docx-shared/dist/word-statistics.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtureRoot = checkFiles.root;
const savedRoot = checkFiles.output;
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
  const saved = session.save();
  const reopened = open(path, saved);
  const listing = field(reopened, 'Expanded index', 'INDEX');
  assert.equal(listing.instruction, 'INDEX \\r');
  assert.equal(listing.result, generatedIndex);
  assert.equal(listing.painted, generatedIndex);
  assert.match(verifyUnchanged(saved), /<w:instrText[^>]*>INDEX \\r<\/w:instrText>[\s\S]{0,430}<w:br\/>/u);
  writeFileSync(join(savedRoot, 'reference-handbook-native-saved.docx'), saved);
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
  writeFileSync(join(savedRoot,'WC124-marked.docx'),marked);
  writeFileSync(join(savedRoot,'WC123-index.docx'),saved);
  writeFileSync(join(savedRoot,'index-counts.json'),JSON.stringify({baseline,after:stats(check),result:result.result},null,2));
  check.close();reopened.close();session.close();
});

// A separate result paragraph can carry a style, tab stops and hidden labels.
// The old field instruction and all surrounding markup remain editable.
const marker = type => '<w:r><w:fldChar w:fldCharType="'+type+'"/></w:r>';
const tabStops='<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="1084"/></w:tabs>';
const titleMark='<w:bookmarkStart w:id="41" w:name="IndexLabel"/><w:bookmarkEnd w:id="41"/>';
const textRun=(piece,hidden=false)=>'<w:r><w:rPr>'+(hidden?'<w:vanish/>':'')+'<w:color w:val="203040"/></w:rPr>'
  +'<w:t xml:space="preserve">'+piece+'</w:t></w:r>';
const indexRows=[
  ['Checks',' • See Inspection'], ['Gauge'], ['Calibration',' • ','92'],
  ['Inspection',' • ','91',', ','92'], ['Permit requirements',' • ','91',' to ','92'],
];
function indexFixture(transform=x=>x,setting='') {
  const content=Buffer.from(original['word/document.xml']).toString();
  const rows=indexRows.map((parts,i)=>'<w:p><w:pPr><w:pStyle w:val="'+(i===2?'Heading2':'Normal')+'"/>'
    +(i===0?tabStops:'')+'</w:pPr>'+parts.map((text,j)=>textRun(text,!j)).join('')+'</w:p>').join('');
  const start=content.indexOf('<w:p><w:r><w:t xml:space="preserve">Subject index: ');
  const end=content.indexOf('</w:p>',start)+6;
  assert.ok(start>=0 && end>start);
  const field=content.slice(start,end).replace('<w:r><w:fldChar',titleMark+'<w:r><w:fldChar')
    .replace('<w:r><w:t>Index cache awaits refresh</w:t></w:r>','</w:p>'+rows+'<w:p>');
  const main=content.slice(0,start)+transform(field)+content.slice(end);
  const settings=Buffer.from(original['word/settings.xml']).toString().replace('</w:settings>',setting+'</w:settings>');
  return zipSync({...original,'word/document.xml':Buffer.from(main),'word/settings.xml':Buffer.from(settings)});
}
const indexOf = s => s.ast().word.fields.find(item=>item.instruction.startsWith('INDEX '));
const refreshIndex = s => ({kind:'word.refreshFields',fieldIds:[indexOf(s).id],report:true,locale:'zh-CN',pagination:pagination(s)});
const account = s => s.ast().word.blocks.map(block=>block.id);
const indexResult = '\nChecks. See Inspection\nGauge\nCalibration • 2\nInspection • 1, 2\nPermit requirements • 1 to 2\n';
test('D4-37 refresh a whole-paragraph INDEX without retyping labels, bindings or adjacent stories',()=>{
  const input=indexFixture();
  const doc=open(path,input),ast=doc.ast(),index=indexOf(doc),request=refreshIndex(doc);
  assert.equal(index.result,'\n'+indexRows.map(parts=>parts.join('')).join('\n')+'\n');
  const unrelated=s=>s.ast().word.fields.filter(f=>f.id!==index.id);
  const stable={bookmarks:ast.word.bookmarks,ids:account(doc),neighbors:unrelated(doc)};
  const projection=doc.previewWordFieldLayout(request);
  assert.equal(projection.fieldDiagnostics[0].reason,'field-updated');
  assert.equal(projection.word.fields.find(f=>f.id===index.id).result,indexResult);
  assert.strictEqual(doc.ast(),ast);
  for (const kind of ['word.updateField','word.deleteField']) {
    assert.throws(()=>doc.apply({kind,fieldId:index.id,result:'unsafe'}),/preserved/);
    assert.strictEqual(doc.ast(),ast);
  }
  const receipt=doc.apply(request),changed=doc.ast();
  assert.deepEqual(receipt.changedParts,['word/document.xml']);
  assert.equal(receipt.diagnostics[0].reason,'field-updated');
  assert.equal(indexOf(doc).result,indexResult); assert.equal(indexOf(doc).dirty,undefined);
  assert.equal(doc.apply(request).changed,false);
  assert.strictEqual(doc.ast(),changed);
  assert.ok(doc.undo()); assert.strictEqual(doc.ast(),ast);
  assert.ok(doc.redo()); assert.strictEqual(doc.ast(),changed);
  const output=doc.save(),xml=verifyUnchanged(output);
  const scope=s=>s.slice(s.indexOf('Subject index: '),s.indexOf('Authority register: ')).replace(/<w:p [^>]*>/gu,'<w:p>');
  const expected=scope(Buffer.from(unzipSync(input)['word/document.xml']).toString()).replace(' w:dirty="1"','')
    .replace('> • See Inspection<','>. See Inspection<').replaceAll('>91<','>1<').replaceAll('>92<','>2<');
  assert.equal(scope(xml),expected);
  const cold=open(path,output);
  for(const s of [doc,cold]){
    const f=indexOf(s);
    assert.equal(f.instruction,index.instruction);
    assert.equal(f.result,indexResult);
    assert.equal(f.dirty,undefined);
    const markers=b=>b.boundaries.map(({kind,paragraphId,ordinal})=>[kind,paragraphId,ordinal]);
    assert.deepEqual(markers(f),markers(index));
    if (s===cold) for(const {kind,sourceSpan:{start,end}} of f.boundaries) assert.ok(xml.slice(start,end).includes('w:fldCharType="'+kind+'"'));
    assert.deepEqual(s.ast().word.bookmarks,stable.bookmarks);
    assert.deepEqual(account(s),stable.ids);
    assert.deepEqual(unrelated(s).map(f=>[f.id,f.instruction,f.result]),stable.neighbors.map(f=>[f.id,f.instruction,f.result]));
    assert.deepEqual(s.ast().word.styles,ast.word.styles);
  }
  const rename=cold.apply({kind:'word.renameBookmark',bookmarkId:'9',name:'PermitOffice'});
  assert.ok(rename.changed);
  assert.ok(cold.ast().word.fields.some(f=>f.instruction.includes('\\r PermitOffice')));
  writeFileSync(join(savedRoot,'index-paragraphs.docx'),input);
  writeFileSync(join(savedRoot,'index-refreshed.docx'),output);
  cold.close();doc.close();
});

const rangeStart='<w:bookmarkStart w:id="43" w:name="Across"/>';
const rangeEnd='<w:bookmarkEnd w:id="43"/>';
const protectedCases=[
  ['wrapped',s=>rangeStart+s+rangeEnd],
  ['cross',s=>s.replace(textRun('91'),rangeStart+textRun('91'))+rangeEnd],
  ['comment',s=>s.replace(textRun('92'),'<w:commentRangeStart w:id="0"/>'+textRun('92')+'<w:commentRangeEnd w:id="0"/>')],
  ['instruction-marker',s=>s.replace(marker('separate'),titleMark+marker('separate'))],
  ['permission',s=>s.replace(textRun('91'),'<w:permStart w:id="23" w:edGrp="everyone"/>'+textRun('91')+'<w:permEnd w:id="23"/>')],
  ['revision',s=>s.replace(textRun('91'),'<w:ins w:id="44" w:author="Alice">'+textRun('91')+'</w:ins>')],
  ['inline',s=>s.replace(marker('end'),textRun('before')+marker('end'))],
  ['tail',s=>s.replace(marker('end'),marker('end')+textRun('tail'))],
  ['unknown-run',s=>s.replace(textRun('91'),textRun('91')+'<w:r><w:tab/></w:r>')],
  ['nested',s=>s.replace(textRun('91'),'<w:fldSimple w:instr="PAGE">'+textRun('91')+'</w:fldSimple>')],
  ['section',s=>s.replace(tabStops,tabStops+'<w:sectPr/>')],
  ['duplicate',s=>s.replace(marker('separate'),marker('separate')+marker('separate'))],
  ['no-separator',s=>s.replace(marker('separate'),'')],
  ['unknown-hook',s=>s.replace(textRun('91'),'<w:hyperlink w:anchor="IndexLabel">'+textRun('91')+'</w:hyperlink>')],
  ['unpaired-runs',s=>s.replace(textRun(' to '),textRun(' to')+textRun(' '))],
  ['extra-paragraph',s=>s.replace(marker('end'),textRun('tail')+'</w:p><w:p>'+marker('end'))],
  ['wrong-label',s=>s.replace('>Inspection<','>Other<')],
  ['locked',s=>s.replace(' w:dirty="1"',' w:fldLock="1" w:dirty="1"')],
  ['missing-pages',s=>s],
];
for(const [label,transform,settings] of protectedCases) test('D4-37 preserve a protected or ambiguous INDEX '+label,()=>{
  const input=indexFixture(transform,settings),doc=open(path,input),ast=doc.ast(),command=refreshIndex(doc);
  if(label==='missing-pages')delete command.pagination;
  const diagnostic=doc.previewWordFieldLayout(command).fieldDiagnostics[0];
  const result=doc.apply(command);
  assert.equal(result.changed,false);
  assert.equal(result.diagnostics.length,1);
  assert.deepEqual(result.diagnostics[0],diagnostic);
  const reason={locked:'field-locked',nested:'field-nested-result',duplicate:'field-invalid-boundary',
    'missing-pages':'field-index-source','wrong-label':'field-index-layout','unpaired-runs':'field-index-layout',
    'extra-paragraph':'field-index-layout'}[label]??'field-cross-paragraph';
  assert.equal(diagnostic.reason,reason);assert.match(diagnostic.message,/已保留原结果/);
  assert.strictEqual(doc.ast(),ast);
  assert.equal(doc.undo(),false);
  assert.deepEqual(doc.serialize(),Buffer.from(input));
  if(['cross','locked','wrong-label'].includes(label))writeFileSync(join(savedRoot,'index-'+label+'.docx'),input);
  doc.close();
});

for(const [label,setting,reason] of [
  ['tracked','<w:trackRevisions/>',/does not support edit command word.refreshFields/],
  ['comments','<w:documentProtection w:edit="comments" w:enforcement="1"/>',/仅允许添加、修改和管理批注/],
]) test('D4-37 never bypass '+label+' to update a multi-paragraph index',()=>{
  const input=indexFixture(s=>s,setting),doc=open(path,input),ast=doc.ast(),command=refreshIndex(doc);
  assert.equal(indexOf(doc).preserveReason,'field-cross-paragraph');
  assert.throws(()=>doc.previewWordFieldLayout(command),reason);
  assert.throws(()=>doc.apply(command),reason);
  writeFileSync(join(savedRoot,'index-'+label+'.docx'),input);
  assert.strictEqual(doc.ast(),ast);
  assert.equal(doc.undo(),false);
  assert.deepEqual(doc.serialize(),Buffer.from(input));
  doc.close();
});

test('D4-37 do not guess the end of an unfinished INDEX or span a table-cell boundary',()=>{
  for (const [label,change] of [
    ['unfinished',s=>s.replace(marker('end'),'')],
    ['separate-cells',s=>'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>'
      +s.replace(marker('separate')+'</w:p>',marker('separate')+'</w:p></w:tc><w:tc>')+'</w:tc></w:tr></w:tbl>'],
  ]) {
    const input=indexFixture(change),doc=open(path,input),ast=doc.ast();
    assert.equal(indexOf(doc),undefined);
    const issues=doc.read({scope:'fields'}).word.diagnostics.items;
    assert.ok(issues.some(issue=>issue.reason==='unclosed-begin' && issue.command==='INDEX'));
    assert.deepEqual(doc.preview().word.fieldDiagnostics,issues);
    assert.throws(()=>doc.apply({kind:'word.refreshFields',fieldIds:['absent-index'],pagination:pagination(doc)}),/selection is no longer available/);
    assert.strictEqual(doc.ast(),ast);
    assert.equal(doc.undo(),false);
    assert.deepEqual(doc.serialize(),Buffer.from(input));
    writeFileSync(join(savedRoot,'index-'+label+'.docx'),input);
    doc.close();
  }
});

test('D4-37 update only the safe INDEX in a mixed selection',()=>{
  const input=indexFixture(s=>s+s.replace(titleMark,'').replace(textRun('92'),textRun('92')+rangeStart+rangeEnd));
  const doc=open(path,input),before=doc.ast(),indexes=before.word.fields.filter(f=>f.instruction.startsWith('INDEX '));
  assert.equal(indexes.length,2);
  const command={...refreshIndex(doc),fieldIds:indexes.map(f=>f.id)};
  const updated=doc.apply(command);
  assert.deepEqual(updated.diagnostics.map(f=>[f.id,f.reason]),[[indexes[0].id,'field-updated'],[indexes[1].id,'field-cross-paragraph']]);
  const changed=doc.ast();
  assert.ok(doc.undo());assert.strictEqual(doc.ast(),before);
  assert.ok(doc.redo());assert.strictEqual(doc.ast(),changed);
  const cold=open(path,doc.save());
  const result=cold.ast().word.fields.filter(f=>f.instruction.startsWith('INDEX '));
  assert.equal(result[0].result,indexResult);
  assert.equal(result[1].result,indexes[1].result);
  assert.equal(result[1].dirty,true);
  assert.deepEqual(cold.ast().word.bookmarks,before.word.bookmarks);
  cold.close();doc.close();
});
