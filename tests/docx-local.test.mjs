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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strToU8, unzipSync, zipSync, strFromU8 } from 'fflate';
import { installed } from '../scripts/document-check.mjs';

const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { latexFromUnicode, unicodeFromLatex } = await installed('growth.document.docx/dist/ui/equation-latex.js');
const { wordTableFormula, wordTableFormulaDetails } = await installed('docx-shared/dist/table-formula.js');

test('LaTeX input preserves supported equation structures and rejects unbalanced expressions',()=>{
  for (const eq of ['a/b','x^2','√(x)','s+(x+y)/2','(a+b)/(c-d)']) assert.equal(unicodeFromLatex(latexFromUnicode(eq)),eq);
  assert.throws(()=>unicodeFromLatex('\\frac{a}{b'));
  assert.throws(()=>unicodeFromLatex('\\unknown{x}'));
  assert.throws(()=>latexFromUnicode('\\matrix(1&2@3&4)'));
});

test('DOCX directional formulas use native table cells and bounded numeric formats',()=>{
  const rows = [['State','Amount',''],['a','1,234.50','1'],['b','-3','2'],['target','0','4'],['c','5','6']]
    .map((row,i)=>({cells:row.map((text,k)=>({blocks:[{type:'paragraph',id:i+'-'+k,text}]}))}));
  const evaluate = instruction => wordTableFormula([{type:'table',rows}],'3-1',instruction);
  assert.equal(evaluate('=SUM(ABOVE)'),'1231.5');
  assert.equal(evaluate('=SUM(ABOVE) \\# "#,##0.00"'),'1,231.50');
  assert.equal(evaluate('=SUM(ABOVE) \\* DBNUM2'),'壹仟贰佰叁拾壹元伍角');
  assert.equal(evaluate('=AVERAGE(ABOVE)'),'615.75');
  assert.equal(evaluate('=MAX(ABOVE)'),'1234.5');
  assert.equal(evaluate('=MIN(ABOVE)'),'-3');
  assert.equal(evaluate('=COUNT(LEFT)'),'0');
  assert.equal(evaluate('=SUM(BELOW)'),'5');
  assert.equal(evaluate('=SUM(RIGHT)'),'4');
  assert.equal(evaluate('=SUM(A1:A99)'),undefined);
  assert.deepEqual(wordTableFormulaDetails([{type:'table',rows}],'3-1','=SUM(ABOVE)'),
    {target:'B4',range:'B1:B3',numeric:2,blank:0,text:1,result:'1231.5'});
  assert.deepEqual(wordTableFormulaDetails([{type:'table',rows}],'1-2','=SUM(ABOVE)'),
    {target:'C2',range:'C1:C1',numeric:0,blank:1,text:0,result:undefined});
  rows[1].cells[0].colSpan=2;
  assert.equal(evaluate('=SUM(ABOVE)'),undefined);
});

test('DOCX keeps the explicit body level outside navigation, including after undo and reopen',()=>{
  const session=open('outline.docx',documentBytes());
  const paragraphId=session.ast().word.blocks[0].id;
  const assign=outlineLevel=>session.apply({kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{outlineLevel}});
  const levels=s=>(s.ast().word.outline??[]).map(h=>h.level);
  assign(8);
  assert.deepEqual(levels(session),[8]);
  assign(9);
  assert.deepEqual(levels(session),[]);
  session.undo();
  assert.deepEqual(levels(session),[8]);
  session.redo();
  const reopened=open('outline.docx',session.serialize());
  assert.equal(reopened.ast().word.blocks[0].outlineLevel,9);
  assert.deepEqual(levels(reopened),[]);
});

function documentBytes(extra = '') {
  const body = ['a中国def','ghi','jkl','mno'].map((text,index)=>
    '<w:p w14:paraId="1000000'+index+'"><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>'+
    '<w:r><w:rPr>'+(index===0?'<w:b/>':'')+'</w:rPr><w:t>'+text+'</w:t></w:r></w:p>').join('');
  return zipSync({
    '[Content_Types].xml':strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'+
      '<Default Extension="xml" ContentType="application/xml"/>'+
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
    '_rels/.rels':strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'),
    'word/document.xml':strToU8('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '+
      'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>'+body+extra+'<w:sectPr/></w:body></w:document>'),
  });
}
const documentSession = () => open('edits.docx', documentBytes());
const reload = session => open('saved.docx',session.serialize()).ast().word;
const textOf = word => word.blocks.map(p=>p.text);

test('Word saving protects a recovery source and respects a relabelled package on every tab', async () => {
  const { wordSaveDestination } = await installed('growth.document.docx/dist/ui/word-save.js');
  const file = { name: 'plan.docx', path: '/project/plan.docx' };
  const recovered = { ...file, docxRecovery: { source: file.path } };
  assert.equal(wordSaveDestination(file), undefined);
  assert.equal(wordSaveDestination(file, false, '.DOCX'), undefined);
  assert.equal(wordSaveDestination(file, false, 'untrusted.docm'), undefined);
  assert.equal(wordSaveDestination({ ...recovered, path: '/project/other.docx' }), undefined);
  assert.deepEqual(wordSaveDestination(recovered), { ...file, name: 'plan-recovered.docx', extension: '.docx' });
  assert.deepEqual(wordSaveDestination(recovered, true), { ...file, extension: '.docx' });
  assert.deepEqual(wordSaveDestination({ name: 'draft.dotx' }), { name: 'draft.dotx', path: undefined, extension: '.dotx' });
  for (const ext of ['.dotx', '.docm', '.dotm']) {
    assert.deepEqual(wordSaveDestination(file, false, ext), { ...file, name: 'plan' + ext, extension: ext });
    assert.deepEqual(wordSaveDestination(recovered, false, ext), { ...file, name: 'plan-recovered' + ext, extension: ext });
  }
});

test('background saving uses the package type from the matching Word AST revision', async () => {
  const { wordTabDestination } = await installed('growth.document.docx/dist/ui/word-save.js');
  const scope = { id: 'doc-a', workspace: 'office' };
  const file = { id: scope.id, revision: 8, name: 'plan.v1.DOC', path: '/a/plan.v1.DOC' };
  let document = { id: file.id, revision: file.revision };
  let content = '.docx';
  const app = { language: 'en', api: async (method, args) => {
    assert.equal(method, 'document.preview');
    assert.deepEqual(args, { ...scope, view: 'word-save-extension' });
    return { document, content };
  }};
  const recovered = { ...file, docxRecovery: { source: file.path } };
  assert.deepEqual(await wordTabDestination(app, scope, recovered),
    { path: file.path, name: 'plan.v1-recovered.docx', extension: '.docx' });
  content = '.docm';
  assert.deepEqual(await wordTabDestination(app, scope, file),
    { path: file.path, name: 'plan.v1.docm', extension: '.docm' });
  assert.deepEqual(await wordTabDestination(app, scope, recovered, true),
    { path: file.path, name: 'plan.v1.docm', extension: '.docm' });
  document.revision++;
  await assert.rejects(wordTabDestination(app, scope, recovered), /changed/);
  document = { id: 'doc-b', revision: file.revision };
  await assert.rejects(wordTabDestination(app, scope, file), /changed/);
});

test('generated Word addresses survive native serialization, while existing private IDs remain addressable', async () => {
  const { newWordParagraphId } = await installed('growth.document.docx/dist/ui/word-paragraphs.js');
  const { nativeWordIdValue } = await installed('docx-shared/dist/positions.js');
  for (const input of [0, 1, 0x7fff_ffff, 0x8000_0000, 0xffff_ffff]) {
    const id = nativeWordIdValue(input);
    assert.ok(Number.isInteger(id) && id > 0 && id <= 0x7fff_ffff);
  }
  const s = documentSession();
  const anchor = s.ast().word.blocks[0].id;
  const privateId = 'word:para:E1000000';
  const insert = (text, paragraphId) => ({
    kind: 'word.insertParagraph', afterParagraphId: anchor, text, ...(paragraphId ? { paragraphId } : {}),
  });
  s.apply(insert('existing', privateId));
  const source = s.serialize();
  const ui = newWordParagraphId();
  const native = /^word:para:[0-7][0-9A-F]{7}$/u;
  assert.match(ui, native);
  const edit = open('addresses.docx', source);
  const commands = [insert('first'), insert('second'), insert('from UI', ui)];
  edit.apply({ kind: 'document.batch', commands });
  const lookup = (word, label) => word.blocks.find(p => p.text === label)?.id;
  const ids = word => ['first','second','from UI','existing'].map(label => lookup(word, label));
  const inserted = ids(edit.ast().word);
  assert.equal(new Set(inserted).size, 4);
  assert.equal(inserted[2], ui);
  assert.equal(inserted[3], privateId);
  for (const id of inserted.slice(0,3)) assert.match(id, native);
  edit.undo();
  assert.deepEqual(ids(edit.ast().word), [undefined, undefined, undefined, privateId]);
  edit.redo();
  assert.throws(() => edit.apply(insert('conflict', inserted[0])));
  assert.deepEqual(ids(edit.ast().word), inserted);
  const saved = edit.serialize();
  const xml = strFromU8(unzipSync(saved)['word/document.xml']);
  for (const id of inserted.slice(0,3)) assert.ok(xml.includes('w14:paraId="' + id.slice(-8) + '"'));
  assert.ok(xml.includes('mkid:id="E1000000"'));
  assert.deepEqual(ids(open('reopened.docx', saved).ast().word), inserted);
});

test('DOCX comment-only protection rejects text and rolls back a mixed batch',()=>{
  const s=open('comments.docx',documentBytes(),{clock:{now:()=>new Date('2026-12-13T00:00:00Z')}});
  const paragraphId=s.ast().word.blocks[0].id;
  const add={kind:'word.addComment',startParagraphId:paragraphId,endParagraphId:paragraphId,
    startOffset:0,endOffset:1,author:'Editor',text:'Check this'};
  const edit={kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:1,text:'Z'};
  s.apply({kind:'word.setDocumentProtection',protection:{edit:'comments',enforcement:true,formatting:false}});
  assert.throws(()=>s.apply({kind:'document.batch',commands:[add,edit]}),/批注/u);
  assert.equal(s.ast().word.comments.length,0);
  assert.throws(()=>s.apply({kind:'word.setTrackChanges',enabled:true}),/批注/u);
  s.apply(add);
  assert.equal(reload(s).comments[0].text,add.text);
  assert.equal(reload(s).blocks[0].text,'a中国def');
  s.apply({kind:'word.setDocumentProtection',protection:null});
  s.apply(edit);
  assert.equal(reload(s).blocks[0].text,'Z中国def');
});

test('DOCX forced revisions record native insertions without changing the prior tracking preference',()=>{
  for (const enabled of [false,true]) {
    const s=documentSession();
    if (enabled) s.apply({kind:'word.setTrackChanges',enabled});
    s.apply({kind:'word.setDocumentProtection',protection:{edit:'trackedChanges',enforcement:true,formatting:false}});
    assert.equal(reload(s).trackChanges,true);
    const paragraphId=s.ast().word.blocks[1].id;
    const write={kind:'word.setParagraph',paragraphId,runs:[{text:'ghiX'}],revisionAuthor:'Editor',revisionDate:'2026-12-13T00:00:00Z'};
    assert.throws(()=>s.apply({kind:'word.setTrackChanges',enabled:false}),/强制修订/u);
    assert.throws(()=>s.apply({...write,materializeDirect:true}),/强制修订/u);
    s.apply(write);
    const revised=reload(s);
    assert.equal(revised.revisions[0].type,'insert');
    assert.equal(revised.revisions[0].text,'X');
    assert.throws(()=>s.apply({kind:'word.resolveRevision',revisionId:revised.revisions[0].id,resolution:'accept'}),/强制修订/u);
    s.undo();
    assert.equal(s.ast().word.revisions.length,0);
    s.redo();
    s.apply({kind:'word.setDocumentProtection',protection:null});
    assert.equal(reload(s).trackChanges,enabled);
  }
});
const move = {kind:'word.moveText',startParagraphId:'word:para:10000000',endParagraphId:'word:para:10000001',
  startOffset:1,endOffset:2,targetParagraphId:'word:para:10000003',targetOffset:1,newParagraphIds:['word:para:11223344']};

test('DOCX AutoFit preserves proportions and table margins remain independent of local overrides',()=>{
  const content='<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>'+
    '<w:tblGrid><w:gridCol w:w="1200"/><w:gridCol w:w="3600"/></w:tblGrid>'+
    '<w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>'+
    '<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>';
  const s=open('widths.docx',documentBytes(content));
  const table=(word=s.ast().word)=>word.blocks.find(b=>b.type==='table');
  const tableId=table().id,cellId=table().rows[0].cells[0].id;
  const applyMargins=margins=>s.apply({kind:'word.setTableCellProperties',tableId,cellId,properties:{margins}});
  applyMargins({left:8});
  s.apply({kind:'word.setTableProperties',tableId,properties:{cellMargins:{left:5,top:6}}});
  const left=()=>table().rows[0].cells.map(c=>c.margins.left);
  assert.deepEqual(left(),[8,5]);
  const projected=()=>table(s.preview({}).word);
  assert.deepEqual(projected().directTableProperties.cellMargins,{left:5,top:6});
  assert.deepEqual(projected().rows[0].cells[0].directCellProperties.margins,{left:8});
  applyMargins(null);
  assert.equal(projected().rows[0].cells[0].directCellProperties?.margins,undefined);
  assert.deepEqual(left(),[5,5]);
  s.undo();
  assert.deepEqual(left(),[8,5]);
  s.redo();
  const fit=mode=>s.apply({kind:'word.autoFitTable',tableId,mode,measuredColumns:[60,180]});
  fit('window');
  const proportional=table(reload(s));
  assert.deepEqual(proportional.width,{type:'percent',value:100});
  assert.deepEqual(proportional.rows.flatMap(r=>r.cells.map(c=>c.width.value)),[25,75,100]);
  assert.equal(proportional.rows[0].cells[0].margins.top,6);
  fit('contents');
  assert.ok(table().rows.every(r=>r.cells.every(c=>c.width.type==='auto')));
  fit('fixed');
  assert.deepEqual(table(reload(s)).columnWidths,[60,180]);
  assert.equal(table().layout,'fixed');
  assert.throws(()=>s.apply({kind:'word.autoFitTable',tableId,mode:'fixed',measuredColumns:[0,180]}),/entire table/u);
});

test('cross-references preserve the insertion format and resolve number context, direction and hyperlinks',()=>{
  const s=documentSession();
  const ids=s.ast().word.blocks.map(b=>b.id);
  const levels=Array.from({length:9},(_,i)=>({format:'decimal',pattern:'%'+(i+1)+'.',start:1,restart:i,suffix:'tab',indent:(i+1)*24,hanging:18}));
  s.apply({kind:'word.editList',action:'set',scope:'selected',listType:'number',levels,startParagraphId:ids[0],endParagraphId:ids[3]});
  for(const i of [1,2,2,3]) s.apply({kind:'word.editList',action:'level',delta:1,startParagraphId:ids[i],endParagraphId:ids[i]});
  s.apply({kind:'word.insertBookmark',name:'_RefExample',startParagraphId:ids[2],endParagraphId:ids[2],startOffset:0,endOffset:3});
  const insert=(destination,code,result='?')=>s.apply({kind:'word.insertField',representation:'simple',paragraphId:ids[destination],offset:1,instruction:code,result});
  insert(0,'REF _RefExample \\h');
  insert(0,'REF _RefExample \\p','下方');
  insert(0,'PAGEREF _RefExample \\h');
  insert(0,'REF _RefExample \\r');
  insert(0,'REF _RefExample \\n');
  insert(0,'REF _RefExample \\w');
  const refresh=()=>s.apply({kind:'word.refreshFields',pagination:{paragraphs:{[ids[2]]:{label:'IV'}}}});
  refresh();
  const values=()=>reload(s).blocks.find(b=>b.id===ids[0]).runs.filter(r=>r.field);
  assert.deepEqual(values().map(r=>r.text),['1.1.1','1','1.1','IV','下方','jkl']);
  assert.deepEqual(values().map(r=>r.href),[undefined,undefined,undefined,'#_RefExample',undefined,'#_RefExample']);
  assert.ok(values().every(r=>r.directFormat.bold===true));
  s.apply({kind:'word.moveParagraphs',paragraphIds:[ids[2]],targetParagraphId:ids[0],position:'before'});
  refresh();
  assert.equal(values()[4].text,'上方');
  s.undo();
  assert.equal(values()[4].text,'下方');
  s.redo();
  assert.equal(values()[4].text,'上方');
});

test('changing selected list levels preserves later unselected counters across undo and reopen',()=>{
  const s=documentSession();
  const ids=s.ast().word.blocks.map(b=>b.id);
  const levels=Array.from({length:9},(_,i)=>({format:'decimal',pattern:'%'+(i+1)+'.',start:1,restart:i,suffix:'tab',indent:(i+1)*24,hanging:18}));
  const base={kind:'word.editList',action:'set',scope:'selected',listType:'number',levels};
  s.apply({...base,startParagraphId:ids[0],endParagraphId:ids[3]});
  const labels=()=>reload(s).blocks.map(p=>p.listMarker.text);
  assert.deepEqual(labels(),['1.','2.','3.','4.']);
  s.apply({...base,startParagraphId:ids[1],endParagraphId:ids[1],
    levels:levels.map(l=>({...l,format:'upperLetter'}))});
  assert.deepEqual(labels(),['1.','A.','3.','4.']);
  const after=reload(s).blocks;
  assert.equal(after[2].numberingId,after[3].numberingId);
  assert.notEqual(after[2].numberingId,after[1].numberingId);
  s.undo();
  assert.deepEqual(labels(),['1.','2.','3.','4.']);
  s.redo();
  assert.deepEqual(labels(),['1.','A.','3.','4.']);
});

test('pasted list levels stay local to the selected paragraphs across undo and reopen',()=>{
  const s=documentSession();
  const levels=Array.from({length:9},(_,i)=>({format:'decimal',pattern:'%'+(i+1)+'.',start:1,restart:i,suffix:'tab',indent:(i+1)*24,hanging:18}));
  const item={kind:'word.editList',action:'set',scope:'selected',listType:'number',
    startParagraphId:move.startParagraphId,endParagraphId:move.endParagraphId,levels,paragraphLevels:[0,2]};
  for (const paragraphLevels of [[0],[0,-1],[0,9],[0,0.5]]) assert.throws(()=>s.apply({...item,paragraphLevels}),/paragraph list levels/u);
  assert.throws(()=>s.apply({...item,scope:'following'}),/paragraph list levels/u);
  s.apply(item);
  const check=()=>{
    const blocks=reload(s).blocks;
    assert.deepEqual(blocks.map(p=>p.numberingLevel),[0,2,undefined,undefined]);
    assert.equal(blocks[0].numberingId,blocks[1].numberingId);
  };
  check();s.undo();assert.ok(s.ast().word.blocks.every(p=>!p.numberingId));s.redo();check();
});

test('typing at the start of a split paragraph uses the adjacent linked run style without extending the link',()=>{
  const s=open('boundary.docx',documentBytes('<w:p w14:paraId="10000005"><w:r><w:t>Start</w:t></w:r>'+
    '<w:hyperlink w:anchor="Point"><w:r><w:rPr><w:i/><w:sz w:val="26"/></w:rPr><w:t>Gauge</w:t></w:r></w:hyperlink>'+
    '<w:r><w:rPr><w:color w:val="175781"/><w:sz w:val="24"/></w:rPr><w:t>End</w:t></w:r></w:p>'));
  s.apply({kind:'word.splitAtSelection',paragraphId:'word:para:10000005',startOffset:5,endOffset:5,expectedLength:13});
  const paragraphId=s.ast().word.blocks.at(-1).id;
  s.apply({kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:0,text:'继续',expectedLength:8});
  const check=()=>{
    const [typed,link,last]=reload(s).blocks.at(-1).runs;
    assert.equal(typed.text,'继续');
    assert.equal(typed.italic,true);
    assert.equal(typed.fontSize,13);
    assert.equal(typed.href,undefined);
    assert.equal(link.href,'#Point');
    assert.equal(link.text,'Gauge');
    assert.equal(last.fontSize,12);
  };
  check();
  s.undo();
  assert.equal(reload(s).blocks.at(-1).text,'GaugeEnd');
  s.redo();
  check();
});

test('typing inside a link preserves a single formatted link, bookmarks and protected objects',()=>{
  const destination='<w:p w14:paraId="10000004"><w:bookmarkStart w:id="1" w:name="Point"/>'+
    '<w:r><w:t>A</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>';
  const link=content=>'<w:p w14:paraId="10000005"><w:hyperlink w:anchor="Point">'+content+'</w:hyperlink></w:p>';
  const s=open('link.docx',documentBytes(destination+link('<w:r><w:rPr><w:i/></w:rPr><w:t>WXYZ</w:t></w:r>')));
  const edit={kind:'word.editTextSelection',paragraphId:'word:para:10000005',startOffset:1,endOffset:3,text:'新',expectedLength:4};
  const xml=()=>strFromU8(unzipSync(s.serialize())['word/document.xml']);
  const check=expected=>{
    const p=reload(s).blocks.at(-1);
    assert.equal(p.text,expected);
    assert.equal(p.runs.filter(r=>r.href==='#Point' && r.italic).map(r=>r.text).join(''),expected);
    assert.equal(xml().match(/<w:hyperlink\b/gu)?.length,1);
  };
  assert.throws(()=>s.apply({...edit,expectedLength:5}),/paper positions/u);
  s.apply(edit);check('W新Z');
  s.undo();check('WXYZ');
  s.redo();check('W新Z');
  s.apply({...edit,expectedLength:3,endOffset:1,text:'字'});check('W字新Z');
  s.apply({...edit,text:''});check('WZ');
  s.apply({kind:'word.joinParagraphs',paragraphId:'word:para:10000004',nextParagraphId:edit.paragraphId});
  assert.equal(reload(s).blocks.at(-1).text,'AWZ');
  assert.match(xml(),/<w:bookmarkStart[^>]*w:name="Point".*<w:bookmarkEnd.*<w:hyperlink[^>]*w:anchor="Point"/su);
  const field=open('field.docx',documentBytes(destination+link('<w:fldSimple w:instr="PAGE"><w:r><w:t>WXYZ</w:t></w:r></w:fldSimple>')));
  assert.throws(()=>field.apply(edit),/object/u);
  assert.equal(reload(field).blocks.at(-1).text,'WXYZ');
});

test('replacing bookmarked text in indented XML leaves the new text inside the bookmark',()=>{
  const s=open('indent.docx',documentBytes('<w:p w14:paraId="10000004">\n  <w:bookmarkStart w:id="1" w:name="Subject"/>\n  '+
    '<w:hyperlink w:anchor="Point"><w:r><w:t>ABC</w:t></w:r></w:hyperlink>\n  <w:bookmarkEnd w:id="1"/>\n</w:p>'));
  const edit={kind:'word.editTextSelection',paragraphId:'word:para:10000004',expectedLength:3,startOffset:0,endOffset:3,text:'替换'};
  s.apply(edit);
  assert.equal(reload(s).blocks.at(-1).text,'替换');
  assert.match(strFromU8(unzipSync(s.serialize())['word/document.xml']),
    /<w:bookmarkStart[^>]*w:name="Subject".*<w:hyperlink[^>]*w:anchor="Point".*替换.*<w:bookmarkEnd/su);
  s.apply({...edit,expectedLength:2,startOffset:2,endOffset:2,text:'。'});
  assert.equal(reload(s).blocks.at(-1).text,'替换。');
  assert.equal(reload(s).blocks.at(-1).runs.at(-1).href,undefined);
});

test('pasted links keep their run formatting through a paragraph split and every history step',()=>{
  const s=documentSession();
  const paragraphId=move.startParagraphId;
  const href='https://example.org/log';
  const change={kind:'word.editTextSelection',paragraphId,startOffset:1,endOffset:3,styleMode:'source',
    runs:[{text:'前文\n'},{text:'记录',href,format:{italic:true}}]};
  const split={kind:'word.splitAtSelection',paragraphId,startOffset:3,endOffset:4,newParagraphId:'word:para:22334455'};
  const before=textOf(s.ast().word);
  s.apply({kind:'document.batch',commands:[change,split]});
  const check=()=>{
    const doc=reload(s);
    assert.deepEqual(textOf(doc).slice(0,2),['a前文','记录def']);
    const link=doc.blocks[1].runs[0];
    assert.equal(link.href,href);
    assert.equal(link.italic,true);
  };
  check();s.undo();assert.deepEqual(textOf(s.ast().word),before);s.redo();check();
  s.apply({kind:'word.editTextSelection',paragraphId:split.newParagraphId,startOffset:0,endOffset:1,text:''});
  assert.equal(reload(s).blocks[1].runs[0].href,href);
  assert.throws(()=>s.apply({...change,runs:[{text:'ignored',href:'file:///example.txt'}]}));
});

test('DOCX drag keeps run formatting and does not count paragraph tab stops as text',()=>{
  for (const copy of [false,true]) {
    const s=documentSession(),before=textOf(s.ast().word);
    s.apply({...move,copy});
    const expected=[...(copy?['a中国def','ghi']:['ai']),'jkl','m中国def','ghno'];
    const saved=reload(s);
    assert.deepEqual(textOf(saved),expected);
    assert.equal(saved.blocks.at(-2).runs.find(r=>r.text==='中国def').bold,true);
    assert.equal(saved.blocks.at(-1).paragraphFormat.tabStops.length,1);
    s.undo();assert.deepEqual(textOf(s.ast().word),before);
    s.redo();assert.deepEqual(textOf(s.ast().word),expected);
  }
});

test('DOCX drag rejects its own source, including the two edges and the interior',()=>{
  for (const [targetParagraphId,targetOffset] of [[move.startParagraphId,1],[move.endParagraphId,1],[move.endParagraphId,2]]) {
    const s=documentSession(),before=textOf(s.ast().word);
    assert.throws(()=>s.apply({...move,targetParagraphId,targetOffset}));
    assert.deepEqual(textOf(s.ast().word),before);
  }
});

test('DOCX column-relative and line-relative units round trip and clear when switching to points',()=>{
  const s=documentSession();
  const set=paragraphFormat=>s.apply({kind:'word.setParagraphFormat',paragraphId:move.startParagraphId,paragraphFormat});
  set({firstLineIndent:22,firstLineChars:2,spaceBeforeLines:1.5,spaceBefore:19.8,spaceAfter:9,lineRule:'auto',lineSpacing:1.18});
  let f=reload(s).blocks[0].paragraphFormat;
  assert.equal(f.firstLineChars,2);
  assert.equal(f.spaceBeforeLines,1.5);
  assert.ok(Math.abs(f.lineSpacing-1.18)<.003);
  set({hangingIndent:18,spaceBefore:4,lineRule:'exact',lineSpacing:20});
  f=reload(s).blocks[0].paragraphFormat;
  assert.equal(f.hangingIndent,18);
  assert.equal(f.spaceBefore,4);
  assert.equal(f.firstLineChars,undefined);
  assert.equal(f.spaceBeforeLines,undefined);
  assert.equal(f.spaceAfter,9);
  assert.equal(f.lineSpacing,20);
});

test('DOCX toolbar font sizes retain half points up to 1638 without widening the range',()=>{
  const s=documentSession();
  const change=fontSize=>s.apply({kind:'word.setRunFormat',paragraphId:move.startParagraphId,startOffset:1,endOffset:2,format:{fontSize}});
  for(const size of [1,5.5,10.5,96,400.5,1630,1638]){
    change(size);
    const chars=reload(s).blocks[0].runs.flatMap(r=>Array.from(r.text,()=>r.fontSize));
    assert.equal(chars[1],size);
    assert.notEqual(chars[0],size);
    assert.notEqual(chars[2],size);
  }
  for(const size of [0,1638.5])assert.throws(()=>change(size));
});

test('DOCX character indents retain signed and logical sides and clear stale point values',()=>{
  const s=documentSession();
  const set=paragraphFormat=>s.apply({kind:'word.setParagraphFormat',paragraphId:move.startParagraphId,paragraphFormat});
  set({leftIndent:22,rightIndent:10});
  set({leftIndent:null,leftChars:1,rightIndent:null,rightChars:-0.5});
  let f=reload(s).blocks[0].paragraphFormat;
  assert.deepEqual([f.leftChars,f.leftIndent,f.rightChars,f.rightIndent],[1,undefined,-0.5,undefined]);
  set({bidi:true,startChars:1.25,endChars:-0.75});
  f=reload(s).blocks[0].paragraphFormat;
  assert.deepEqual([f.startChars,f.endChars,f.rightChars],[1.25,-0.75,-0.5]);
  set({startIndent:18,leftIndent:6});
  f=reload(s).blocks[0].paragraphFormat;
  assert.deepEqual([f.startIndent,f.startChars,f.endChars,f.leftIndent,f.leftChars],[18,undefined,-0.75,6,undefined]);
  for (const invalid of [{firstLineChars:-1},{spaceBeforeLines:-1},{leftChars:-1600}])
    assert.throws(()=>set(invalid),/relative paragraph measurement/);
});

test('DOCX stale replacement aborts the complete edit and keeps the original text',()=>{
  const s=documentSession(),before=textOf(s.ast().word);
  const ranges=[{paragraphId:move.startParagraphId,startOffset:1,endOffset:3,expected:'中国'},
    {paragraphId:move.endParagraphId,startOffset:0,endOffset:2,expected:'XX'}];
  assert.throws(()=>s.apply({kind:'word.replaceFoundRanges',ranges,replacement:'替换'}));
  assert.deepEqual(textOf(s.ast().word),before);
});

test('DOCX imported content keeps the destination section and allocates distinct paragraph IDs',()=>{
  const s=documentSession(),before=s.ast().word;
  s.apply({kind:'word.insertDocumentContent',base64:Buffer.from(documentBytes()).toString('base64'),afterParagraphId:move.startParagraphId});
  const saved=reload(s);
  assert.deepEqual(textOf(saved).slice(1,5),textOf(before));
  assert.equal(new Set(saved.blocks.map(p=>p.id)).size,8);
  assert.equal(saved.sections.length,before.sections.length);
  s.undo();assert.deepEqual(textOf(s.ast().word),textOf(before));
});

test('DOCX shape edits preserve sibling transforms and positions in native groups',()=>{
  const s=documentSession();
  for (const [i,geometry] of ['ellipse','diamond','rightArrow'].entries()) s.apply({
    kind:'word.insertShape',geometry,placement:'floating',afterParagraphId:'word:para:1000000'+i,
    horizontalOffset:[10,45,160][i],verticalOffset:30+i*45,width:30,height:32,
  });
  const drawingIds=s.ast().word.blocks.filter(b=>b.drawingKind==='shape').map(b=>b.drawingId);
  assert.equal(drawingIds.length,3);
  s.apply({kind:'word.groupShapes',drawingIds});
  const group=word=>word.blocks.find(b=>b.drawingKind==='shape-group');
  const drawingId=group(s.ast().word).drawingId;
  const op=(operation,ids)=>s.apply({kind:'word.transformGroupMembers',drawingId,drawingIds:ids,operation});
  op('clockwise',[drawingIds[0]]);
  op('distributeX',drawingIds);
  const children=group(reload(s)).group.items[0].items;
  assert.deepEqual(children.map(c=>c.rotation),[90,0,0]);
  assert.equal(children[1].x,(children[0].x+children[2].x)/2);
  assert.throws(()=>op('distributeX',drawingIds.slice(0,2)));
  assert.throws(()=>op('clockwise',['foreign']));
  assert.match(strFromU8(unzipSync(s.serialize())['word/document.xml']),/rot="5400000"/u);
});

test('DOCX paragraph sorting preserves the first row, stable date ties, invalid dates and formatting',()=>{
  const values=['Date','2026-02-29','2024/02/29','2025年3月1日','2024-2-29','2026-14-01'];
  const body=values.map((value,i)=>'<w:p w14:paraId="3000000'+i+'"><w:r>'+
    (i===2?'<w:rPr><w:i/></w:rPr>':'')+'<w:t>'+value+'</w:t></w:r></w:p>').join('');
  const s=open('dates.docx',documentBytes(body));
  const rows=()=>s.ast().word.blocks.slice(4);
  const [first]=rows();
  const ids=rows().map(p=>p.id);
  s.apply({kind:'word.sortParagraphs',startParagraphId:first.id,endParagraphId:ids.at(-1),
    headers:'first',order:'descending',dataType:'date'});
  const sorted=[0,3,2,4,1,5];
  assert.deepEqual(rows().map(p=>p.id),sorted.map(i=>ids[i]));
  s.undo();
  assert.deepEqual(rows().map(p=>p.id),ids);
  s.redo();
  const after=reload(s).blocks.slice(4);
  assert.deepEqual(after.map(p=>p.text),sorted.map(i=>values[i]));
  assert.equal(after[2].runs[0].italic,true);
});

test('DOCX pinyin and stroke sorting use different Chinese collation orders',()=>{
  const body=['山','一','阿'].map((v,i)=>'<w:p w14:paraId="4000000'+i+'"><w:r><w:t>'+v+'</w:t></w:r></w:p>').join('');
  for(const [dataType,expected] of [['pinyin',['阿','山','一']],['stroke',['一','山','阿']]]){
    const s=open('collation.docx',documentBytes(body));
    const blocks=s.ast().word.blocks;
    s.apply({kind:'word.sortParagraphs',startParagraphId:blocks[4].id,endParagraphId:blocks.at(-1).id,
      order:'ascending',dataType});
    assert.deepEqual(textOf(reload(s)).slice(4),expected);
  }
});

test('DOCX Chinese conversion spans adjacent formatted runs without widening the range',()=>{
  const body='<w:p w14:paraId="50000001"><w:r><w:t>ABC鼠</w:t></w:r>'+
    '<w:r><w:rPr><w:b/></w:rPr><w:t>标软件</w:t></w:r><w:r><w:t>变</w:t></w:r></w:p>';
  for(const [unit,expected] of [['character','ABC鼠標軟件变'],['word','ABC滑鼠軟體变']]){
    const s=open('conversion.docx',documentBytes(body));
    const p=s.ast().word.blocks.at(-1);
    s.apply({kind:'word.transformText',paragraphId:p.id,expected:p.text,action:'traditional',unit,startOffset:3,endOffset:7});
    assert.equal(s.ast().word.blocks.at(-1).text,expected);
    s.undo();
    assert.equal(s.ast().word.blocks.at(-1).text,'ABC鼠标软件变');
    s.redo();
    const saved=reload(s).blocks.at(-1);
    assert.equal(saved.text,expected);
    assert.equal(saved.runs[1].bold,true);
    assert.equal(saved.runs[1].text,expected.slice(4,7));
  }
});

test('DOCX clears character shading independently of the run border and highlight',()=>{
  const s=documentSession();
  const paragraphId=s.ast().word.blocks[0].id;
  const update=format=>s.apply({kind:'word.setRunFormat',paragraphId,startOffset:1,endOffset:3,format});
  update({highlightName:'yellow',shading:{pattern:'clear',color:'#FFFFFF',fill:'#D9D9D9'},border:{style:'single',width:.5,space:0}});
  update({shading:null});
  s.undo();
  assert.equal(s.ast().word.blocks[0].runs[1].shading.fill.toUpperCase(),'#D9D9D9');
  s.redo();
  const runs=reload(s).blocks[0].runs;
  assert.equal(runs[1].text,'中国');
  assert.equal(runs[1].bold,true);
  assert.equal(runs[1].border.width,.5);
  assert.equal(runs[1].highlightName,'yellow');
  assert.equal(runs[1].shading,undefined);
  assert.equal(runs[0].border,undefined);
  assert.equal(runs[2].highlightName,undefined);
});

test('DOCX field sort uses all three keys without moving a header or reversing equal records',()=>{
  const values=['Key|Count|Date','乙|10|2024-05-02','甲|3|2026-01-02','乙|10|2024-03-01','乙|10|2024-03-01','乙|3|2024-03-01'];
  const extra=values.map((value,i)=>'<w:p w14:paraId="4210000'+i+'"><w:r>'+(i===4?'<w:rPr><w:i/></w:rPr>':'')+
    '<w:t>'+value+'</w:t></w:r></w:p>').join('');
  const session=open('three.docx',documentBytes(extra));
  const source=session.ast().word.blocks.slice(4);
  const command={kind:'word.sortParagraphs',startParagraphId:source[0].id,endParagraphId:source.at(-1).id,headers:'first',separator:'|',
    keys:[{column:1,dataType:'pinyin',order:'ascending'},{column:2,dataType:'number',order:'descending'},
      {column:3,dataType:'date',order:'ascending'}]};
  assert.throws(()=>session.apply({...command,keys:[...command.keys,command.keys[0]]}));
  session.apply(command);
  const order=[0,2,3,4,1,5].map(i=>source[i].id);
  assert.deepEqual(session.ast().word.blocks.slice(4).map(p=>p.id),order);
  session.undo();assert.deepEqual(textOf(session.ast().word).slice(4),values);
  session.redo();const saved=reload(session).blocks.slice(4);
  assert.deepEqual(saved.map(p=>p.id),order);assert.equal(saved[3].runs[0].italic,true);
});

test('DOCX fitted widths share one group across different runs and survive effect edits',()=>{
  const s=open('fit.docx',documentBytes('<w:p w14:paraId="42130000"><w:r><w:t>北站</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>AB</w:t></w:r></w:p>'));
  const paragraphId=s.ast().word.blocks.at(-1).id;
  const patch=format=>s.apply({kind:'word.setRunFormat',paragraphId,startOffset:0,endOffset:4,format});
  patch({fitWidth:44});
  const effects={glyphGlow:true,glyphDepth:true,glyphShadow:true,glyphReflection:true,
    glyphFill:{color:'#1266AA',endColor:'#332288',transparency:20},glyphOutline:{color:'#112233',width:.5,endColor:'#445566',transparency:30}};
  patch(effects);
  const xml=strFromU8(unzipSync(s.serialize())['word/document.xml']);
  assert.equal([...xml.matchAll(/<w:fitText\b/gu)].length,2);
  assert.match(xml,/<w14:gradFill>/u);assert.match(xml,/<w14:alpha w14:val="80000"/u);
  const runs=reload(s).blocks.at(-1).runs;
  assert.equal(runs[1].italic,true);assert.equal(runs[1].fitWidth,44);
  assert.ok(runs[0].fitGroup);assert.equal(runs[0].fitGroup,runs[1].fitGroup);
  assert.equal(runs[0].glyphOutline.transparency,30);assert.equal(runs[0].glyphFill.transparency,20);
  for(const run of runs){
    assert.equal(run.glyphDepth,true);
    assert.deepEqual(run.glyphShadow,{color:'#000000',direction:45,distance:2,blur:3,alpha:.45});
    assert.deepEqual(run.glyphGlow,{color:'#5385D4',radius:5,alpha:.65});
    assert.deepEqual(run.glyphReflection,{distance:1,alpha:.5,extent:.9});
  }
  assert.throws(()=>patch({glyphFill:{color:'#112233',transparency:101}}));
  patch({fitWidth:null});assert.ok(reload(s).blocks.at(-1).runs.every(run=>run.fitWidth===undefined));
  s.undo();assert.equal(reload(s).blocks.at(-1).runs[0].fitWidth,44);
});

test('DOCX tab stops and section writing direction keep paragraph, document and cell settings separate',()=>{
  const s=documentSession(),word=s.ast().word,paragraphId=word.blocks[0].id;
  const edit=defaultTabStop=>s.apply({kind:'word.setParagraphFormat',paragraphId,defaultTabStop,
    paragraphFormat:{tabStops:[{position:105,alignment:'decimal',leader:'dot'}]}});
  assert.throws(()=>edit(0));edit(44);assert.equal(s.ast().word.defaultTabStop,44);
  s.undo();assert.equal(s.ast().word.defaultTabStop,36);s.redo();
  s.apply({kind:'word.setSectionLayout',sectionId:word.sections[0].id,textDirection:'tbRl'});
  let saved=reload(s);
  assert.equal(saved.sections[0].pageLayout.textDirection,'tbRl');assert.equal(saved.defaultTabStop,44);
  assert.equal(saved.blocks[0].paragraphFormat.tabStops[0].position,105);
  assert.equal(saved.blocks[1].paragraphFormat.tabStops[0].position,36);
  assert.ok(!saved.blocks[0].paragraphFormat.textDirection);
  s.undo();saved=reload(s);assert.equal(saved.sections[0].pageLayout.textDirection,undefined);
});

test('DOCX locally authored diagrams retain semantic nodes, diagram relations and editable caches',()=>{
  const session=documentSession(),afterParagraphId=session.ast().word.blocks[0].id;
  const diagrams=word=>word.blocks.filter(block=>block.diagram);
  const commands=['process','mind','flow'].map(layout=>({kind:'word.insertDiagram',layout,afterParagraphId,
    items:['A','B','C'].map((text,i)=>({text,shape:layout==='flow'&&i===1?'diamond':'roundRect',depth:layout==='mind'&&i?1:0}))}));
  session.apply({kind:'document.batch',commands});
  session.undo();assert.equal(diagrams(session.ast().word).length,0);
  session.redo();
  const original=diagrams(reload(session));
  assert.equal(original.length,3);
  assert.equal(new Set(original.flatMap(block=>Object.values(block.diagram.parts))).size,15);
  const flow=original.find(b=>b.name==='Mokrew flow');
  assert.equal(flow.diagram.nodes.filter(node=>node.type==='node')[1].geometry,'diamond');
  assert.ok(original.every(b=>b.diagram.cachedDrawing?.length>=3));
  const reopened=open('edited.docx',session.serialize());
  const edit={kind:'word.editLocalDiagram',layout:'flow',drawingId:flow.drawingId,items:commands[2].items.slice(0,2)};
  assert.throws(()=>reopened.apply({...edit,layout:'mind'}));
  reopened.apply(edit);
  const result=diagrams(reload(reopened));
  for(const d of result){
    assert.equal(d.diagram.nodes.filter(n=>n.type==='node').length,d.name==='Mokrew flow'?2:3);
    assert.deepEqual(d.diagram.parts,original.find(b=>b.name===d.name).diagram.parts);
  }
});

test('DOCX table of figures can use a TC identifier and retain the filter on refresh',()=>{
  const entries=['A','B'].map((letter,i)=>'<w:p w14:paraId="4214000'+i+'"><w:r><w:t>段落</w:t></w:r>'+
    '<w:fldSimple w:instr="TC &quot;条目'+letter+'&quot; \\f '+letter+'"><w:r><w:t></w:t></w:r></w:fldSimple></w:p>').join('');
  const s=open('entries.docx',documentBytes(entries)),blocks=s.ast().word.blocks;
  const pagination={paragraphs:Object.fromEntries(blocks.map((b,i)=>[b.id,{label:String(i+1)}]))};
  s.apply({kind:'word.insertHeadingContents',afterParagraphId:blocks[0].id,contentsOptions:{entryId:'B',hyperlinks:true},pagination});
  const check=word=>{
    const table=word.contentsTables[0];
    assert.equal(table.headingOptions.entryId,'B');
    const text=word.blocks.filter(b=>table.paragraphIds.includes(b.id)).map(b=>b.text).join('');
    assert.match(text,/条目B/u);assert.doesNotMatch(text,/条目A/u);
  };
  check(reload(s));const tableId=s.ast().word.contentsTables[0].id;
  s.apply({kind:'word.updateHeadingContents',tableId,scope:'all',pagination});check(reload(s));
});

test('DOCX can finish review in one undo step only after resolving every change', () => {
  for (const resolution of ['accept','reject']) {
    const s = documentSession();
    s.apply({kind:'word.setTrackChanges',enabled:true});
    const [a,b] = s.ast().word.blocks;
    const edit = (p,author) => ({kind:'word.setParagraph',paragraphId:p.id,runs:[{text:p.text+'X'}],
      revisionAuthor:author,revisionDate:'2026-12-13T00:00:00Z'});
    s.apply(edit(a,'A'));
    s.apply(edit(b,'B'));
    const ids = s.ast().word.revisions.map(r => r.id);
    assert.equal(ids.length,2);
    const resolve = ids => ({kind:'word.resolveRevisions',scope:{ids},resolution});
    const stop = {kind:'word.setTrackChanges',enabled:false};
    const run = (...commands) => s.apply({kind:'document.batch',commands});
    assert.throws(()=>run(resolve(ids.slice(0,1)),stop),/explicitly/);
    assert.throws(()=>run(stop,edit(b,'C')),/explicitly/);
    assert.throws(()=>run(resolve(ids),stop,edit(b,'C')),/explicitly/);
    assert.deepEqual(s.ast().word.revisions.map(r=>r.id),ids);
    assert.equal(s.ast().word.trackChanges,true);
    run(resolve(ids),stop);
    assert.equal(s.ast().word.trackChanges,false);
    assert.equal(s.ast().word.revisions.length,0);
    s.undo();
    assert.equal(s.ast().word.trackChanges,true);
    assert.deepEqual(s.ast().word.revisions.map(r=>r.id),ids);
    s.redo();
    const saved = reload(s);
    assert.equal(saved.trackChanges,false);
    assert.equal(saved.revisions.length,0);
    assert.equal(saved.blocks[1].text,b.text+(resolution==='accept'?'X':''));
  }
});

test('DOCX comparison distinguishes tables, fields, text boxes, comments and notes without making stories writable', async()=>{
  const {compareWordDocuments}=await import('../packages/growth.document.docx/dist/engine/docxRuntime/wordComparison.js');
  const example=(s)=>({
    blocks:[
      {type:'paragraph',id:'f',text:'1',runs:[{text:'1',field:'SEQ '+s}]},
      {type:'paragraph',id:'b',text:'',runs:[{text:'',image:{drawingKind:'text-box',box:{paragraphs:[{text:s}]}}}]},
      {type:'table',rows:[{cells:[{blocks:[{type:'paragraph',id:'p',text:s,runs:[{text:s}]}]}]}]},
    ],
    comments:[{text:s}],footnotes:[{text:s}],endnotes:[{text:s}],
    sections:[{headers:[{type:'default',blocks:[{type:'paragraph',text:s}]}]}],
  });
  const orig=example('Original');
  const {changes,edits}=compareWordDocuments(orig,example('Revised'),orig);
  assert.deepEqual(changes.map(c=>c.areas?.[0]).sort(),['boxes','comments','fields','notes','notes','stories','tables']);
  for(const change of changes)assert.equal(edits.has(change.id),change.areas[0]==='tables');
});

test('a mixed Word shape keeps its unknown geometry and text fallback when changing its outline', async t => {
  const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
  const file = 'outline.docx', main = 'word/document.xml';
  const session = bytes => {
    const s = open(file, Buffer.from(bytes));
    t.after(() => s.close());
    return s;
  };
  const shape = session(createBlankDocx());
  shape.apply({ kind:'word.insertShape', geometry:'rightArrow', width:150, height:90 });
  const outline = { kind:'word.setImageProperties', drawingId:'1', shapeOutline:{ width:3, color:'#247135' } };
  shape.apply({ ...outline, shapeOutline:{ width:2, color:'#123456' } });
  const parts = unzipSync(shape.save());
  const fallback = '<mc:Fallback><w:t>Original caption</w:t></mc:Fallback>';
  const original = strFromU8(parts[main]).replace('prst="rightArrow"', 'prst="unknownArrow"')
    .replace(/<w:drawing\b[\s\S]*?<\/w:drawing>/u, drawing =>
      '<mc:AlternateContent><mc:Choice Requires="wsh">' + drawing + '</mc:Choice>' + fallback + '</mc:AlternateContent>');
  const archive = xml => zipSync({ ...parts, [main]:strToU8(xml) });
  const input = archive(original);
  const s = session(input);
  s.apply(outline);
  const saved = s.save();
  assert.equal(strFromU8(unzipSync(saved)[main]), original.replace('w="25400"', 'w="38100"').replace('123456', '247135'));
  assert.ok(s.undo());
  assert.deepEqual(Buffer.from(s.save()), Buffer.from(input));
  assert.ok(s.redo());
  const reopened = session(saved);
  const item = reopened.read({scope:'drawings',id:'1'}).word.item;
  assert.equal(item.geometry, 'unknownArrow');
  assert.equal(item.stroke, '#247135');

  const indented = original.replace('<a:srgbClr val="123456"/>', '\n  <a:srgbClr val="123456"/>\n');
  const colorOnly = session(archive(indented));
  colorOnly.apply({ ...outline, shapeOutline:{ color:'#123abc' } });
  assert.equal(strFromU8(unzipSync(colorOnly.save())[main]), original.replace('123456','123ABC'));

  // A preset may inherit its outline, or carry only native line-style properties.
  const outlineTag = /<a:ln\b[\s\S]*?<\/a:ln>/u;
  for (const initialLine of ['', '<a:ln><a:noFill/></a:ln>', '<a:ln cap="rnd"><a:prstDash val="dash"/></a:ln>']) {
    const xml = original.replace(outlineTag, initialLine);
    const candidate = session(archive(xml));
    candidate.apply(outline);
    const output = candidate.save();
    const updated = strFromU8(unzipSync(output)[main]);
    assert.equal(updated.replace(outlineTag, initialLine), xml);
    if (initialLine.includes('prstDash')) {
      assert.match(updated, /<a:ln\b[^>]*cap="rnd"/u);
      assert.ok(updated.includes('<a:prstDash val="dash"/>'));
    }
    assert.equal(session(output).read({scope:'drawings',id:'1'}).word.item.stroke, '#247135');
  }

  // Replacing an opaque color transform would lose data. Reject it atomically.
  const opaque = archive(original.replace('<a:srgbClr val="123456"/>',
    '<a:srgbClr val="123456"><a:shade val="75000"/></a:srgbClr>'));
  const locked = session(opaque);
  assert.throws(() => locked.apply(outline), {code:'docx-text-extension-loss'});
  assert.deepEqual(Buffer.from(locked.save()), Buffer.from(opaque));
  assert.equal(locked.undo(), false);
  locked.apply({ ...outline, shapeOutline:{ width:4 } });
  assert.equal(strFromU8(unzipSync(locked.save())[main]),
    strFromU8(unzipSync(opaque)[main]).replace('w="25400"', 'w="50800"'));
});
