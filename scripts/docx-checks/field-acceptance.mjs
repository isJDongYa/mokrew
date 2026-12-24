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
import { documentCheck, installed, buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { test, after } from 'node:test';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import { linkedFieldFixtures, clearance } from '../docx-linked-field-cases.mjs';
import { clock, fieldFormatCopy, formats } from '../docx-field-format-cases.mjs';
import { databaseFixtures, expectedRows } from '../docx-database-cases.mjs';

const checkFiles = documentCheck('docx', 'field-acceptance');
// Exercise field semantics through native DOCX sessions, including failures that
// must preserve the source cache. All linked inputs are explicitly supplied.
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root=checkFiles.root;
const input=join(root,'__echoink_document_fixtures__','docx');
const output=checkFiles.output;

const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const report={tree:buildId(),samples:{},cases:[]};
after(()=>writeFileSync(join(output,'field-acceptance.json'),JSON.stringify(report,null,2)));
function read(name){
  const bytes=readFileSync(join(input,name));
  report.samples[name]=hash(bytes);
  return bytes;
}
const template=read('docx-40-field-register.docx');
const xml=s=>s.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
const text=value=>'<w:r><w:t xml:space="preserve">'+xml(value)+'</w:t></w:r>';
const p=runs=>'<w:p>'+runs+'</w:p>';
const simple=(code,cache='OLD')=>'<w:fldSimple w:instr="'+xml(code)+'">'+text(cache)+'</w:fldSimple>';
const code=part=>'<w:r><w:instrText xml:space="preserve">'+xml(part)+'</w:instrText></w:r>';
const delim=name=>'<w:r><w:fldChar w:fldCharType="'+name+'"/></w:r>';
const complex=(codes,cache='OLD')=>delim('begin')+codes+delim('separate')+text(cache)+delim('end');
const fields=list=>list.map(instruction=>p(simple(instruction))).join('');
const refresh={kind:'word.refreshFields',report:true,locale:'en-US',now:'2026-12-31T23:59:59Z',timeZone:'UTC'};
function variant(body,changes={},bytes=template){
  const parts=unzipSync(bytes);
  // The source predates schema-clean fixtures. Normalize only the test copy
  // before opening it so post-edit validation can require zero issues.
  if(bytes===template){
    const settings='word/settings.xml';
    let source=Buffer.from(parts[settings]).toString();
    const vars=source.match(/<w:docVars>[\s\S]*?<\/w:docVars>/u)[0];
    source=source.replace(vars,'').replace('<w:rsids>',vars+'<w:rsids>').replace('<w:zoom ','<w:zoom w:percent="100" ');
    assert.ok(source.includes(vars));
    parts[settings]=Buffer.from(source);
  }
  const path='word/document.xml';
  if(body!==undefined) parts[path]=Buffer.from(Buffer.from(parts[path]).toString().replace(/<w:body>[\s\S]*?<\/w:body>/u,
    ()=>'<w:body>'+body+'</w:body>'));
  for(const [name,change] of Object.entries(changes)){
    const original=Buffer.from(parts[name]).toString();
    const updated=change(original);
    assert.notEqual(original,updated,name);
    parts[name]=Buffer.from(updated);
  }
  return Buffer.from(zipSync(parts,{mtime:new Date('2026-12-01T00:00:00Z')}));
}
const setup=(list,changes,extra='')=>open('record.docx',variant(extra+fields(list),changes));
const all=s=>s.ast().word.fields.filter(f=>f.sourcePartPath==='word/document.xml');
const results=s=>all(s).map(f=>f.result);
const cache=s=>all(s).map(({instruction,result,href})=>({instruction,result,href}));
function edit(s,command,changed=true){
  const before=s.ast(),bytes=s.serialize();
  const receipt=s.apply(command),after=s.ast();
  assert.equal(receipt.changed,changed,command.kind);
  if(changed){
    assert.ok(s.undo()&&s.ast()===before);
    assert.ok(Buffer.from(s.serialize()).equals(bytes));
    assert.ok(s.redo()&&s.ast()===after);
  }else assert.equal(before,after);
  return receipt;
}
function refuses(s,command,pattern){
  const before=s.ast(),bytes=s.serialize();
  assert.throws(()=>s.apply(command),pattern);
  assert.equal(s.ast(),before);
  assert.ok(Buffer.from(s.serialize()).equals(bytes));
}
async function cold(s,name,detail={},validate=true){
  const expected=cache(s), saved=s.save();
  s.close();
  writeFileSync(join(output,name+'.docx'),saved);
  const r=open(name+'.docx',readFileSync(join(output,name+'.docx')));
  assert.deepEqual(cache(r),expected);
  if(validate){
    const schema=await r.validateSchema();
    assert.equal(schema.issueCount,0,JSON.stringify(schema.issues?.slice(0,3)));
  }
  report.cases.push({name,sha256:hash(saved),fields:expected,...detail});
  return r;
}

test('WF-010/026/049/080 COMPARE and IF evaluate nested quoted operands without changing escapes',async()=>{
  const nested=(a,b,yes,no)=>p(complex(code(' IF ')+complex(code(' COMPARE '+a+' = '+b+' '))+
    code(' = 1 "'+yes+'" "'+no+'" ')));
  const body=fields(['COMPARE 10 > 2','COMPARE "A A" = "A B"','COMPARE "A A" = "A A"',
    'IF 2 > 1 "true choice" "false choice"','IF 2 < 1 "true choice" "false choice"',
    'QUOTE "test"','QUOTE "two words" " and \\"quoted\\""'])+
    nested('2','02','pass here','fail here')+nested('"a b"','"a c"','fail here','pass here')+
    p(complex(code(' QUOTE "pre-" ')+complex(code(' QUOTE "nested text" '))+code(' "-post" ')));
  const s=open('conditional.docx',variant(body));
  const receipt=edit(s,refresh);
  assert.deepEqual(receipt.diagnostics.map(d=>d.reason),all(s).map(f=>f.hiddenByParent?'field-unchanged':'field-updated'));
  assert.deepEqual(all(s).filter(f=>!f.hiddenByParent).map(f=>f.result),
    ['1','0','1','true choice','false choice','test','two words and "quoted"','pass here','pass here','pre-nested text-post']);
  // A full refresh computes nested operands in memory. An explicit
  // selection also writes the instruction caches for these hidden fields.
  edit(s,{...refresh,fieldIds:all(s).filter(f=>f.hiddenByParent).map(f=>f.id)});
  assert.deepEqual(all(s).filter(f=>f.hiddenByParent).map(f=>f.result),['1','0','nested text']);
  (await cold(s,'conditional')).close();
});

test('WF-014/066/004/031/069/070/071/079 read typed properties and explicitly scoped profile data',async()=>{
  const list=['TITLE','DOCPROPERTY Title','DOCPROPERTY Score \\# "000"','DOCPROPERTY Checked','DOCPROPERTY Missing',
    'AUTHOR','LASTSAVEDBY','USERADDRESS','USERINITIALS','USERNAME','INFO AUTHOR','INFO Subject','INFO Unknown','INFO USERNAME'];
  const heading=p('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'+text('First heading'));
  const s=setup(list,{},heading);
  assert.equal(s.ast().word.blocks[0].outlineLevel,0);
  const initial=['West Reach Field Register','West Reach Field Register','OLD','OLD','OLD','Rina Patel',
    'Sofia Herrera','OLD','OLD','OLD','Rina Patel','Reservoir instrument verification','OLD','OLD'];
  const unauthorised=edit(s,refresh);
  assert.deepEqual(results(s),initial);
  assert.equal(unauthorised.diagnostics.filter(d=>d.reason==='field-unsupported-or-unresolved').length,8);
  edit(s,{kind:'word.setCoreProperty',name:'title',value:'New registry'});
  edit(s,{kind:'word.setCoreProperty',name:'creator',value:'Document owner'});
  edit(s,{kind:'word.setCustomProperty',name:'Score',valueType:'i4',value:7});
  edit(s,{kind:'word.setCustomProperty',name:'Checked',valueType:'bool',value:false});
  assert.deepEqual(results(s),initial);
  const profile={name:'Local editor',address:'Office 12',initials:'LE'};
  edit(s,{...refresh,userProfile:profile});
  const changed=['New registry','New registry','007','False','OLD','Document owner','Sofia Herrera',
    'Office 12','LE','Local editor','Document owner','Reservoir instrument verification','OLD','OLD'];
  assert.deepEqual(results(s),changed);
  const again=await cold(s,'properties',{before:initial});
  assert.equal(again.ast().container.properties.custom.find(p=>p.name==='Score').value,7);
  assert.equal(again.ast().container.properties.custom.find(p=>p.name==='Checked').value,false);
  const rejected=edit(again,refresh,false);
  for(const index of [7,8,9])assert.equal(rejected.diagnostics[index].reason,'field-unsupported-or-unresolved');
  edit(again,{...refresh,userProfile:{name:'New editor',initials:'NE',address:'Office 16'}});
  assert.deepEqual(results(again),changed.with(7,'Office 16').with(8,'NE').with(9,'New editor'));
  (await cold(again,'new-profile')).close();
});

test('WF-015/030/060 variables and metadata distinguish new values from empty and absent',async()=>{
  const settings='word/settings.xml',core='docProps/core.xml';
  const s=setup(['DOCVARIABLE PressureStage','DOCVARIABLE Empty','DOCVARIABLE Missing','KEYWORDS','SUBJECT'],
    {[settings]:v=>v.replace('</w:docVars>','<w:docVar w:name="Empty" w:val=""/></w:docVars>')});
  edit(s,refresh);
  assert.deepEqual(results(s),['7','','OLD','west reach; pressure gauge','Reservoir instrument verification']);
  const old=s.save(), initial=results(s);
  s.close();
  const next=variant(undefined,{
    [settings]:v=>v.replace('w:val="7"/>','w:val="11"/>'),
    [core]:v=>v.replace('west reach; pressure gauge','').replace('Reservoir instrument verification','Updated subject'),
  },old);
  const r=open('changed-properties.docx',next);
  assert.deepEqual(results(r),initial);
  assert.deepEqual(r.readPart('word/theme/theme1.xml'),Buffer.from(unzipSync(old)['word/theme/theme1.xml']));
  const receipt=edit(r,refresh);
  assert.equal(receipt.diagnostics[2].reason,'field-unsupported-or-unresolved');
  assert.deepEqual(results(r),['11','','OLD','','Updated subject']);
  (await cold(r,'variables',{before:initial})).close();
});

test('WF-011/013/016/047/052/065 metadata and clock fields use distinct times, preview is pure',async()=>{
  const times=['CREATEDATE','SAVEDATE','PRINTDATE','DATE','TIME'].map(key=>key+' \\@ "yyyy-MM-dd HH:mm"');
  const s=setup([...times,'EDITTIME','REVNUM']);
  const first=['2026-04-19 09:30','2026-11-28 16:05','2026-11-22 12:10','2026-12-31 23:59','2026-12-31 23:59','45','14'];
  edit(s,refresh);
  assert.deepEqual(results(s),first);
  const pending=s.serialize();
  s.preview(); s.preview();
  assert.ok(Buffer.from(s.serialize()).equals(pending));
  const r=await cold(s,'clock-original');
  assert.equal(r.ast().container.properties.core.revision,'14');
  assert.equal(r.ast().container.properties.extended.TotalTime,45);
  edit(r,{...refresh,timeZone:'Asia/Shanghai'});
  assert.deepEqual(results(r),first.with(3,'2027-01-01 07:59').with(4,'2027-01-01 07:59'));
  const written=r.save();
  r.close();
  const copy=variant(undefined,{'docProps/core.xml':v=>v.replace('2026-11-28T16:05:00Z','2026-12-31T15:10:00Z')
    .replace(/<cp:lastPrinted>.*?<\/cp:lastPrinted>/u,'')},written);
  const other=open('clock.docx',copy);
  const receipt=edit(other,{...refresh,now:'2027-01-01T00:01:01Z'});
  assert.equal(receipt.diagnostics[2].reason,'field-unsupported-or-unresolved');
  assert.deepEqual(results(other),first.with(1,'2026-12-31 15:10').with(3,'2027-01-01 00:01').with(4,'2027-01-01 00:01'));
  (await cold(other,'clock-unprinted')).close();
});

test('WF-056 SEQ counters remain independent across restart and repeat, even for selective updates',async()=>{
  const s=setup(['SEQ Figure','SEQ Figure','SEQ Table','SEQ Figure \\r 12','SEQ Figure \\c','SEQ Figure','SEQ Table']);
  edit(s,{...refresh,fieldIds:[all(s)[5].id]});
  assert.deepEqual(results(s),['OLD','OLD','OLD','OLD','OLD','13','OLD']);
  edit(s,refresh);
  assert.deepEqual(results(s),['1','2','1','12','12','13','2']);
  (await cold(s,'sequence')).close();
});

test('WF-017/018/064 confirmed byte size and path caches survive unsaved edits, save and reopen',async()=>{
  const body=fields(['FILENAME','FILENAME \\p','TEMPLATE','TEMPLATE \\p','FILESIZE','FILESIZE \\k','FILESIZE \\m']);
  const bytes=variant(body,{'docProps/app.xml':v=>v.replace('WestReach.dotx','/Forms/Check.dotx')});
  const size=n=>[String(n),String(Math.round(n/1024)),String(Math.round(n/1048576))];
  const s=open('/Records/record.docx',bytes);
  edit(s,refresh);
  const initial=['record.docx','/Records/record.docx','Check.dotx','/Forms/Check.dotx',...size(bytes.length)];
  assert.deepEqual(results(s),initial);
  edit(s,{kind:'word.insertParagraph',text:'Unsaved text '.repeat(500)});
  assert.notEqual(s.serialize().length,bytes.length);
  edit(s,{...refresh,sourceByteLength:12},false);
  assert.deepEqual(results(s),initial);
  const confirmed=s.save();
  edit(s,refresh);
  assert.deepEqual(results(s),[...initial.slice(0,4),...size(confirmed.length)]);
  const newBytes=s.save();
  s.close();
  const moved=open('/Archive/copy.docx',newBytes);
  edit(moved,refresh);
  assert.deepEqual(results(moved),['copy.docx','/Archive/copy.docx','Check.dotx','/Forms/Check.dotx',...size(newBytes.length)]);
  (await cold(moved,'file-context',{initial,confirmed:confirmed.length})).close();
  const noPath=setup(['FILENAME','FILENAME \\p','TEMPLATE','TEMPLATE \\p'],
    {'docProps/app.xml':v=>v.replace('<Template>WestReach.dotx</Template>','')});
  edit(noPath,refresh);
  assert.deepEqual(results(noPath),['record.docx','OLD','OLD','OLD']);
  (await cold(noPath,'file-context-no-path')).close();
});

test('WF-023/025/045/051 bookmark move, rename, link label update and deletion preserve independent targets',async()=>{
  const prefix=p('<w:bookmarkStart w:id="1" w:name="Mark"/>'+text('target')+'<w:bookmarkEnd w:id="1"/>')+p(text('new page'));
  const s=setup(['REF Mark','PAGEREF Mark \\h','GOTOBUTTON Mark "Go"','HYPERLINK \\l "Mark"',
    'HYPERLINK "https://example.invalid/guide"'],{},prefix);
  const mark=()=>s.ast().word.bookmarks[0];
  const page=n=>({...refresh,pagination:{count:2,paragraphs:{[mark().startParagraphId]:{number:n,label:String(n)}}}});
  edit(s,page(1));
  assert.deepEqual(results(s),['target','1','Go','OLD','OLD']);
  assert.deepEqual(all(s).slice(1).map(f=>f.href),['#Mark','#Mark','#Mark','https://example.invalid/guide']);
  for(const i of [3,4]){
    const old=all(s)[i];
    edit(s,{kind:'word.updateField',fieldId:old.id,result:i===3?'Local':'External'});
    assert.equal(all(s)[i].instruction,old.instruction);
    assert.equal(all(s)[i].href,old.href);
  }
  edit(s,{kind:'word.moveParagraphs',paragraphIds:[mark().startParagraphId],targetParagraphId:s.ast().word.blocks[1].id,position:'after'});
  assert.equal(s.ast().word.blocks[1].id,mark().startParagraphId);
  edit(s,page(2));
  assert.deepEqual(results(s),['target','2','Go','Local','External']);
  edit(s,{kind:'word.renameBookmark',bookmarkId:mark().id,name:'Moved'});
  assert.deepEqual(all(s).slice(0,4).map(f=>f.instruction.includes('Moved')),[true,true,true,true]);
  assert.deepEqual(all(s).slice(1).map(f=>f.href),['#Moved','#Moved','#Moved','https://example.invalid/guide']);
  const reloaded=await cold(s,'moved-anchor');
  edit(reloaded,{kind:'word.deleteBookmark',bookmarkId:reloaded.ast().word.bookmarks[0].id});
  const receipt=edit(reloaded,refresh,false);
  assert.deepEqual(receipt.diagnostics.slice(0,3).map(d=>d.reason),Array(3).fill('field-bookmark-missing'));
  assert.deepEqual(results(reloaded),['target','2','Go','Local','External']);
  (await cold(reloaded,'missing-anchor',{reasons:receipt.diagnostics.map(d=>d.reason)})).close();
});

test('WF-012 DATABASE authorizes only the named source, retains previous table when offline and maps columns',async()=>{
  const [file,sourceName]=databaseFixtures,bytes=read(file),s=open(file,bytes);
  const [field]=s.ast().word.databaseFields;
  const command={kind:'word.refreshDatabaseField',fieldId:field.id,sourceName,base64:read(sourceName).toString('base64')};
  refuses(s,{...command,sourceName:'other.csv'},/source named/iu);
  refuses(s,{...command,base64:''},/source|data|empty|file/iu);
  assert.match(s.readPart('word/document.xml').toString(),/Previous cache/u);
  edit(s,command);
  const reopened=await cold(s,'database',{sourceName});
  const rows=reopened.ast().word.blocks.find(b=>b.type==='table').rows.map(row=>row.cells.map(c=>c.blocks.map(b=>b.text).join('')));
  assert.deepEqual(rows,expectedRows);
  assert.equal(reopened.ast().word.databaseFields[0].instruction,field.instruction);
  refuses(reopened,{...command,fieldId:reopened.ast().word.databaseFields[0].id,base64:undefined},/source|data|empty|file/iu);
  reopened.close();
});

test('WF-027/028/032 authorized local picture, text and link cache survive failures and source changes',async()=>{
  const [file,sourceName,picture]=linkedFieldFixtures;
  const s=open(file,read(file));
  const selected=(session,opcode,name)=>all(session).find(f=>f.instruction.startsWith(opcode+' ')&&f.linked?.name===name);
  const change=(session,opcode,name,bytes)=>({kind:'word.refreshLinkedField',fieldId:selected(session,opcode,name).id,
    sourceName:name,base64:bytes?.toString('base64')});
  for(const [op,name] of [['INCLUDEPICTURE',picture],['INCLUDETEXT',sourceName],['LINK',sourceName]]){
    refuses(s,change(s,op,name),/file data/iu);
    refuses(s,{...change(s,op,name,read(name)),sourceName:'wrong.docx'},/file named/iu);
    edit(s,change(s,op,name,read(name)));
  }
  const r=await cold(s,'linked');
  const image=()=>r.ast().word.blocks.find(b=>b.id===selected(r,'INCLUDEPICTURE',picture).paragraphId).runs[0].image;
  assert.deepEqual(r.readPart(image().resourceId),read(picture));
  assert.equal(image().width,320);
  for(const [op,name] of [['INCLUDEPICTURE',picture],['INCLUDETEXT',sourceName],['LINK',sourceName]]){
    if(name!==picture)assert.equal(selected(r,op,name).result,clearance);
    refuses(r,change(r,op,name),/file data/iu);
  }
  const self=selected(r,'INCLUDETEXT',sourceName);
  edit(r,{kind:'word.updateField',fieldId:self.id,instruction:'INCLUDETEXT "linked.docx"'});
  refuses(r,change(r,'INCLUDETEXT','linked.docx',r.serialize()),/循环引用/u);
  assert.equal(selected(r,'INCLUDETEXT','linked.docx').result,clearance);
  const other='updated.docx';
  const modified=variant(p(text('outside')+'<w:bookmarkStart w:id="3" w:name="Inside"/>'+text('only this')+
    '<w:bookmarkEnd w:id="3"/>'+text('after')));
  edit(r,{kind:'word.updateField',fieldId:selected(r,'LINK',sourceName).id,
    instruction:'LINK Word.Document.12 "updated.docx" Inside \\t'});
  refuses(r,change(r,'LINK',other,read(sourceName)),/bookmark/iu);
  assert.equal(selected(r,'LINK',other).result,clearance);
  edit(r,change(r,'LINK',other,modified));
  const saved=await cold(r,'linked-updated');
  assert.equal(selected(saved,'LINK',other).result,'only this');
  saved.close();
});

async function mergeTemplate(body,name){
  const s=open(name+'.docx',variant(body));
  const data=['Key,Family,Given,Town,Street,Action',
    'A,Smith,Ava,Oak,1 Grove,Include',
    'B,Brown,Ben,Elm,2 Park,Skip',
    'C,Wong,,,3 Hill,Include',
    'D,,,,4 Place,Include'].join('\r\n');
  edit(s,{kind:'word.setMailMergeSource',sourceName:'fields.csv',dataBase64:Buffer.from(data).toString('base64')});
  edit(s,{kind:'word.setMailMergeMappings',mappings:{'First Name':'Given','Last Name':'Family','Address 1':'Street',City:'Town'}});
  return cold(s,name);
}
test('WF-001/024/035/036/037 address, greeting, affixes, mapped, empty and missing values preserve row identity',async()=>{
  const list=['ADDRESSBLOCK','GREETINGLINE \\e "Hello,"','MERGEFIELD Given \\b "[" \\f "]"',
    'MERGEFIELD "Last Name" \\m','MERGEFIELD Missing','MERGEREC','MERGESEQ'];
  const s=await mergeTemplate(fields(list),'merge-mapping');
  const rows=[0,2,3];
  const before=s.serialize();
  const expected=[['Ava Smith\n1 Grove\nOak','Dear Ava Smith,','[Ava]','Smith','OLD','1','1'],
    ['Wong\n3 Hill','Dear Wong,','','Wong','OLD','3','2'],
    ['4 Place','Hello,','','','OLD','4','3']];
  for(const [index,row] of rows.entries()){
    const projected=s.previewMailMerge({rows,index});
    assert.equal(projected.mailMergePreview.record,row);
    assert.deepEqual(projected.mailMergePreview.unresolvedFields,[all(s)[4].id]);
    assert.deepEqual(projected.word.blocks.map(b=>b.text),expected[index]);
    assert.ok(Buffer.from(s.serialize()).equals(before));
  }
  assert.throws(()=>s.exportMailMerge({destination:'combined',rows}),/unmapped/iu);
  assert.ok(Buffer.from(s.serialize()).equals(before));
  edit(s,{...refresh,mailMerge:{rows,index:1}});
  assert.deepEqual(results(s),expected[1]);
  (await cold(s,'merge-selected',{rows,expected})).close();
});

test('WF-038/039 NEXT and NEXTIF use only the selected rows and stop past the last recipient',async()=>{
  const s=await mergeTemplate(fields(['MERGEFIELD Key','NEXTIF 2 < 1','MERGEFIELD Key',
    'NEXTIF 2 > 1','MERGEFIELD Key','NEXT','MERGEFIELD Key','NEXT','MERGEFIELD Key','MERGEREC']),'merge-cursor');
  const rows=[0,2,3];
  const expected=['A','','A','','C','','D','','',''];
  assert.deepEqual(s.previewMailMerge({rows,index:0}).word.blocks.map(b=>b.text),expected);
  assert.deepEqual(s.previewMailMerge({rows,index:2}).word.blocks.map(b=>b.text),['D','','D','','','','','','','']);
  edit(s,{...refresh,mailMerge:{rows,index:0}});
  assert.deepEqual(results(s),expected);
  (await cold(s,'merge-boundary',{rows})).close();
});

test('WF-058 SKIPIF respects record selection and compacts exported sequence numbers',async()=>{
  const s=await mergeTemplate(p(complex(code(' SKIPIF ')+complex(code(' MERGEFIELD Action '))+code(' = "Skip" ')))+
    p(text('Person ')+simple('MERGEFIELD Key')+text(' row ')+simple('MERGEREC')+text(' item ')+simple('MERGESEQ')),'merge-filter');
  const rows=[0,1,3],before=s.serialize();
  assert.deepEqual(rows.map((_,index)=>s.previewMailMerge({rows,index}).mailMergePreview.skipped),[false,true,false]);
  const file=s.exportMailMerge({destination:'combined',rows});
  assert.equal(file.count,2);
  const merged=open(file.name,Buffer.from(file.base64,'base64'));
  const lines=merged.ast().word.blocks.map(b=>b.text).filter(Boolean);
  assert.deepEqual(lines,['Person A row 1 item 1','Person D row 4 item 2']);
  assert.ok(Buffer.from(s.serialize()).equals(before));
  (await cold(merged,'merge-export',{rows,lines})).close();
  s.close();
});

test('WF-040 NOTEREF follows actual converted markers and respects page and section restart formats',async()=>{
  function marked(name,ids){
    return variant(undefined,{
      // Clean unrelated legacy settings and signed chart IDs before opening
      // the private copies, as for the field-register template above.
      'word/settings.xml':v=>v.replace('<w:zoom ','<w:zoom w:percent="100" '),
      ...(name.startsWith('docx-52-')?{'word/charts/inspection-pressure.xml':v=>v
        .replaceAll('val="-2068027336"','val="2226939960"').replaceAll('val="-2113994440"','val="2180972856"')}:{}),
      'word/document.xml':xml=>{
      for(const n of ids){
        const ref='<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="'+n+'"/></w:r>';
        assert.ok(xml.includes(ref));
        xml=xml.replace(ref,'<w:bookmarkStart w:id="'+(300+n)+'" w:name="Note'+n+'"/>'+ref+'<w:bookmarkEnd w:id="'+(300+n)+'"/>');
      }
      return xml.replace('<w:body>','<w:body>'+fields(ids.map(n=>'NOTEREF Note'+n)));
    }},read(name));
  }
  const file='docx-52-caption-note-register.docx';
  const s=open(file,marked(file,[7,8]));
  const targets=session=>all(session).filter(f=>f.instruction.startsWith('NOTEREF Note'));
  const labels=session=>targets(session).map(f=>f.result);
  const update=session=>({...refresh,fieldIds:targets(session).map(f=>f.id)});
  edit(s,update(s));
  assert.deepEqual(labels(s),['1','2']);
  edit(s,{kind:'word.convertFootnoteToEndnote',noteId:'7'});
  const marker=session=>session.ast().word.blocks.find(b=>b.id===session.ast().word.bookmarks.find(m=>m.name==='Note7').startParagraphId)
    .runs.find(r=>r.noteReference).noteReference;
  assert.deepEqual(marker(s),{noteId:'8',noteType:'endnote'});
  edit(s,update(s));
  assert.deepEqual(labels(s),['i','1']);
  const reloaded=await cold(s,'converted-notes');
  assert.deepEqual(marker(reloaded),{noteId:'8',noteType:'endnote'});
  reloaded.close();
  const sample='comparison-footnote-numbering-scopes.docx';
  const other=open(sample,marked(sample,[1,3,4,2,5,6,7,8,9]));
  edit(other,update(other));
  assert.deepEqual(labels(other),['OLD','OLD','OLD','OLD','G','H','10','11','12']);
  const paragraphs={};
  for(const [i,b] of other.ast().word.blocks.filter(b=>b.runs?.some(run=>run.noteReference)).entries()){
    const physical=i<2?1:i<4?2:3;
    paragraphs[b.id]={physical,label:'1',section:1,sectionPages:3};
  }
  edit(other,{...update(other),pagination:{count:3,paragraphs}});
  assert.deepEqual(labels(other),['iv','v','iv','v','G','H','10','11','12']);
  (await cold(other,'note-scopes')).close();
});

test('WM-31 raw syntax, deleted fields, cross-paragraph results and invalid boundaries remain distinguishable after refresh',async()=>{
  const begin=delim('begin'), sep=delim('separate'), end=delim('end');
  const dirty=begin.replace('w:fldCharType','w:dirty="1" w:fldCharType');
  const locked=dirty.replace('w:dirty','w:fldLock="1" w:dirty');
  const deleted='<w:del w:id="73" w:author="Field test">'+begin+
    code(' = 70 + 7 ').replaceAll('instrText','delInstrText')+sep+
    text('Deleted result').replaceAll('w:t','w:delText')+end+'</w:del>';
  const crossing=p(text('before ')+dirty+code('   QUO'))+p(code('TE "preserved"   ')+sep+text('First line'))+
    p(text('Second line')+end+text(' after')+simple(' = 4 + 7 '));
  const nested=complex(code(' IF ')+complex(code(' = 1 + 2 '),'3')+code(' = 3 "YES" "NO" '));
  const body=p(simple('  =  1 + 2   '))+p(dirty+code('  =  6')+code(' *  7   ')+sep+text('old')+end)+
    p(locked+code(' = 19 ')+sep+text('Retained')+end)+p(deleted)+p(nested)+crossing+
    p(begin+code(' = 7 + 8 ')+end)+p(begin+code(' = 3 * 6 ')+sep+text('Part A')+sep+text('Part B')+end)+
    p(sep+text('orphan result')+end)+p(begin+code(' = 9 ')+sep+text('Unclosed result'));
  const bytes=variant(body);
  const s=open('field-boundaries.docx',bytes);
  const inspect=(doc,updated)=>{
    const list=all(doc);
    const lookup=instruction=>list.find(f=>f.instruction===instruction);
    const raw=lookup('=  1 + 2');
    assert.equal(raw.rawInstruction,'  =  1 + 2   ');
    assert.equal(raw.result,updated?'3':'OLD');
    const parts=lookup('=  6 *  7');
    assert.deepEqual(parts.instructionSegments,['  =  6',' *  7   ']);
    assert.equal(parts.result,updated?'42':'old');
    assert.equal(!!parts.dirty,!updated);
    const unchanged=lookup('= 19');
    assert.equal(unchanged.locked,true);
    assert.equal(unchanged.dirty,true);
    assert.equal(unchanged.result,'Retained');
    const deleted=lookup('= 70 + 7');
    assert.equal(deleted.result,'Deleted result');
    assert.equal(deleted.preserveReason,'field-deleted');
    const outer=list.find(field=>field.instruction.startsWith('IF '));
    assert.deepEqual(outer.nestedFieldIds,[lookup('= 1 + 2').id]);
    assert.equal(outer.result,updated?'YES':'OLD');
    const span=lookup('QUOTE "preserved"');
    assert.notEqual(span.paragraphId,span.endParagraphId);
    assert.deepEqual(span.instructionSegments,['   QUO','TE "preserved"   ']);
    assert.equal(span.result,'First line\nSecond line');
    assert.equal(span.preserveReason,'field-cross-paragraph');
    const marked=doc.ast().word.blocks.filter(b=>b.runs?.some(run=>run.fieldId===span.id));
    assert.equal(marked.length,2);
    assert.equal(marked.at(-1).id,span.endParagraphId);
    assert.equal(lookup('= 4 + 7').result,updated?'11':'OLD');
    assert.equal(lookup('= 7 + 8').result,updated?'15':'');
    assert.equal(lookup('= 3 * 6').preserveReason,'field-invalid-boundary');
    assert.equal(lookup('= 3 * 6').result,'Part APart B');
    assert.equal(lookup('= 9'),undefined);
    const reasons=doc.ast().word.fieldDiagnostics.map(issue=>issue.reason);
    assert.deepEqual(reasons,['duplicate-separate','unmatched-separate','unmatched-end','unclosed-begin']);
    const view=doc.read({scope:'fields'}).word;
    assert.deepEqual(view.diagnostics.items.map(issue=>issue.reason),reasons);
    const detail=doc.read({scope:'fields',id:span.id}).word;
    assert.equal(detail.dependencies.reason,'field-cross-paragraph');
    assert.deepEqual(detail.syntax.items.map(item=>item.text),span.instructionSegments);
    assert.equal(detail.field.endParagraphId,span.endParagraphId);
    assert.deepEqual(detail.syntax.boundaries.map(b=>[b.kind,b.ordinal,b.paragraphId]),
      [['begin',0,span.paragraphId],['separate',0,marked[0].id],['end',0,span.endParagraphId]]);
    return {fields:list.map(({id,instruction,rawInstruction,result,instructionSegments,paragraphId,endParagraphId,
      preserveReason,dirty,locked,nestedFieldIds,boundaries})=>({id,instruction,rawInstruction,result,instructionSegments,
        paragraphId,endParagraphId,preserveReason,dirty,locked,nestedFieldIds,boundaries:boundaries?.map(({kind,ordinal,paragraphId})=>({kind,ordinal,paragraphId}))})),reasons};
  };
  const prior=inspect(s,false);
  for(const field of all(s).filter(item=>item.preserveReason)){
    refuses(s,{kind:'word.updateField',fieldId:field.id,result:'unsafe'},/preserved/u);
    refuses(s,{kind:'word.deleteField',fieldId:field.id},/preserved/u);
  }
  const receipt=edit(s,refresh);
  const checked=inspect(s,true);
  const main=s.readPart('word/document.xml').toString();
  for(const literal of ['  =  6',' *  7   ','   QUO','TE "preserved"   ',' = 70 + 7 '])assert.ok(main.includes('>'+xml(literal)+'</')||main.includes('>'+literal+'</'),literal);
  assert.ok(main.includes('w:delInstrText')&&main.includes('w:delText'));
  const reopened=await cold(s,'WM-31',{prior,checked,decisions:receipt.diagnostics},false);
  assert.deepEqual(inspect(reopened,true),checked);
  reopened.close();
});

for(const asComplex of [false,true]) test('WM-33 FD-08 format switches round-trip with fixed time and locale '+(asComplex?'complex':'simple'),async()=>{
  const s=open('format.docx',fieldFormatCopy(template,asComplex));
  const instructions=formats.map(row=>row[1]);
  const expected=formats.map(row=>row[2]);
  assert.deepEqual(all(s).map(f=>f.instruction),instructions);
  assert.deepEqual(results(s),expected.map(()=>'OLD'));
  const receipt=edit(s,clock);
  const cases=formats.map(([label,instruction,expected],i)=>({label,instruction,expected,actual:all(s)[i].result,
    reason:receipt.diagnostics[i].reason}));
  assert.deepEqual(cases.filter(item=>item.actual!==item.expected),[]);
  const inspect=doc=>{
    assert.deepEqual(results(doc),expected);
    assert.deepEqual(all(doc).map(f=>f.instruction),instructions);
    const run=index=>doc.ast().word.blocks[index].runs.find(r=>r.fieldId===all(doc)[index].id);
    assert.equal(run(18).bold,true);
    assert.equal(run(18).color,'#175C91');
    const font=run(19);
    if(asComplex)assert.equal(font.italic,true);
    else assert.equal(font.bold,true);
    assert.equal(font.color,asComplex?'#9B3253':'#175C91');
    const stale=all(doc).at(-1);
    assert.equal(stale.dirty,true);
    const detail=doc.read({scope:'fields',id:stale.id}).word;
    assert.equal(detail.dependencies.reason,'field-format-unsupported');
    return {resultStyle:run(18).color,codeStyle:font.color,preserved:detail.dependencies.reason};
  };
  const checked=inspect(s);
  assert.deepEqual(receipt.diagnostics.map(item=>item.reason),expected.map(item=>item==='OLD'?'field-format-unsupported':'field-updated'));
  const reopened=await cold(s,'WM-33-'+(asComplex?'complex':'simple'),{clock,cases,checked});
  assert.deepEqual(inspect(reopened),checked);
  const second=edit(reopened,{...clock,locale:'de-DE',timeZone:'UTC'});
  assert.equal(results(reopened)[0],'1.234,57');
  assert.equal(results(reopened)[14],'2026-12-31 23:59:59');
  assert.equal(results(reopened)[15],'2026-04-19 at 09:30');
  assert.equal(second.diagnostics.at(-1).reason,'field-format-unsupported');
  checked.alternate={locale:'de-DE',timeZone:'UTC',results:results(reopened),decisions:second.diagnostics};
  const alternate=open('alternate.docx',reopened.save());
  assert.deepEqual(results(alternate),checked.alternate.results);
  assert.deepEqual(all(alternate).map(f=>f.instruction),instructions);
  alternate.close();
  reopened.close();
});

test('WM-31 unpaired markers cannot capture another cell or following body, nested result text retains its own fields',async()=>{
  const begin=delim('begin'),sep=delim('separate'),end=delim('end');
  const table='<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>'+
    '<w:tc>'+p(begin+code(' = 4 + 7 ')+text('Left cell'))+'</w:tc>'+
    '<w:tc>'+p(sep+text('Right cell')+end)+'</w:tc></w:tr></w:tbl>';
  const body=p(begin+code(' QUOTE "wrapper" ')+sep+text('Before ')+complex(code(' = 20 + 2 '),'A')+
      text(' and ')+simple(' = 30 + 3 ','B')+text(' After')+end)+table+
      p(begin+code(' = 44 ')+text('Body outside the instruction'))+p(text('Following body text'));
  const s=open('field-errors.docx',variant(body));
  const check=(doc,changed)=>{
    const word=doc.ast().word;
    const outer=all(doc).find(f=>f.instruction==='QUOTE "wrapper"');
    const expected=changed?'Before 22 and 33 After':'Before A and B After';
    assert.equal(outer.result,expected);
    assert.equal(outer.preserveReason,'field-nested-result');
    assert.equal(all(doc).length,3);
    assert.deepEqual(word.blocks[1].rows[0].cells.map(cell=>cell.blocks[0].text),['Left cell','Right cell']);
    assert.deepEqual(word.blocks.slice(-2).map(b=>b.text),['Body outside the instruction','Following body text']);
    assert.deepEqual(word.fieldDiagnostics.map(issue=>issue.reason),['unclosed-begin','unmatched-separate','unmatched-end','unclosed-begin']);
    return {outer:outer.result,body:word.blocks.slice(-2).map(b=>b.text),diagnostics:word.fieldDiagnostics};
  };
  const before=check(s,false);
  const decisions=edit(s,refresh).diagnostics;
  const after=check(s,true);
  const loaded=await cold(s,'WM-31-invalid',{before,after,decisions},false);
  assert.deepEqual(check(loaded,true),after);
  loaded.close();
});
