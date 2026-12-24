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
import {test,after} from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync,strFromU8} from 'fflate';
import {headingContentsFixtures,headingContents} from '../docx-heading-contents-cases.mjs';
import {captionChapters,captionNoteFixtures,pictureCaption} from '../docx-caption-note-cases.mjs';
import {bibliographyFixtures} from '../docx-bibliography-cases.mjs';
import {databaseFixtures,expectedRows} from '../docx-database-cases.mjs';
import {linkedFieldFixtures,currentConditions} from '../docx-linked-field-cases.mjs';

const checkFiles = documentCheck('docx', 'reference-plans');
// Internal plans: invoke by the supported parent command. Attempt detached,
// stale and direct writes at the native boundary and the session boundary.
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { prepareDocxCommand } = await installed('growth.document.docx/dist/engine/docxRuntime/editor/commands.js');
const { editDocxParts } = await installed('growth.document.docx/dist/engine/docxRuntime/editor/transaction.js');
const { rememberDocxLayout } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/layout.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const input=checkFiles.fixtures;
const output=checkFiles.output,main='word/document.xml';
const run={build:buildId(),sources:{},edits:[],refused:[],cold:[]};
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const load=name=>{const bytes=readFileSync(join(input,name));run.sources[name]=hash(bytes);return bytes};
const schema=new WeakMap();
const issues=async s=>(await s.validateSchema()).issues.map(({part,detail})=>[part,detail]);
const init=async name=>{
  const s=open(name,load(name));schema.set(s,await issues(s));return s;
};
const word=s=>s.ast().word;
const xml=s=>strFromU8(unzipSync(s.serialize())[main]);
const changed=(before,after)=>{
  const a=unzipSync(before),b=unzipSync(after);
  return Array.from(new Set([...Object.keys(a),...Object.keys(b)])).filter(key=>!a[key]||!b[key]||hash(a[key])!==hash(b[key])).sort();
};
function refuse(s,reason,action,pattern){
  const prior=s.ast(),state=s.state(),bytes=hash(s.serialize());
  let message;
  assert.throws(action,error=>{message=error.message;return pattern.test(message)});
  assert.strictEqual(s.ast(),prior);assert.deepEqual(s.state(),state);assert.equal(hash(s.serialize()),bytes);
  run.refused.push({reason,message,bytes,revision:state.revision});
}
function plan(s,command,internal){
  const p=prepareDocxCommand(s.ast(),command).writeCommand;
  assert.equal(p.kind,internal);assert.ok(Object.isFrozen(p));
  for(const obj of Object.values(p))if(obj&&typeof obj==='object')assert.ok(Object.isFrozen(obj));
  refuse(s,p.kind+' direct',()=>s.apply(p),/use a|refresh/iu);
  stale(s,structuredClone(p),'detached');
  return p;
}
function stale(s,p,reason,pattern=/plan is stale or invalid/u){
  refuse(s,p.kind+' '+reason,()=>editDocxParts(s.ast(),readOoxmlArchive(s.serialize()),p),pattern);
}
function edit(s,command,parts=[main]){
  const start=s.ast(),before=s.serialize(),revision=s.state().revision;
  const result=s.apply(command);
  assert.ok(result.changed);const edited=s.ast(),after=s.serialize();
  assert.notEqual(start,edited);assert.deepEqual(changed(before,after),parts);
  assert.ok(s.undo());assert.strictEqual(s.ast(),start);assert.deepEqual(s.serialize(),before);
  assert.ok(s.redo());assert.strictEqual(s.ast(),edited);assert.deepEqual(s.serialize(),after);
  run.edits.push({kind:command.kind,revision,redo:s.state().revision,parts,before:hash(before),after:hash(after)});
}
async function cold(s,label,read){
  const prior=read(s),bytes=s.save();
  writeFileSync(join(output,label+'.docx'),bytes)
  const next=open(label+'.docx',readFileSync(join(output,label+'.docx')));
  assert.deepEqual(read(next),prior);
  const sourceIssues=schema.get(s);assert.deepEqual(await issues(next),sourceIssues);
  schema.set(next,sourceIssues);
  run.cold.push({label,values:prior,hash:hash(bytes),sourceIssues});
  s.close();return next;
}
after(()=>{writeFileSync(join(output,'plans.json'),JSON.stringify(run,null,2)+'\n')});

function pagination(s){
  let page=1;const paragraphs={};
  for(const p of word(s).blocks)if(p.type==='paragraph'){
    paragraphs[p.id]={label:String(page),section:1,sectionPages:3,physical:page};
    if(p.runs.some(run=>run.break?.kind==='page'))page++;
  }
  assert.equal(page,3);
  return {count:3,paragraphs};
}
test('WC-117 unchanged text with retired layout, replaced page labels and selection-only reports',async()=>{
  let s=await init(headingContentsFixtures[0]);
  const cmd={kind:'word.insertHeadingContents',afterParagraphId:word(s).blocks.find(b=>b.text==='Placement for new contents').id,depth:2,pagination:pagination(s)};
  const render=(serial,pages)=>rememberDocxLayout(s.ast(),'layout-A',{environment:'Regional',pages,serial,revision:1});
  const pages=['1','2','3'].map(label=>({label,spans:Object.entries(cmd.pagination.paragraphs)
    .filter(([,p])=>p.label===label).map(([paragraphId])=>({paragraphId,start:0}))}));
  render(1,pages);
  const p=plan(s,cmd,'word.writeHeadingContents'),preview=s.plan(cmd);
  assert.deepEqual(p.rows.map(r=>[r.text,r.page]),headingContents);
  render(2,pages);assert.ok(preview.ast());
  render(3,pages.map((p,i)=>({...p,label:String(i+5)})));
  stale(s,p,'repaginated',/stale pagination/u);
  refuse(s,'same AST, new pages',()=>preview.confirm(),/分页结果已过期/u);
  render(4,pages);
  const staged=s.plan({kind:'document.batch',commands:[cmd]});
  render(5,[]);refuse(s,'invalidated batch pagination',()=>staged.confirm(),/分页结果已过期/u);
  render(6,pages);
  edit(s,cmd);stale(s,p,'another document version');
  const read=s=>word(s).contentsTables.at(-1).paragraphIds.flatMap(id=>{
    const block=word(s).blocks.find(b=>b.id===id);
    return block.text?.trim()?[block.text.split('\t')]:[];
  });
  assert.deepEqual(read(s),headingContents);
  assert.match(xml(s),/PAGEREF _Toc/u);
  s=await cold(s,'WC117-table',read);s.close();
});

test('WC-119 WC-120 chapter sequence, number and full caption bookmarks survive a renumber',async()=>{
  const bytes=captionChapters(load(captionNoteFixtures[0]),true);
  let s=open('chapters.docx',bytes);
  schema.set(s,await issues(s));
  const id=i=>'word:para:B000000'+i;
  const add=(i,text)=>({kind:'word.insertCaption',objectKind:'paragraph',objectId:id(i),paragraphId:id(i),label:'图',restartLevel:1,text});
  for(const level of [0,1.5,10,'1'])refuse(s,'invalid level',()=>s.apply({...add(2,'无效'),restartLevel:level}),/level/iu);
  edit(s,add(3,'首图'));edit(s,add(4,'次图'));edit(s,add(6,'末图'));
  const fields=(s,op)=>word(s).fields.filter(f=>f.instruction.startsWith(op+' '));
  assert.deepEqual(fields(s,'SEQ').map(f=>f.result),['1','2','1','1']);
  const ref=(i,pos,part)=>({kind:'word.insertCaptionReference',paragraphId:id(i),offset:0,
    captionFieldId:fields(s,'SEQ')[pos].id,referencePart:part,hyperlink:part==='number'});
  refuse(s,'invalid part',()=>s.apply(ref(7,1,'bogus')),/reference/iu);
  edit(s,ref(7,1,'number'));edit(s,ref(8,1,'full'));edit(s,ref(6,3,'number'));
  edit(s,ref('A',1,'labelNumber'));edit(s,ref('B',1,'description'));edit(s,ref('C',3,'labelNumber'));
  const state=s=>[fields(s,'SEQ').map(f=>f.result),fields(s,'REF').map(f=>[f.result,!!f.href])];
  assert.deepEqual(state(s)[1],[['1',true],['2',true],['图 2 — 次图',false],['图 2',false],['次图',false],['图 1',false]]);
  s=await cold(s,'WC120-before',state);
  edit(s,add(2,'新增图'));edit(s,{kind:'word.refreshFields'});
  assert.deepEqual(state(s),[['1','2','3','1','2'],[['2',true],['3',true],['图 3 — 次图',false],['图 3',false],['次图',false],['图 2',false]]]);
  s=await cold(s,'WC119-120-restart',state);
  s.close();
});

test('WC-121 WC-122 caption insertion and cross-reference reject stale target and changed sequence',async()=>{
  let s=await init(captionNoteFixtures[0]);
  const anchor=word(s).blocks.find(p=>p.runs?.some(r=>r.image?.drawingId&&r.image.drawingKind!=='chart'));
  const picture=anchor.runs.find(r=>r.image?.drawingId&&r.image.drawingKind!=='chart').image;
  const cmd={kind:'word.insertCaption',paragraphId:anchor.id,objectKind:'picture',objectId:picture.drawingId,label:'Figure',text:'Control console close-up',placement:'after'};
  const p=plan(s,cmd,'word.writeCaption');
  assert.equal(p.number,'4');assert.equal(p.instruction,'SEQ Figure \\* ARABIC');
  edit(s,cmd);stale(s,p,'changed counter');
  const block=s=>word(s).blocks.find(p=>p.text===pictureCaption);
  const sequence=s=>word(s).fields.find(f=>f.paragraphId===block(s).id&&f.instruction.startsWith('SEQ '));
  const read=s=>[block(s).text,sequence(s).instruction,sequence(s).result,word(s).bookmarks.find(b=>b.startParagraphId===block(s).id).name];
  assert.deepEqual(read(s).slice(0,3),[pictureCaption,p.instruction,'4']);
  s=await cold(s,'WC121-caption',read);
  const target=word(s).blocks.find(b=>b.text?.startsWith('For the inspection see: '));
  const ref={kind:'word.insertCaptionReference',paragraphId:target.id,offset:target.text.length,captionFieldId:sequence(s).id};
  const previous=plan(s,ref,'word.writeCaptionReference');
  const before=s.serialize();
  edit(s,{kind:'word.deleteParagraph',paragraphId:block(s).id});
  assert.equal(block(s),undefined);
  stale(s,previous,'deleted target');
  refuse(s,'missing caption',()=>s.apply(ref),/caption/u);
  assert.ok(s.undo());assert.deepEqual(s.serialize(),before);
  edit(s,ref);
  const reference=s=>{
    const r=word(s).fields.find(f=>f.paragraphId===target.id&&f.instruction.startsWith('REF '));
    return [r.instruction,r.result,r.href];
  };
  assert.deepEqual(reference(s),['REF '+read(s)[3]+' \\h',pictureCaption,'#'+read(s)[3]]);
  s=await cold(s,'WC122-reference',reference);s.close();
});

test('WC-128 bibliography style plan must be recomputed after an author changes',async()=>{
  let s=await init(bibliographyFixtures[0]);
  const change={kind:'word.updateBibliographySource',sourceTag:'Chen19',property:'author',value:'Zhao'};
  const style={kind:'word.setBibliographyStyle',style:'MLA'};
  const parts=['customXml/item1.xml',main];
  const old=plan(s,style,'word.applyBibliographyStyle');
  assert.ok(old.edits.some(edit=>edit.changes.result==='(Chen)'));
  edit(s,change,parts);stale(s,old,'new author');
  const next=plan(s,style,'word.applyBibliographyStyle');
  assert.ok(next.edits.some(edit=>edit.changes.result==='(Zhao)'));
  const sources=word(s).bibliography.sources;
  edit(s,style,parts);
  const read=s=>{
    assert.deepEqual(word(s).bibliography.sources,sources);
    const values=word(s).fields.map(f=>f.result);
    assert.equal(values[0],'(Zhao)');
    for(const i of [0,2,5])assert.match(values[i],/Zhao/u);
    assert.deepEqual(values.slice(3,5),['Editorial archive citation','Reference preserved offline']);
    return {style:word(s).bibliography.style,values};
  };
  assert.equal(read(s).style,'MLA');s=await cold(s,'WC128-author',read);s.close();
});

for(const [id,document,source,kind,internal] of [
  ['WC167',...databaseFixtures,'word.refreshDatabaseField','word.writeDatabaseCache'],
  ['WC169',linkedFieldFixtures[0],linkedFieldFixtures[3],'word.refreshLinkedField','word.writeLinkedFieldCache'],
])test(id+' pin source bytes and preserve surrounding field structure',async()=>{
  let s=await init(document);
  const database=kind==='word.refreshDatabaseField';
  const field=s=>database?word(s).databaseFields[0]:word(s).fields.find(f=>f.linked?.name===source);
  const others=s=>word(s).fields.filter(f=>f.id!==field(s).id).map(f=>[f.instruction,f.result]);
  const peers=others(s);
  const original=load(source);
  const modified=Buffer.from(original.toString('utf8').replace(database?'11.8':'08:00',database?'11.9':'08:45'));
  assert.notEqual(hash(original),hash(modified));
  const instruction=field(s).instruction;
  const request=bytes=>({kind,fieldId:field(s).id,sourceName:source,base64:bytes.toString('base64'),sourceSha256:hash(bytes),expectedInstruction:instruction});
  const old=plan(s,request(original),internal);
  assert.equal(old.stamp.digest,hash(original));
  refuse(s,id+' stale input',()=>s.apply({...request(original),base64:modified.toString('base64')}),/源文件版本/u);
  refuse(s,id+' retired selector',()=>s.apply({...request(original),expectedInstruction:'OUTDATED'}),/域的来源/u);
  for(const [suffix,bytes] of [['initial',original],['updated',modified]]){
    const p=plan(s,request(bytes),internal);
    assert.equal(p.stamp.digest,hash(bytes));
    edit(s,request(bytes));
    stale(s,old,suffix+' pinned cache');
    const read=s=>{
      const f=field(s);
      const stamp=s.read({scope:'fields',id:f.id}).word.field.cache;
      assert.equal(stamp.sha256,hash(bytes));
      assert.equal(f.instruction,instruction);
      assert.deepEqual(others(s),peers);
      const result=database?word(s).blocks.find(b=>b.type==='table').rows.map(r=>r.cells.map(c=>c.blocks[0].text)):f.result.trim();
      const expected=database?structuredClone(expectedRows):currentConditions.replace('08:00',bytes===original?'08:00':'08:45');
      if(database){
        if(bytes!==original)expected[1][1]='11.9';
        assert.match(xml(s),/w:fldCharType="separate".*<w:tbl\b[^>]*>.*<w:tblHeader\/>.*w:fldCharType="end"/u);
        assert.match(xml(s),/Keep a copy of the signed pressure report/u);
      }
      assert.deepEqual(result,expected);
      return {result,instruction,stamp};
    };
    s=await cold(s,id+'-'+suffix,read);
  }
  s.close();
});
