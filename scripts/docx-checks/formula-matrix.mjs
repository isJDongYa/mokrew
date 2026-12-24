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

const checkFiles = documentCheck('docx', 'formula-matrix');
// Refresh actual simple and complex fields through the native command path.
// The expected values below are fixed independently of the formula parser.
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { evaluateWordFieldResults } = await installed('growth.document.docx/dist/engine/docxRuntime/wordFieldEvaluation.js');
const { evaluateWordFormula, wordTableFormula } = await installed('docx-shared/dist/table-formula.js');

const root=checkFiles.root;
const input=join(root,'__echoink_document_fixtures__','docx');
const output=checkFiles.output;

const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const sample='mokrew-docx-visual-placeholder-20261210-01.docx';
const cells={C1:2,C2:4,C4:6,C5:8,A3:10,B3:12,D3:14,E3:16};
const report={tree:buildId(),samples:{},cells,results:[],edges:[]};
after(()=>writeFileSync(join(output,'formula-matrix.json'),JSON.stringify(report,null,2)));
const read=name=>{
  const bytes=readFileSync(join(input,name));
  report.samples[name]=hash(bytes);
  return bytes;
};
const table=s=>s.ast().word.blocks.find(b=>b.type==='table');
const cell=(t,ref)=>t.rows[Number(ref.slice(1))-1].cells[ref.charCodeAt(0)-65].blocks[0];
const set=(p,value)=>({kind:'word.editTextSelection',paragraphId:p.id,startOffset:0,endOffset:p.text.length,text:String(value)});
const field=(paragraphId,instruction,representation='simple',result='OLD')=>({
  kind:'word.insertField',paragraphId,offset:0,representation,instruction,result,
});
const refresh={kind:'word.refreshFields',report:true,locale:'en-US'};
function seed() {
  const s=open(sample,read(sample));
  s.apply({kind:'word.insertParagraph',text:''});
  s.apply({kind:'word.insertTable',afterParagraphId:s.ast().word.blocks.at(-1).id,rows:5,columns:5});
  const t=table(s);
  s.apply({kind:'document.batch',commands:Object.entries(cells).map(([name,v])=>set(cell(t,name),v))});
  const bytes=s.save();
  s.close();
  writeFileSync(join(output,'seed.docx'),bytes);
  report.seed=hash(bytes);
  return bytes;
}
const grid=seed();
const constants=[
  ['ABS(-5)',5],['AND(1,0)',0],['AVERAGE(2,4)',3],['COUNT(2,4)',2],['DEFINED(1)',1],['FALSE',0],
  ['INT(3.5)',3],['MAX(3,5)',5],['MIN(3,5)',3],['MOD(-21,5)',-1],['NOT(0)',1],['OR(1,0)',1],
  ['PRODUCT(2,3)',6],['ROUND(1.25,0)',1],['SIGN(-3)',-1],['SUM(2,3)',5],['TRUE',1],['2+3*4',14],
  ['(2+3)*4',20],['2^3',8],['9/3',3],['9-3',6],['2<3',1],['2<>2',0],['1=1',1],
];
const directions=[
  ['ABOVE','C1:C2',[6,3,4,2,2]],['BELOW','C4:C5',[14,7,8,6,2]],
  ['LEFT','A3:B3',[22,11,12,10,2]],['RIGHT','D3:E3',[30,15,16,14,2]],
].flatMap(([direction,range,expected])=>['SUM','AVERAGE','MAX','MIN','COUNT'].flatMap((name,i)=>
  [direction,range].map(ref=>[name+'('+ref+')',expected[i]])));
const extra=[
  ['3.25',3.25],['-2^2',4],['2^3^2',64],['5*4',20],['50%',0.5],['3+4',7],['4<=4',1],['7>8',0],
  ['5>=5',1],['12/3/2',2],['1/0','#DIV/0!'],['MOD(3,0)','#DIV/0!'],['INT(-2.75)',-2],
  ['OR(FALSE,TRUE)',1],['SUM(2,PRODUCT(3,4))',14],['C1',2],['c2',4],['C1+A3',12],['SUM(C1,C4,E3)',24],
  ['SUM(A:A)',10],['SUM(2:2)',4],['SUM(A2:B3)',22],
];
function checkGrid(s) {
  const t=table(s);
  for(const col of 'ABCDE') for(let row=1;row<=5;row++){
    const key=col+row;
    if(key!=='C3') assert.equal(cell(t,key).text,String(cells[key]??''),key);
  }
}
async function run(id,expression,expected,location,representation){
  const name=[id,location,representation].join('-')+'.docx';
  const s=open(name,grid),instruction='= '+expression;
  const target=location==='C3'?cell(table(s),'C3'):s.ast().word.blocks[1];
  assert.equal(target.text,'');
  assert.ok(s.apply(field(target.id,instruction,representation)).changed);
  const old=s.save();
  s.close();
  const loaded=open(name,old),before=loaded.ast();
  const f=before.word.fields[0];
  assert.deepEqual([f.instruction,f.result,f.representation],[instruction,'OLD',representation],name);
  const plan=evaluateWordFieldResults(before,refresh);
  assert.equal(plan.writes.length,1,name);
  assert.equal(plan.writes[0].result,expected,name);
  assert.deepEqual(plan.unresolved,[],name);
  const receipt=loaded.apply(refresh), revised=loaded.ast();
  assert.equal(receipt.changed,true,name);
  assert.deepEqual(receipt.changedParts,['word/document.xml']);
  const reason=receipt.diagnostics[0].reason;
  assert.equal(reason,expected==='#DIV/0!'?'field-formula-division-by-zero':'field-updated',name);
  assert.equal(revised.word.fields[0].result,expected,name);
  assert.ok(loaded.undo() && loaded.ast()===before);
  assert.ok(Buffer.from(loaded.serialize()).equals(old));
  assert.ok(loaded.redo() && loaded.ast()===revised);
  const bytes=loaded.save();
  loaded.close();
  writeFileSync(join(output,name),bytes);
  const cold=open(name,readFileSync(join(output,name)));
  const result=cold.ast().word.fields[0];
  assert.deepEqual([result.instruction,result.result,result.representation],[instruction,expected,representation],name);
  const p=location==='C3'?cell(table(cold),'C3'):cold.ast().word.blocks[1];
  assert.equal(result.paragraphId,p.id,name);
  assert.equal(p.text,expected,name);
  checkGrid(cold);
  const validation=await cold.validateSchema(undefined,'word/document.xml');
  assert.equal(validation.checkedParts,1,name);
  assert.equal(validation.issueCount,0,name);
  assert.equal(cold.apply(refresh).changed,false,name);
  report.results.push({id,location,representation,instruction,expected,reason,saved:result.result,checked:validation.checkedParts,
    before:hash(old),after:hash(bytes)});
  cold.close();
}
for(const [prefix,rows] of [['FE',constants],['FR',directions],['FX',extra]]) {
  test(prefix+' simple and complex native field round trips',async()=>{
    for(const [index,[expression,value]] of rows.entries()) {
      const id=prefix+'-'+String(index+1).padStart(2,'0');
      for(const location of prefix==='FE'?['body','C3']:['C3']) {
        for(const representation of ['simple','complex']) await run(id,expression,String(value),location,representation);
      }
    }
  });
}

function transact(s,command) {
  const before=s.ast(),receipt=s.apply(command),after=s.ast();
  assert.ok(receipt.changed,command.kind);
  assert.ok(s.undo() && s.ast()===before);
  assert.ok(s.redo() && s.ast()===after);
  return receipt;
}
function persist(s,name,description) {
  const fields=s.ast().word.fields.map(f=>[f.instruction,f.result]);
  const bytes=s.save();
  s.close();
  writeFileSync(join(output,name),bytes);
  const again=open(name,readFileSync(join(output,name)));
  assert.deepEqual(again.ast().word.fields.map(f=>[f.instruction,f.result]),fields);
  report.edges.push({name,description,hash:hash(bytes),formulas:fields.filter(([code])=>code.startsWith('=')||code.startsWith('SET ')||code.startsWith('REF '))});
  return again;
}
test('FD-05 refresh affected addresses after a cell edit or row insertion, keeping unrelated caches intact',()=>{
  for(const instruction of ['= SUM(C1:C2)','= SUM(ABOVE)']) {
    const s=open(sample,grid);
    transact(s,field(cell(table(s),'C3').id,instruction));
    transact(s,field(s.ast().word.blocks[1].id,'= 3+4','complex','PIN'));
    const c=cell(table(s),'C1');
    transact(s,set(c,20));
    assert.equal(s.apply({...refresh,changedParagraphIds:[cell(table(s),'D1').id]}).changed,false);
    transact(s,{...refresh,changedParagraphIds:[c.id]});
    assert.deepEqual(s.ast().word.fields.map(f=>f.result),['PIN','24']);
    const t=table(s);
    transact(s,{kind:'word.insertTableRow',tableId:t.id,referenceRowId:t.rows[0].id,position:'after'});
    assert.equal(cell(table(s),'C4').text,'24');
    const direction=instruction.includes('ABOVE');
    const command={...refresh,fieldIds:[s.ast().word.fields[1].id]};
    if(direction) assert.equal(s.apply(command).changed,false);
    else transact(s,command);
    assert.equal(cell(table(s),'C4').text,direction?'24':'20');
    assert.equal(s.ast().word.fields[0].result,'PIN');
    persist(s,direction?'shifted-direction.docx':'shifted-address.docx','Inserted row between former C1 and C2. Target moved to C4.').close();
  }
});
test('FD-03/05 target real body and second-table fields, not another story, sheet or merged table',()=>{
  const body='docx-40-field-register.docx', tables='docx-20-reservoir-table-register.docx';
  const doc=open(body,read(body));
  const firstField=doc.ast().word.fields[0];
  const paragraph=doc.ast().word.blocks.find(p=>p.text?.startsWith('Inspected by '));
  transact(doc,{...field(paragraph.id,'= ROUND(-1.25,1) \\# "0.00"','complex'),offset:paragraph.text.length});
  const inserted=doc.ast().word.fields.find(f=>f.paragraphId===paragraph.id);
  transact(doc,{...refresh,fieldIds:[inserted.id]});
  assert.equal(doc.ast().word.fields.find(f=>f.paragraphId===paragraph.id).result,'-1.30');
  assert.equal(doc.ast().word.fields.find(f=>f.instruction===firstField.instruction).result,firstField.result);
  persist(doc,'body-precision.docx','Negative half-away-from-zero and fixed two decimal display in D053.').close();
  const s=open(tables,read(tables));
  const t=s.ast().word.blocks.filter(b=>b.type==='table').at(-1);
  const target=cell(t,'B4').id;
  transact(s,{kind:'document.batch',commands:[set(cell(t,'B2'),'1,234.50'),set(cell(t,'B3'),'-3'),set(cell(t,'B4'),''),
    field(target,'= SUM(B1:B3) \\# "#,##0.00"')]});
  transact(s,refresh);
  assert.equal(s.ast().word.fields[0].result,'1,231.50');
  const saved=persist(s,'second-table.docx','D031 second table B4, nonnumeric heading skipped, unrelated merged table ignored.');
  assert.equal(cell(saved.ast().word.blocks.filter(b=>b.type==='table').at(-1),'B4').text,'1,231.50');
  saved.close();
  const x=open(sample,grid), blocks=x.ast().word.blocks, bodyId=blocks[1].id, c3=cell(table(x),'C3').id;
  for(const [at,code,expected] of [[bodyId,'= C1','#REF!'],[c3,'= A99','#REF!'],[c3,'= SUM(A1:BAD)','#REF!'],
    [c3,'= SUM(C1:C5)','#CIRC!'],[c3,'= SUM(1,2)+alert(1)','#VALUE!'],[c3,'= '+'('.repeat(65)+'1'+')'.repeat(65),'#NUM!']]) {
    assert.equal(evaluateWordFormula(blocks,at,code).error,expected,code);
    assert.equal(wordTableFormula(blocks,at,code),undefined,code);
  }
  assert.equal(wordTableFormula(blocks,c3,'= Sum ( c1 : c2 ) \\* DBNUM2'),'陆元整');
  assert.equal(wordTableFormula(blocks,c3,'= AVERAGE(A2:B3)'),'11');
  x.close();
});

test('FD-06 update forward cell dependencies in topological order and isolate cycles, locked cells and cached values',()=>{
  const s=open(sample,grid);
  const t=table(s);
  transact(s,{kind:'document.batch',commands:[
    field(cell(t,'A1').id,'= B1+1'),field(cell(t,'B1').id,'= C1*3','complex'),
    field(cell(t,'D1').id,'= E1+1','simple','D'),field(cell(t,'E1').id,'= D1+1','complex','E'),
    field(cell(t,'D2').id,'= D1*2','simple','blocked'),field(cell(t,'A2').id,'= A2','complex','self'),
    field(cell(t,'E2').id,'= C1+1','simple','locked'),
  ]});
  const lock=s.ast().word.fields.find(f=>f.result==='locked');
  transact(s,{kind:'word.updateField',fieldId:lock.id,locked:true});
  const receipt=transact(s,refresh);
  const reasons=Object.fromEntries(receipt.diagnostics.map(r=>[r.id,r.reason]));
  const expected={A1:['7','field-updated'],B1:['6','field-updated'],D1:['D','field-cycle'],E1:['E','field-cycle'],
    A2:['self','field-cycle'],D2:['blocked','field-dependency-blocked'],E2:['locked','field-locked']};
  for(const [ref,[value,reason]] of Object.entries(expected)){
    const p=cell(table(s),ref), f=s.ast().word.fields.find(f=>f.paragraphId===p.id);
    assert.deepEqual([p.text,reasons[f.id]],[value,reason],ref);
  }
  const p=cell(table(s),'C1');
  transact(s,set(p,'5'));
  transact(s,{...refresh,changedParagraphIds:[p.id]});
  assert.deepEqual(['A1','B1','E2'].map(k=>cell(table(s),k).text),['16','15','locked']);
  persist(s,'dependency-graph.docx','Two-step forward references, two-node and self cycles, blocked consumer and locked cache.').close();
});

test('FD-06/WF-057 distinguish multi-run and cross-paragraph bookmarks, SET values and displayed REF results',()=>{
  for(const representation of ['simple','complex']){
    const s=open(sample,grid);
    const add=text=>{
      s.apply({kind:'word.insertParagraph',text});
      return s.ast().word.blocks.at(-1);
    };
    const first=add('Unit 123'),last=add('Gate 456'),rate=add('125');
    s.apply({kind:'word.setRunFormat',paragraphId:first.id,startOffset:5,endOffset:7,format:{bold:true}});
    s.apply({kind:'word.setRunFormat',paragraphId:rate.id,startOffset:1,endOffset:2,format:{italic:true}});
    assert.ok(s.ast().word.blocks.find(b=>b.id===first.id).runs.length>1);
    for(const [name,start,end] of [['Multi',first,last],['Rate',rate,rate]]){
      transact(s,{kind:'word.insertBookmark',name,startParagraphId:start.id,startOffset:0,endParagraphId:end.id,endOffset:end.text.length});
    }
    for(const code of ['REF Multi','SET Mark 7','REF Mark','= IF(Mark=7,IF(Rate>0,Rate*Mark,0),1/0)',
      'REF Absent','= DEFINED(Absent)','= Rate+1','= 4+5']){
      transact(s,field(add('').id,code,representation));
    }
    const fields=()=>s.ast().word.fields;
    transact(s,{kind:'word.updateField',fieldId:fields()[6].id,locked:true});
    assert.equal(fields().every(f=>f.result==='OLD'),true);
    const firstPass=transact(s,refresh);
    assert.deepEqual(fields().map(f=>f.result),['Unit 123\nGate 456','','7','875','OLD','0','OLD','9']);
    assert.equal(firstPass.diagnostics[4].reason,'field-bookmark-missing');
    assert.equal(firstPass.diagnostics[6].reason,'field-locked');
    transact(s,{kind:'word.updateField',fieldId:fields()[7].id,result:'PIN'});
    transact(s,{kind:'word.editTextSelection',paragraphId:rate.id,startOffset:1,endOffset:2,text:'0'});
    const local=transact(s,{...refresh,changedParagraphIds:[rate.id]});
    assert.deepEqual(fields().map(f=>f.result),['Unit 123\nGate 456','','7','735','OLD','0','OLD','PIN']);
    assert.deepEqual(local.diagnostics.filter(d=>d.updated).map(d=>d.id),[fields()[3].id]);
    assert.equal(local.diagnostics.every(d=>d.sourcePartPath==='word/document.xml'),true);
    (report.selective??=[]).push({representation,updated:local.diagnostics.filter(d=>d.updated)});
    const cold=persist(s,'bookmarks-'+representation+'.docx','Multi-run bookmark, SET Mark 7, REF Mark, nested IF, selective refresh, missing and locked fields.');
    assert.equal(cold.ast().word.fields[1].result,'');
    assert.equal(cold.ast().word.fields[2].result,'7');
    cold.close();
  }
});

test('FD-07 ordinary save preserves caches, explicit refresh explains skipped and changed fields per part',()=>{
  const cases=[
    ['PAGE','X','field-unsupported-or-unresolved','X'],['= 1+2','OLD','field-updated','3'],
    ['= 2+2','4','field-unchanged','4'],['= 1/0','OLD','field-formula-division-by-zero','#DIV/0!'],
    ['PRINT "x"','CACHE','field-directive-preserved','CACHE'],['FILLIN "Name?"','','field-input-required',''],
    ['= 3+1','LOCK','field-locked','LOCK'],
  ];
  const doc=open(sample,grid);
  for(const [code,result] of cases) {
    doc.apply({kind:'word.insertParagraph',text:''});
    doc.apply(field(doc.ast().word.blocks.at(-1).id,code,'simple',result));
  }
  doc.apply({kind:'word.updateField',fieldId:doc.ast().word.fields.at(-1).id,locked:true});
  const s=persist(doc,'cache-only.docx','An ordinary save does not refresh stale formula caches or invoke an interactive field.');
  const fields=s.ast().word.fields;
  assert.deepEqual(fields.map(f=>f.result),cases.map(row=>row[1]));
  const all=transact(s,refresh);
  assert.deepEqual(all.diagnostics.map(d=>d.reason),cases.map(row=>row[2]));
  assert.ok(all.diagnostics.every((d,i)=>d.id===fields[i].id && d.sourcePartPath==='word/document.xml' && d.paragraphId===fields[i].paragraphId));
  assert.deepEqual(s.ast().word.fields.map(f=>f.result),cases.map(row=>row[3]));
  const target=fields[0];
  const selected=transact(s,{...refresh,fieldIds:[target.id],
    pagination:{count:3,paragraphs:{[target.paragraphId]:{label:'2',section:1,sectionPages:3}}}});
  assert.deepEqual(selected.diagnostics.map(d=>[d.id,d.sourcePartPath,d.reason]),[[target.id,'word/document.xml','field-updated']]);
  assert.equal(s.ast().word.fields[0].result,'2');
  const current=s.ast();
  assert.throws(()=>s.apply({...refresh,fieldIds:['retired']}),/no longer available/u);
  assert.ok(current===s.ast());
  report.decisions={all:all.diagnostics,selected:selected.diagnostics};
  persist(s,'explicit-context.docx','Full refresh and a subsequent selected PAGE refresh with an explicit pagination map.').close();
});
