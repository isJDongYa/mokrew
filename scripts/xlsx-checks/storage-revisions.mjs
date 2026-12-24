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
import { test } from 'node:test';
import { documentCheck, buildId } from '../document-check.mjs';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';
import { workbookFiles as files } from '../xlsx-revision-files.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync as read,writeFileSync as write} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';

const { fixtures: root, output: out } = documentCheck('xlsx','storage-revisions');
const hash=blob=>createHash('sha256').update(blob).digest('hex');
const build=buildId();
const sheetId='workbook:sheet:1',src={sourceSheetId:sheetId,destinationSheetId:sheetId,range:'A3',destinationCell:'A6'};
const set=(cell,value)=>({kind:'sheet.setCell',sheet:sheetId,cell,value});
const query=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
const sheet=ast=>ast.worksheets.get(sheetId);
const data='xl/worksheets/sheet1.xml',strings='xl/sharedStrings.xml';
const originalText=' ALPHA  417 ';
function inspect(s,refs){
  return Object.fromEntries(refs.map(ref=>{
    const {present,value,valueKind,storageType,styleIndex,formula,sharedString}=query(s,ref);
    return [ref,{present,value,valueKind,storageType:storageType??(valueKind==="number"?"n":undefined),styleIndex,formula:formula?.text,index:sharedString?.index}];
  }));
}
function run(key,tag,command,refs,verify,compare=()=>{},dual=false){
  const name=files[key],source=join(root,name),input=read(source);
  assert.ok(name.includes(hash(input).slice(0,12)));
  const create=bytes=>open(name,bytes,{preview:false,paged:key==='row-pages',calculateOnOpen:true});
  const reports=[];
  for(const modes of dual?[['incremental','full'],['full','incremental']]:[['incremental']]){
    const s=create(input),sample=()=>inspect(s,refs);
    const outputs=[];
    let after;
    try{
      const before=sample(),ast=s.ast();
      const change=s.apply(command);
      assert.ok(change.changed);
      after=sample();
      const checks=verify(before,after,ast,s.ast(),s,change);
      assert.deepEqual(sample(),after);
      assert.ok(s.undo());assert.deepEqual(sample(),before);
      assert.ok(s.redo());assert.deepEqual(sample(),after);
      const revision=s.ast();
      for(const mode of modes){
        const {bytes,report}=s.compile({mode});
        const file=tag+'-'+modes[0]+'-'+mode+'.xlsx';
        const parts=unzipSync(bytes);
        const detail=compare(unzipSync(input),parts,mode);
        assert.equal(s.ast(),revision);
        assert.deepEqual(sample(),after);
        assert.notEqual(hash(bytes),hash(input));
        write(join(out,file),bytes);
        outputs.push({file,sha:hash(bytes),mode,detail,plan:report?.mode});
        // Mutating a caller's bytes must not poison the other compiler's result.
        bytes.fill(0);
      }
      reports.push({modes,before,after,checks,outputs});
    }finally{s.close()}
    for(const entry of outputs){
      const raw=read(join(out,entry.file));
      assert.equal(hash(raw),entry.sha);
      const cold=create(raw);
      try{
        entry.reopened=inspect(cold,refs);
        assert.deepEqual(entry.reopened,after);
        assert.equal(cold.apply(set('G7',49)).changed,true);
        assert.equal(query(cold,'G7').value,49);
        assert.ok(cold.undo());assert.deepEqual(inspect(cold,refs),after);
        assert.ok(cold.redo());
        const last=create(cold.serialize());
        try{assert.equal(query(last,'G7').value,49);assert.deepEqual(inspect(last,refs),after)}
        finally{last.close()}
        entry.secondSave=49;
      }finally{cold.close()}
    }
  }
  assert.equal(hash(read(source)),hash(input));
  write(join(out,tag+'.json'),JSON.stringify({name,original:hash(input),build,command,reports},null,2)+'\n');
  console.log('verified',tag);
}
test('remote',()=>run('row-pages','remote',set('A1048576',4),['A1','B8192','A1048576','B1048576'],(before,after,old,fresh)=>{
  const prev=sheet(old).pages,next=sheet(fresh).pages;
  assert.ok(prev && next && prev!==next && prev.source===next.source && !prev.modified && next.modified);
  assert.equal(before.A1048576.value,1048576);assert.equal(after.A1048576.value,4);
  assert.equal(prev.read(1048576)[0].content.value,1048576);
  assert.equal(next.read(1048576)[0].content.value,4);
  assert.equal(next.read(1048576)[1].content.value,1048577);
  for(let i=1;i<=8192;i++)assert.deepEqual(next.read(i),prev.read(i));
  assert.equal(prev.physical(1048576),8192);
  return {sharedSource:true,physical:8192,unaffected:8192};
}));
test('blank',()=>run('blank-kinds','blank',set('A3',25),'A1 B1 C1 D1 E1 A2 B2 C2 D2 E2 A3'.split(' '),(before,after,old,fresh,s)=>{
  for (const snapshot of [before,after]){
    const all=Object.values(snapshot);
    assert.deepEqual(all.slice(0,5).map(c=>[c.present,c.valueKind,c.value]),[
      [false,'blank',null],[true,'blank',null],[true,'inlineString',''],[true,'formulaString',''],[true,'number',0]]);
    assert.equal(snapshot.B1.styleIndex,1);
    assert.equal(snapshot.D1.formula,'""');
    assert.deepEqual(all.slice(5,10).map(c=>c.value),[true,true,false,false,false]);
  }
  const recalc=s.apply({kind:'workbook.recalculate'});
  return {recalculated:recalc.changed};
},(_,parts)=>{
  const xml=strFromU8(parts[data]);
  assert.doesNotMatch(xml,/<c r="A1"/u);
  assert.match(xml,/<c r="B1" s="1"\/>/u);
  assert.match(xml,/<c r="D1" t="str"><f>""<\/f>/u);
  return {xml};
}));
test('shared',()=>run('rich-pair','shared',set('A1','revised'),['A1','A2','C3'],(before,after)=>{
  assert.equal(before.A1.index,0);assert.equal(before.A2.index,0);
  assert.equal(after.A1.value,'revised');assert.equal(after.A1.index,undefined);
  assert.deepEqual(before.A2,after.A2);assert.equal(after.A2.value,originalText);
},(source,parts)=>{
  const rich=strFromU8(parts[strings]);
  assert.equal(rich.slice(rich.indexOf('<si>')),strFromU8(source[strings]).slice(strFromU8(source[strings]).indexOf('<si>')));
  assert.match(rich,/<b\/>.*<t xml:space="preserve"> ALPHA <\/t>.*<i\/>.*<t xml:space="preserve"> 417 <\/t>/u);
  assert.match(strFromU8(parts[data]),/<c r="A2" s="1" t="s"><v>0<\/v>/u);
  return {rich};
}));
test('row',()=>run('rich-pair','row',set('C3',27),['A1','A2','C3'],(before,after,old,fresh,s,change)=>{
  assert.equal(before.C3.value,12);assert.equal(after.C3.value,27);assert.equal(after.C3.styleIndex,1);
  for(const revision of [old,fresh]){
    const sh=sheet(revision);
    const entries=[...revision.worksheets],rows=[...sh.layout.rows];
    let collection;
    revision.worksheets.forEach((item,key,container)=>{
      assert.equal(item,sh);assert.equal(key,sheetId);collection=container;
    });
    assert.equal(collection,revision.worksheets);
    for(const modify of [()=>Map.prototype.set.call(revision.worksheets,'injected',{}),
       ()=>Map.prototype.delete.call(collection,sheetId),()=>Map.prototype.clear.call(sh.layout.rows),
       ()=>Map.prototype.set.call(sh.cellPresentations,'C3',{}),()=>revision.worksheets.delete(sheetId),()=>revision.worksheets.set(sheetId,{}),()=>sh.cells.pop(),
       ()=>{sh.cells[2].content.value=0},()=>{revision.workbook.sheets[0].name='overwritten'}])assert.throws(modify,TypeError);
    assert.deepEqual([...revision.worksheets],entries);
    assert.deepEqual([...sh.layout.rows],rows);
  }
  assert.throws(()=>change.changedParts.pop(),TypeError);
  const agent=query(s,'A2');
  try{agent.sharedString.index=19}catch(error){assert.ok(error instanceof TypeError)}
  assert.equal(query(s,'A2').sharedString.index,0);
  assert.equal(sheet(old).cells[2].content.value,12);assert.equal(sheet(fresh).cells[2].content.value,27);
  assert.equal(s.ast(),fresh);assert.ok(Object.isFrozen(change));
  return {rejected:19,detachedAgent:true};
},(source,parts,mode)=>{
  const changed=Object.keys(source).filter(k=>!parts[k]||hash(source[k])!==hash(parts[k]));
  const xml=strFromU8(parts[data]);
  if(mode==='incremental'){
    // The invalidated calculation chain is represented in workbook properties.
    const book='xl/workbook.xml';
    assert.deepEqual(changed.sort(),[book,data].sort());
    assert.equal(strFromU8(parts[book]),strFromU8(source[book]).replace('fullCalcOnLoad="1"',
      'fullCalcOnLoad="1" calcCompleted="0" calcOnSave="1" forceFullCalc="1"'));
    assert.equal(xml,strFromU8(source[data]).replace('<v>12</v>','<v>27</v>'));
  }
  return {changed,xml};
},true));
for(const [tag,cmd,formula,first,second,a3,a4,a6] of [
  ['copy',{kind:'sheet.copyRange',...src,paste:'all'},'A3*2',34,35,17,25,17],
  ['move',{kind:'sheet.moveRange',...src},'A6*2',34,35,null,25,17],
  ['insert',{kind:'sheet.insertRows',sheetId,beforeRow:3,count:1},'A4*2',34,35,null,17,null],
  ['delete',{kind:'sheet.deleteRows',sheetId,startRow:3,count:1},'#REF!*2','#REF!','#REF!',25,null,null],
  ['clear',set('A3',null),'A3*2',0,1,null,25,null],
])test(tag,()=>run('row-intent',tag,cmd,['A2','A3','A4','A5','A6','B1','C1'],(before,after)=>{
  assert.deepEqual([before.B1.formula,before.B1.value,before.C1.value],['A3*2',34,35]);
  assert.deepEqual([after.B1.formula,after.B1.value,after.C1.value,after.A3.value,after.A4.value,after.A6.value],[formula,first,second,a3,a4,a6]);
  assert.equal(after.C1.formula,'B1+1');
},(_,parts)=>{
  const xml=strFromU8(parts[data]);
  assert.ok(xml.includes('<f>'+formula+'</f><v>'+first+'</v>'));
  assert.ok(xml.includes('<f>B1+1</f><v>'+second+'</v>'));
  return {xml};
},true));
