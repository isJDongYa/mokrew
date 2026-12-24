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
import { documentCheck, installed, tree as installationRoot } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import { readFileSync as read, writeFileSync as write } from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {unzipSync,strFromU8,strToU8,zipSync} from 'fflate';
import { xlsxPart, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'linked-revisions');
// Replay native edits, inspect affected cells without a viewport and cold-open both compilers' outputs.
const { calculateXlsxModel } = await xlsxPart('spreadsheet/formulaCalculation.js');
const { readWorkbookAst } = await installed('growth.documents/dist/xlsx-read.js');

const out=checkFiles.output;

const root=checkFiles.fixtures;
const hash=b=>createHash('sha256').update(b).digest('hex');
const build=hash(read(resolve(installationRoot, 'tree-lock.json')));
const linked='arch07-linked-240889f1e97c.xlsx';
const a='workbook:sheet:1',b='workbook:sheet:2',part='xl/worksheets/sheet1.xml';
const set=(cell,value,sheet=a)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text,sheet=a)=>({...set(cell,null,sheet),formula:{kind:'normal',text}});
const query=(s,scope,cell,sheetId=a)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId,cell}}).xlsx;
const get=(s,cell,id)=>query(s,'cell',cell,id).cell;
const dependents=(s,cell)=>query(s,'dependents',cell).items.map(d=>d.cell);
const graph=(s,options={})=>{
  const ast=s.ast();
  return calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings,{snapshot:true,...options});
};
function replay(label,name,command,verify,continuation,inspect) {
  test(label,async()=>{
    const input=read(join(root,name));
    const log={build,name,original:hash(input),command,events:[],copies:[]};
    const check=async(s,step,edited)=>{
      const ast=s.ast(),state=s.state();
      const result=await verify(s,edited);
      assert.equal(s.ast(),ast);
      assert.deepEqual(s.state(),state);
      log.events.push({step,revision:state.revision,generation:state.generation,result});
    };
    const s=open(name,input,{preview:false,calculateOnOpen:true});
    try {
      await check(s,'start',false);
      const original=s.ast();
      s.prepare(command);
      assert.equal(s.ast(),original);
      const change=s.apply(command);
      assert.ok(change.changed);
      await check(s,'live',true);
      assert.ok(s.undo());
      await check(s,'undo',false);
      assert.ok(s.redo());
      await check(s,'redo',true);
      for(const mode of ['incremental','full']) {
        const file=label+'-'+mode+'.xlsx';
        const compiled=s.compile({mode}).bytes;
        write(join(out,file),compiled);
        const disk=read(join(out,file));
        const entries=unzipSync(disk);
        const diagnostic=inspect?.(entries,unzipSync(input));
        const cold=open(name,disk,{preview:false,calculateOnOpen:false});
        try {
          await check(cold,mode,true);
          const next=continuation?await continuation(cold):assert.ok(cold.apply(set('K42',417)).changed);
          assert.ok(cold.undo());
          await check(cold,mode+'-undo-next',true);
          assert.ok(cold.redo());
          log.copies.push({mode,file,digest:hash(disk),diagnostic,next});
        }finally{cold.close()}
      }
      assert.equal(hash(read(join(root,name))),log.original);
      write(join(out,label+'.json'),JSON.stringify(log,null,2)+'\n');
    }finally{s.close()}
  });
}

replay('shrink',linked,set('A1',1),(s,edited)=>{
  const values=['A1','E1','E2','E3','F1'].map(k=>get(s,k).value);
  assert.deepEqual(values,edited?[1,1,null,null,1]:[3,1,2,3,6]);
  const member=get(s,'E3'),links=dependents(s,'E1');
  assert.equal(member.formulaMembership?.masterCell,edited?undefined:'E1');
  assert.equal(get(s,'E1').formula.range,edited?'E1':'E1:E3');
  assert.deepEqual(links,edited?['F1']:['E2','E3','F1']);
  assert.deepEqual(dependents(s,'E3'),[]);
  const unknown=get(s,'I1');
  assert.equal(unknown.formulaForms.stored,'_xlfn.DEMONSTRATE(A1,"7")');
  assert.equal(unknown.calculationIssue.state,'cached');
  assert.equal(unknown.calculationIssue.code,'#NAME?');
  assert.equal(unknown.value,74);
  return {values,links,member,unknown};
},s=>{
  assert.ok(s.apply(set('E3',99)).changed);
  const cell=get(s,'E3');
  assert.equal(cell.value,99);assert.equal(cell.formulaMembership,undefined);
  assert.equal(get(s,'F1').value,1);
  assert.deepEqual(dependents(s,'E3'),[]);
  return {cell,sum:get(s,'F1').value};
},entries=>{
  const xml=strFromU8(entries[part]);
  const unknown=/<c r="I1".*?<\/c>/u.exec(xml)?.[0];
  assert.match(unknown,/<f[^>]*>_xlfn\.DEMONSTRATE\(A1,"7"\)<\/f><v>74<\/v>/u);
  assert.doesNotMatch(xml,/<c r="E[23]"/u);
  return {unknown};
});

replay('indirect',linked,set('A4','A2'),(s,edited)=>{
  const target=edited?'A2':'A3',old=edited?'A3':'A2';
  const value=get(s,'D1').value;
  assert.equal(value,edited?17:9);
  assert.deepEqual(dependents(s,target),['D1']);
  assert.deepEqual(dependents(s,old),[]);
  const upstream=graph(s).dependencies(a,'D1');
  assert.ok(upstream.includes(a+'!'+target)&&!upstream.includes(a+'!'+old));
  return {value,upstream};
},s=>{
  assert.ok(s.apply(set('A4','?')).changed);
  const error=get(s,'D1');
  assert.equal(error.value,'#REF!');
  assert.deepEqual(dependents(s,'A2'),[]);
  return error;
});

replay('distant',linked,set('Z1048576',31),(s,edited)=>{
  const value=get(s,'G1').value;
  assert.equal(value,edited?33:2);
  const targets=cell=>graph(s,{references:[[a,cell]]}).targets;
  const inside=targets('Z1048576'),outside=targets('Y1048576');
  assert.ok(inside.includes(a+'!G1'));
  assert.ok(!outside.includes(a+'!G1'));
  assert.deepEqual(dependents(s,'Z1048576'),['G1']);
  return {value,inside,outside};
},s=>{
  assert.ok(s.apply(set('Y1048576',91)).changed);
  assert.equal(get(s,'G1').value,33);
  return get(s,'G1');
});

replay('circle',linked,formula('H1','Other!A1+1'),(s,edited)=>{
  const closed=graph(s),cycle=closed.diagnostics.filter(r=>r.kind==='circular-reference');
  const values=[get(s,'H1').value,get(s,'A1',b).value,get(s,'C1').value];
  assert.equal(cycle.length,edited?1:0);
  if(edited){
    assert.deepEqual(closed.dependencies(a,'H1'),[b+'!A1']);
    assert.deepEqual(closed.dependencies(b,'A1'),[a+'!H1']);
    assert.ok([a+'!H1',b+'!A1'].includes(cycle[0].cell));
  }
  assert.deepEqual(values,edited?['#NUM!','#NUM!',8]:[null,1,8]);
  return {cycle,values};
},s=>{
  assert.ok(s.apply(set('H1',9)).changed);
  assert.equal(get(s,'A1',b).value,10);
  return get(s,'A1',b);
});

replay('regroup','arch07-regroup-a7209fe0405e.xlsx',formula('D24','A24*2'),(s,edited)=>{
  const rows=[];
  for(let i=3;i<=132;i++) {
    const cell=get(s,'D'+i);
    const factor=i===24&&!edited?3:2;
    assert.equal(cell.formulaForms.effective,'A'+i+'*'+factor);
    assert.equal(cell.value,(i-2)*factor);
    rows.push([i,cell.formulaForms.effective,cell.value,cell.formula.masterCell]);
  }
  return {rows};
},undefined,entries=>({shared:(strFromU8(entries[part]).match(/t="shared"/gu)??[]).length}));

replay('offline','xlsx-94-offline-formulas.xlsx',set('B5',24),(s,edited)=>{
  const off=get(s,'F2'),local=get(s,'F8');
  assert.equal(off.formulaForms.stored,"'[1]North Station'!A5");
  assert.equal(off.value,27.625);
  assert.deepEqual([off.calculationIssue.state,off.calculationIssue.code],['cached','#BLOCKED!']);
  assert.equal(local.value,edited?36:26);
  return {off,local};
},undefined,(entries,original)=>{
  const links=['xl/externalLinks/upstream.xml','xl/externalLinks/_rels/upstream.xml.rels','xl/volatile-readings.xml'];
  return links.map(f=>{assert.deepEqual(entries[f],original[f]);return [f,hash(entries[f])]});
});

test('cursor',async()=>{
  const name='arch07-row-intent-63e12eadf285.xlsx',input=read(join(root,name));
  const s=open(name,input,{preview:false});
  try{
    const selector={scope:'range',sheetId:a,range:'A1:A9',limit:1,selectorVersion:1};
    const page=async cursor=>(await readWorkbookAst({xlsx:{...selector,cursor}},
      {id:'live',revision:7,cursor:1,cleanCursor:0},req=>s.readWorkbookWindow(req))).xlsx;
    const collect=async()=>{
      const rows=[];let cursor;
      do{
        const r=await page(cursor);
        rows.push(...r.items.map(c=>[c.reference,c.value]));
        cursor=r.nextCursor;
      }while(cursor);
      return rows;
    };
    const old=await collect(),first=await page();
    assert.ok(first.nextCursor);
    const trace=[];
    for(const step of ['insert','undo','redo']){
      const start=await page();
      if(step==='insert')s.apply({kind:'sheet.insertRows',sheetId:a,beforeRow:3,count:1});
      else assert.ok(s[step]());
      const before=s.state();
      await assert.rejects(page(start.nextCursor),{code:'XLSX_STALE_READ'});
      await assert.rejects(page(first.nextCursor),{code:'XLSX_STALE_READ'});
      assert.deepEqual(s.state(),before);
      const current=await collect();
      assert.deepEqual(current,step==='undo'?old:[['A2',8],['A4',17],['A5',25]]);
      trace.push({step,generation:before.generation,current,rejected:'XLSX_STALE_READ'});
    }
    const file='cursor.xlsx';
    write(join(out,file),s.serialize());
    const cold=open(name,read(join(out,file)),{preview:false});
    try{
      assert.equal(get(cold,'A4').value,17);
      assert.equal(get(cold,'A5').value,25);
      assert.ok(cold.apply(set('A2',10)).changed);
      assert.ok(cold.undo());
    }finally{cold.close()}
    write(join(out,'cursor.json'),JSON.stringify({name,build,original:hash(input),old,trace,file,digest:hash(read(join(out,file)))},null,2));
  }finally{s.close()}
});

test('vacating a spill preserves formatting, extension payloads and implied neighbor coordinates',()=>{
  const input=read(join(root,linked));
  const variants=[];
  for(const extension of [false,true]){
    const entries=unzipSync(input);
    const extra=extension?'<extLst><ext uri="urn:round-trip"><m:owner xmlns:m="urn:survey">instrument</m:owner></ext></extLst>':'';
    entries[part]=strToU8(strFromU8(entries[part]).replace('<c r="E2">','<c r="E2" s="1">')
      .replace('<c r="E3"><v>3</v></c>','<c r="E3"><v>3</v>'+extra+'</c><c><v>79</v></c>'));
    const s=open(linked,zipSync(entries),{preview:false});
    const check=doc=>{
      assert.equal(get(doc,'E2').value,null);
      assert.equal(get(doc,'E2').styleIndex,1);
      assert.equal(get(doc,'E2').formulaMembership,undefined);
      assert.equal(get(doc,'E3').value,null);
      assert.equal(get(doc,'E3').present,extension);
      assert.equal(get(doc,'F3').value,79);
      assert.equal(get(doc,'F1').value,1);
    };
    try{
      assert.ok(s.apply(set('A1',1)).changed);
      check(s);
      assert.ok(s.undo());assert.equal(get(s,'E2').value,2);
      assert.ok(s.redo());check(s);
      for(const mode of ['incremental','full']){
        const file='retained-'+extension+'-'+mode+'.xlsx';
        write(join(out,file),s.compile({mode}).bytes);
        const raw=read(join(out,file)),xml=strFromU8(unzipSync(raw)[part]);
        assert.equal(xml.includes('instrument'),extension);
        if(!extension)assert.match(xml,/<c r="F3"><v>79<\/v><\/c>/u);
        const cold=open(linked,raw,{preview:false});
        try{check(cold)}finally{cold.close()}
        variants.push({file,mode,extension,sha:hash(raw)});
      }
    }finally{s.close()}
  }
  write(join(out,'retained.json'),JSON.stringify({name:linked,build,original:hash(input),variants},null,2));
});
