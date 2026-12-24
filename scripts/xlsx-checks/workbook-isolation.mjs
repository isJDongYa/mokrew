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
import { documentCheck, tree as installationRoot } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import { readFileSync as read, writeFileSync as write } from 'node:fs';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import { xlsxPart, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'workbook-isolation');
const { calculateXlsxModel } = await xlsxPart('spreadsheet/formulaCalculation.js');

const root=checkFiles.fixtures;
const out=checkFiles.output;

const sha=b=>createHash('sha256').update(b).digest('hex');
const build=sha(read(resolve(installationRoot, 'tree-lock.json')));
const a='workbook:sheet:1',b='workbook:sheet:2',main='arch07-X417-73b932fb.xlsx';
const sid=n=>'workbook:sheet:'+n;
const workbook=(op,args)=>({kind:'workbook.'+op,...args});
const add=(name,position)=>workbook('addSheet',{name,...(position!==undefined?{position}:{})});
const move=(sheetId,position)=>workbook('moveSheet',{sheetId,position});
const state=(sheetId,state)=>workbook('setSheetState',{sheetId,state});
const rename=(sheetId,name)=>workbook('renameSheet',{sheetId,name});
const set=(cell,value,sheet=a)=>({kind:'sheet.setCell',sheet,cell,value});
const formula=(cell,text,sheet)=>({...set(cell,null,sheet),formula:{kind:'normal',text}});
const style=(range,numberFormat,sheetId=a)=>({kind:'sheet.setRangeStyle',sheetId,range,style:{numberFormat}});
const query=(s,scope,cell,sheetId=a)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId,cell}}).xlsx;
const get=(s,cell,id)=>query(s,'cell',cell,id).cell;
const batch=(s,...commands)=>s.apply({kind:'document.batch',commands});
const order=s=>s.ast().workbook.sheets.map(t=>[t.id,t.name,t.state]);
const model=(s,opts={})=>{
  const r=s.ast();
  return calculateXlsxModel(r.workbook,r.worksheets,r.sharedStrings,{snapshot:true,...opts});
};

function run(tag,body,{name=main,options={},patch}={}){
  test(tag,()=>{
    const source=read(join(root,name));
    const input=patch?patch(source):source;
    const report={build,name,parent:sha(source),input:sha(input),steps:[],outputs:[]};
    if(patch)write(join(out,tag+'-input.xlsx'),input);
    const s=open(name,input,{preview:false,...options});
    const step=(step,data)=>report.steps.push({step,generation:s.state().generation,...data});
    const saved=(label,check)=>{
      for(const mode of ['incremental','full']){
        const file=tag+'-'+label+'-'+mode+'.xlsx';
        const raw=s.compile({mode}).bytes;
        write(join(out,file),raw);
        const disk=read(join(out,file));
        const cold=open(name,disk,{preview:false,calculateOnOpen:false});
        try{
          const result=check(cold,unzipSync(disk));
          assert.ok(cold.apply(set('L8',7)).changed);
          assert.ok(cold.undo());assert.ok(cold.redo());
          report.outputs.push({file,mode,digest:sha(disk),result});
        }finally{cold.close()}
      }
    };
    try{
      body(s,step,saved);
      assert.equal(sha(read(join(root,name))),report.parent);
      write(join(out,tag+'.json'),JSON.stringify(report,null,2));
    }finally{s.close()}
  });
}

run('identity',(s,step,saved)=>{
  const key=sheetId=>s.ast().workbook.sheets.find(v=>v.id===sheetId);
  s.apply(add('East'));s.apply(add('West'));
  batch(s,set('A1',12,b),set('A1',28,sid(3)),formula('D1','SUM(East:West!A1)'),formula('E1','East!A1'));
  const check=(doc,n,ids)=>{
    const members=order(doc);
    assert.deepEqual(members.map(([k])=>k),ids);
    assert.equal(get(doc,'D1').value,n);
    assert.equal(get(doc,'E1').value,12);
    const g=model(doc),edges=g.dependencies(a,'D1');
    assert.deepEqual([...edges].sort(),(n===40?[b,sid(3)]:[b,sid(3),sid(4)]).map(k=>k+'!A1').sort());
    return {members,edges,n,direct:get(doc,'E1').formula.text,span:get(doc,'D1').formula.text};
  };
  const base=[a,b,sid(3)],middle=[a,b,sid(4),sid(3)],last=[...base,sid(4)];
  step('base',check(s,40,base));
  s.apply(add('Center',2));s.apply(set('A1',7,sid(4)));
  step('inside',check(s,47,middle));saved('inside',doc=>check(doc,47,middle));
  s.apply(move(sid(4),3));
  step('outside',check(s,40,last));
  assert.ok(s.undo());step('undo',check(s,47,middle));
  assert.ok(s.redo());step('redo',check(s,40,last));
  saved('outside',doc=>check(doc,40,last));
  s.apply(move(b,0));
  s.apply(rename(b,'Far East'));
  s.apply(state(b,'veryHidden'));
  assert.equal(key(b).state,'veryHidden');
  const hidden=doc=>{
    const names=order(doc),value=get(doc,'E1');
    assert.deepEqual(names[0],[b,'Far East','veryHidden']);
    assert.equal(value.formula.text,"'Far East'!A1");
    assert.equal(value.value,12);
    assert.deepEqual(model(doc).dependencies(a,'E1'),[b+'!A1']);
    return {names,formula:value.formula.text,value:value.value};
  };
  step('hidden',hidden(s));
  for(let i=0;i<3;i++)assert.ok(s.undo());
  step('restored',check(s,40,last));
  for(let i=0;i<3;i++)assert.ok(s.redo());
  step('rehidden',hidden(s));saved('hidden',hidden);
});

run('calendar',(s,step,saved)=>{
  s.apply(add('Hidden dates'));
  batch(s,style('D1','yyyy-mm-dd'),set('D1',60),style('D1','yyyy-mm-dd',b),set('D1',60,b));
  s.apply(state(b,'veryHidden'));
  const verify=(doc,system)=>{
    const values=[a,b].map(sheet=>{
      const cell=get(doc,'D1',sheet);
      assert.equal(cell.value,60);
      assert.equal(cell.formattedValue,system==='1900'?'1900-02-29':'1904-03-01');
      return {sheet,raw:cell.value,text:cell.formattedValue,style:cell.styleIndex};
    });
    assert.equal(order(doc)[1][2],'veryHidden');
    return {system,values};
  };
  step('initial',verify(s,'1900'));
  s.apply(workbook('setProperties',{commandVersion:1,argumentProfile:'dateSystem=1904',dateSystem:'1904'}));
  step('changed',verify(s,'1904'));
  assert.ok(s.undo());step('undo',verify(s,'1900'));
  assert.ok(s.redo());step('redo',verify(s,'1904'));
  saved('calendar',doc=>verify(doc,'1904'));
});

run('iteration',(s,step,saved)=>{
  const base=s.ast(),zero=base.workbook.calculation;
  const options=workbook('setCalculation',{iterate:true,iterationCount:12,iterationDelta:.01});
  const initial=['E1','F1'].map(k=>get(s,k).value);
  assert.deepEqual(initial,[0,0]);
  const prior=model(s);
  assert.ok(prior.diagnostics.some(v=>v.kind==='circular-reference'));
  const check=doc=>{
    const settings=doc.ast().workbook.calculation;
    assert.deepEqual([settings.iterate,settings.iterationCount,settings.iterationDelta],[true,12,.01]);
    const result=model(doc),issues=result.diagnostics.filter(v=>v.kind==='iteration-limit');
    assert.equal(issues.length,1);
    assert.deepEqual([issues[0].cell,issues[0].iterations,issues[0].delta],[a+'!F1',12,1]);
    const values=['E1','F1'].map(k=>get(doc,k).value);
    assert.deepEqual(values,[.9921875,0]);
    return {issues,values,settings};
  };
  step('before',{initial,zero});
  s.apply(options);step('iterate',check(s));
  assert.ok(s.undo());assert.deepEqual(['E1','F1'].map(k=>get(s,k).value),initial);
  assert.ok(s.redo());step('again',check(s));
  saved('iteration',check);
},{patch:input=>{
  const z=unzipSync(input),k='xl/worksheets/sheet1.xml';
  z[k]=strToU8(strFromU8(z[k]).replace('</row>','<c r="E1"><f>(E1+1)/2</f><v>0</v></c><c r="F1"><f>1-F1</f><v>0</v></c></row>'));
  return zipSync(z);
}});

const env={documentPath:'clock.xlsx',locale:'zh-CN',clockVersion:1,randomVersion:1};
let tick=0,now=new Date(2026,11,10,12);
run('clock',(s,step,saved)=>{
  const observe=(k,day)=>{
    const before=tick;
    const values=['D1','E1','F1'].map(k=>get(s,k).value);
    assert.deepEqual(values,[day,day+.5,day+.5]);
    assert.equal(tick,before);
    step(k,{values,locale:env.locale,zone:Intl.DateTimeFormat().resolvedOptions().timeZone,clockVersion:env.clockVersion,tick});
  };
  batch(s,formula('D1','TODAY()'),formula('E1','NOW()'),formula('F1','NOW()'));
  observe('first',46366);
  const previous=tick;
  now=new Date(2026,11,11,12);env.clockVersion++;
  s.apply(workbook('recalculate',{}));
  assert.equal(tick,previous+1);
  observe('second',46367);
  saved('refreshed',doc=>{
    const cached=['D1','E1','F1'].map(k=>get(doc,k).value);
    assert.deepEqual(cached,[46367,46367.5,46367.5]);
    return {cached};
  });
},{options:{formulaEnvironment:env,clock:{now(){tick++;return new Date(now)}}}});

run('opaque',(s,step)=>{
  const overview=s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'overview'}}).xlsx.items;
  assert.deepEqual(overview.map(r=>r.grid),['grid-read-write','unreadable']);
  const diagnostics=s.ast().parseDiagnostics;
  assert.equal(diagnostics[0].partPath,overview[1].partPath);
  assert.match(diagnostics[0].message,/missing for si 8/u);
  const prior=s.state(),root=s.ast();
  assert.throws(()=>get(s,'B9',b),/不可读/u);
  assert.throws(()=>s.apply(set('B9',22,b)),/cannot be edited/u);
  assert.equal(s.ast(),root);assert.deepEqual(s.state(),prior);
  step('blocked',{diagnostics,overview,invalidCell:'B9',range:'entire worksheet'});
  assert.equal(get(s,'A3').value,9);
  s.apply(set('A3',22));assert.equal(get(s,'D1').value,22);
  assert.ok(s.undo());assert.equal(get(s,'D1').value,9);
  assert.ok(s.redo());assert.equal(get(s,'D1').value,22);
  for(const mode of ['incremental','full']){
    const before=s.state();
    assert.throws(()=>s.compile({mode}),/save validation failed.*missing for si 8/u);
    assert.deepEqual(s.state(),before);
    step(mode,{denied:true,validCell:get(s,'D1').value});
  }
},{name:'arch07-linked-240889f1e97c.xlsx',patch:input=>{
  const z=unzipSync(input),k='xl/worksheets/mokrew-sheet-2.xml';
  z[k]=strToU8(strFromU8(z[k]).replace(/<sheetData>.*?<\/sheetData>/u,
    '<sheetData><row r="9"><c r="B9"><f t="shared" si="8"/><v>21</v></c></row></sheetData>'));
  return zipSync(z);
}});
