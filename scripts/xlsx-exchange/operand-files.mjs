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
// Reopen one file at a time. The report requires all original handoffs.
// A worksheet archive alone can only establish formula text and cached values.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { SaxesParser } from 'saxes';
import { strFromU8, unzipSync } from 'fflate';
import { cases } from './operand-cases.mjs';
import { edit, inspect, prepare, publish, reopen } from '../xlsx-checks/operand-edits.mjs';
import { sha } from '../xlsx-function-roundtrip.mjs';

const ledger=(dir,name,data)=>writeFileSync(join(dir,name+'.json'),JSON.stringify(data),{flag:'wx'});
function stem(s){
  assert.match(s,/^[a-z0-9-]+$/u);
  return s+'.xlsx';
}
// Inspect the physical cell cache independently. Never correct it from a
// later recalculation. Formula names and explicit parameter prefixes matter.
export function verifyPackage(bytes,result){
  verifyWorksheet(unzipSync(bytes)['xl/worksheets/sheet1.xml'],result);
}
export function verifyWorksheet(file,result){
  assert.ok(file?.length);
  const xml=new SaxesParser({xmlns:true}),cells=new Map();
  let cell,tag;
  xml.on('opentag',node=>{
    const key=node.local;
    if(key==='c'){
      const a=node.attributes.r.value;
      assert.ok(!cells.has(a),a);
      cell={type:node.attributes.t?.value||'n'};
      cells.set(a,cell);
    }else if(cell&&(key==='f'||key==='v')){
      assert.equal(cell[key],undefined);
      tag=key;
      cell[tag]='';
    }
  });
  const append=t=>{if(tag)cell[tag]+=t;};
  xml.on('text',append);
  xml.on('cdata',append);
  xml.on('closetag',node=>{
    if(node.local===tag)tag=undefined;
    if(node.local==='c')cell=undefined;
  });
  xml.write(strFromU8(file)).close();
  const types={n:'number',b:'boolean',str:'formulaString',e:'error'};
  for(const {id,cell} of cases){
    for(const [col,read] of Object.entries(result.records[id])){
      const a=col+cell.slice(1),c=cells.get(a);
      assert.ok(c,a);
      const {v,type}=c;
      assert.notEqual(v,undefined,a);
      assert.equal(types[type],read.t,a);
      if(type==='b')assert.match(v,/^[01]$/u,a);
      if(type==='n')assert.ok(v.trim()&&Number.isFinite(Number(v)),a);
      assert.equal(type==='n'?Number(v):type==='b'?v==='1':v,read.v,a);
      assert.equal(c.f,read.f,a);
      assert.equal(read.src,'part-cache',a);
    }
  }
  for(const [i,col] of [...'ABCDE'].entries()){
    const c=cells.get(col+'1');
    assert.equal(Number(c.v),result.controls[i],col);
    if(i>0)assert.ok(c.f,col);
  }
}
// These text-only changes were observed on the External side. Record every one
// as a difference. Stop before overwriting unrecognised or missing formulas.
function observe(s,stage,on=1){
  const r=inspect(s,stage,on);
  for(const f of r.failures){
    if(!f.issue.includes('formula'))continue;
    const c=cases.find(x=>x.id===f.id);
    const idx={P:stage,R:1,S:2,T:0}[f.address[0]];
    const expr=c.expressions[idx];
    const renamed=expr.replace(/^(ENCODEURL|WORKDAY\.INTL)\(/u,'_xlfn.$1(')
      .replace(/^LET\(/u,'_xlfn.LET(').replace(/\bt\b/gu,'_xlpm.t')
      .replace(/^TEXT\(\.125,/u,'TEXT(0.125,');
    assert.notEqual(expr,renamed,f.address);
    assert.equal(f.formula,'IF($A$1=1,'+renamed+',-987654321)',f.address);
  }
  assert.equal(r.controls[stage===0?4:stage+1],cases.length);
  return r;
}
function emit(dir,base,s,stage,on){
  const {hashes,outputs}=publish(s,stage,on,observe);
  const files=[];
  for(const [hash,{bytes,result}] of outputs){
    const file=base+(files.length||'');
    verifyPackage(bytes,result);
    writeFileSync(join(dir,stem(file)),bytes,{flag:'wx'});
    files.push({file,hash,result});
    console.log(file,hash,result.controls);
  }
  return {hashes,files};
}
export function run(dir,action,file,step,arg){
  if (action !== 'init') stem(file);
  if(action==='init'){
    const s=prepare();
    try{
      const source=emit(dir,'a',s,0,0);
      assert.equal(source.files.length,1,'split the input paths for distinct source bytes');
      writeFileSync(join(dir,stem('b')),readFileSync(join(dir,stem('a'))),{flag:'wx'});
      ledger(dir,'source',{cases,source});
    }finally{s.close();}
    return;
  }
  assert.ok(['read','edit'].includes(action));
  assert.ok(Number.isInteger(step)&&step>=0&&step<=(action==='read'?2:3));
  const bytes=readFileSync(join(dir,stem(file))),s=reopen(bytes);
  try{
    const data={file,sha:sha(bytes),step,action};
    if(action==='read'){
      assert.ok(['0','1'].includes(arg));
      data.snapshots=[observe(s,step,Number(arg))];
      s.apply({kind:'workbook.recalculate'});
      data.snapshots.push(observe(s,step,Number(arg)));
    }else{
      data.snapshots=edit(s,step,observe);
      if(step<3)data.handoff=emit(dir,arg,s,(step+1)%3,1);
    }
    verifyPackage(bytes,data.snapshots[0]);
    const ids=[...new Set(data.snapshots.flatMap(r=>r.failures.map(f=>f.id)))];
    console.log(file,action,data.snapshots.map(r=>r.controls.join('/')),ids);
    ledger(dir,file+'-'+action,data);
  }finally{s.close();}
}

const modes=['incremental-ordinary','incremental-external','full-ordinary','full-external'];
const operations=[
  ['open','recalculate','activate','edit1','undo','redo'],
  ['open','recalculate','edit2','undo','redo'],
  ['open','recalculate','restore','undo','redo','deactivate','activate'],
  ['open','recalculate','trial','undo'],
];
export function report(dir){
  const get=file=>{
    assert.match(file, /^[a-z0-9-]+\.(?:json|xlsx)$/u);
    return readFileSync(join(dir,file));
  };
  const load=name=>JSON.parse(get(name+'.json'));
  const inputs=load('source');
  assert.deepEqual(inputs.cases,JSON.parse(JSON.stringify(cases)));
  const files={},outputs={},snapshots={},seen=new Map(),values=[],differences={};
  const rows=Object.fromEntries(cases.map(c=>[c.id,{...c,observations:[]}]));
  function snapshot(key,r){
    assert.ok(!snapshots[key],key);
    const {records,failures,...meta}=r;
    assert.equal(r.controls[r.stage===0?4:r.stage+1],cases.length,key);
    snapshots[key]=meta;
    for(const {id} of cases){
      const row=records[id];
      assert.equal(Object.keys(row).length,4);
      rows[id].observations.push(['P','R','S','T'].map(col=>{
        const {v,t,f,src}=row[col];
        assert.ok(f&&src,key+' '+id+col);
        const entry=[v,t,f,src],text=JSON.stringify(entry);
        if(!seen.has(text)){seen.set(text,values.length);values.push(entry);}
        return seen.get(text);
      }));
    }
    for(const item of failures)(differences[item.id]??=[]).push({key,...item});
  }
  function verify(name,digest,before){
    const bytes=get(name+'.xlsx');
    assert.equal(sha(bytes),digest,name);
    const s=reopen(bytes);
    try{
      const initial=inspect(s,before.stage,before.on);
      assert.deepEqual(JSON.parse(JSON.stringify(initial)),before,name);
      verifyPackage(bytes,initial);
      // Cache origin and execution describe different properties. A fresh
      // evaluation with the same value can keep its original part-cache.
      s.apply({kind:'workbook.recalculate'});
      const after=inspect(s,before.stage,before.on);
      const key=name+'.recalculate';
      if(snapshots[key]){
        for(const {id} of cases){
          const indexes=rows[id].observations[Object.keys(snapshots).indexOf(key)];
          for(const [i,col] of ['P','R','S','T'].entries()){
            const {v,t,f,src}=after.records[id][col];
            assert.deepEqual([v,t,f,src],values[indexes[i]],name+' '+id);
          }
        }
      }else snapshot(name+'.forced',after);
      const counts={};
      for(const {id,cell} of cases){
        const evidence=s.readWorkbookView({view:'xlsx-agent-ast',
          selector:{scope:'calculation',sheetId:'workbook:sheet:1',cell}}).xlsx;
        const {execution,reason,evaluationEpoch,truncated,issue,source}=evidence;
        assert.deepEqual([execution,reason,truncated,issue],['evaluated','explicit',false,undefined],name+' '+id);
        assert.equal(source,after.records[id].P.src);
        assert.ok(evaluationEpoch>=1);
        const marker=[execution,reason,evaluationEpoch,source].join('/');
        counts[marker]=(counts[marker]??0)+1;
      }
      files[name]={execution:counts};
    }finally{s.close();}
    const parts=unzipSync(bytes);
    files[name]={...files[name],sha256:digest,worksheet:sha(parts['xl/worksheets/sheet1.xml']),parts:Object.keys(parts).filter(k=>!k.endsWith('/')).sort()};
  }
  function publication(key,published,stage,on){
    const {hashes,files:copies}=published;
    assert.deepEqual(Object.keys(hashes).sort(),[...modes].sort());
    assert.deepEqual(copies.map(x=>x.hash).sort(),[...new Set(Object.values(hashes))].sort());
    const routes=outputs[key]={};
    for(const {file,hash:digest,result} of copies){
      assert.equal(result.stage,stage);
      assert.equal(result.on,on);
      verify(file,digest,result);
      for(const mode of modes)if(hashes[mode]===digest)routes[mode]=file;
      snapshot(file+'.saved',result);
    }
    return copies.map(x=>x.file);
  }
  function job(file,action,step,on=1){
    const record=load(file+'-'+action);
    assert.deepEqual([record.file,record.action,record.step],[file,action,step]);
    const points=record.snapshots;
    const labels=action==='edit'?operations[step]:['open','recalculate'];
    assert.equal(labels.length,points.length,file);
    let expected=step%3,active=on;
    for(const [i,label] of labels.entries()){
      if(label==='activate')active=1;
      if(label==='deactivate')active=0;
      if(['edit1','trial'].includes(label))expected=1;
      if(label==='edit2')expected=2;
      if(label==='restore')expected=0;
      if(label==='undo')expected=step%3;
      if(label==='redo')expected=(step+1)%3;
      assert.deepEqual([points[i].stage,points[i].on],[expected,active],file+'.'+label);
      if(['edit1','edit2','trial','restore','activate','deactivate'].includes(label)){
        for(const c of cases)assert.equal(points[i].records[c.id].P.src,'calculated',file+' '+label+' '+c.id);
      }
      snapshot(file+'.'+label,points[i]);
    }
    verify(file,record.sha,points[0]);
    if(action==='edit'&&step!==3)return publication(file,record.handoff,expected,active);
    assert.equal(record.handoff,undefined);
  }
  assert.deepEqual(publication('start',inputs.source,0,0),['a']);
  assert.equal(sha(get('b.xlsx')),files.a.sha256);
  job('ahot','read',0);
  for(const a of job('a1','edit',1)){
    job(a+'entry','read',2);
    job(a+'restore','read',0);
    job(a+'cold','read',0,0);
    job(a+'end','edit',3);
  }
  assert.deepEqual(job('b','edit',0,0),['b2']);
  job('b2entry','read',1);
  for(const b of job('b2end','edit',2)){
    job(b+'entry','read',0);
    job(b+'trial','read',1);
    job(b+'undo','read',0);
  }
  return {files,outputs,snapshots,order:Object.keys(snapshots),columns:['P','R','S','T'],
    fields:['value','type','formula','source'],values,rows,differences};
}

if (import.meta.main) {
  const [dir, action, file, index, arg] = process.argv.slice(2);
  if (action === 'report') {
    const result = report(dir);
    ledger(dir, 'observations', result);
    console.log('Files', Object.keys(result.files).length, 'snapshots', result.order.length,
      'formulas', Object.keys(result.rows).length, 'differences', Object.keys(result.differences));
  } else {
    if (action === 'edit' && Number(index) < 3) stem(arg);
    run(dir, action, file, Number(index), arg);
  }
}
