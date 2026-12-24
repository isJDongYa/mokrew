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
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {open,read,sha} from '../xlsx-function-roundtrip.mjs';
import {buildId} from '../document-check.mjs';

// prepare SOURCE DIRECTORY [SOURCE_SHA256] writes wa, bi and bf for a second editor.
// resume DIRECTORY requires the returned copies named <stem>-external.xlsx.
// verify DIRECTORY also requires the returned copies of ai and af.
// The caller records the identity of the other editor and its edit/undo observations.
const [action,input,output,digest]=process.argv.slice(2);
assert.ok(['prepare','resume','verify'].includes(action));
const dir=action==='prepare'?output:input;
const registered='e0955ee5cc1c576b49178a8c1887b5ff7be625c5b17c992e2546a341e3ae6aaf';
const metadata=join(dir,'source.json');
const expected=action==='prepare'?(digest??registered):JSON.parse(readFileSync(metadata,'utf8')).sha256;
assert.match(expected,/^[0-9a-f]{64}$/u);
const file=name=>join(dir,name+'.xlsx');
const load=name=>readFileSync(file(name));
const report=[];
const data=[[90,80,80,60,310],[105,80,80,60,325],[105,75,80,60,320],[105,75,85,60,325]];
const opts={preview:false,formulaEnvironment:{locale:'zh-CN'}};
const refs=['B2','B3','B4','B5','C15'];
function snapshot(s) {
  return [...s.ast().worksheets.values()].map(ws=>[ws.name,ws.cells.map(c=>{
    const x=read(s,c.reference,ws.id);
    return [x.reference,x.valueKind,x.value,x.formula?.text??null,x.formattedValue,x.styleIndex??0];
  })]);
}
const source=action==='prepare'?readFileSync(input):load('wa');
assert.equal(sha(source),expected,'Unrecognized source workbook');
const baseline=open('wa.xlsx',source,opts);
let initial,id;
try{
  initial=snapshot(baseline);
  id=baseline.ast().workbook.sheets[0].id;
}finally{baseline.close()}
assert.deepEqual(initial.map(s=>s[0]),['Cases','Zinc','Alpha']);
function verify(s,step) {
  const expected=structuredClone(initial);
  for(const row of expected[0][1]){
    const idx=refs.indexOf(row[0]);
    if(idx!==-1){row[2]=data[step][idx];row[4]=String(row[2]);}
  }
  assert.deepEqual(snapshot(s),expected);
  const cells=refs.map(r=>read(s,r,id));
  assert.deepEqual(cells.map(c=>c.value),data[step]);
  assert.equal(cells[4].formula.text,'SUM(B2:B5)');
  return {values:cells.map(c=>c.value),formula:cells[4].formula.text,source:cells[4].resultSource,
    sheets:expected.length,cells:expected.flatMap(s=>s[1]).length,contentHash:sha(JSON.stringify(expected))};
}
const write=(name,bytes)=>writeFileSync(file(name),bytes,{flag:'wx'});
function change(s,ref,value){s.apply({kind:'sheet.setCell',sheet:id,cell:ref,value});}
function handoff(from,step,targets,emit) {
  const bytes=load(from), s=open(from+'.xlsx',bytes,opts);
  try {
    const before=verify(s,step);
    const rec={from,input:sha(bytes),before};
    report.push(rec);
    if(step===3){
      change(s,'B4',86); assert.equal(read(s,'C15',id).value,326);
      s.undo();verify(s,3);rec.undo=true;
      return;
    }
    change(s,refs[step],data[step+1][step]);
    const after=verify(s,step+1);
    assert.equal(after.source,'calculated');
    s.undo();verify(s,step);s.redo();verify(s,step+1);
    rec.undo=rec.redo=true;
    rec.after=after;
    rec.outputs={};
    for(const [mode,name] of Object.entries(targets)){
      const {bytes:result,report:r}=s.compile({mode});
      if(mode==='incremental')assert.deepEqual(r.unplanned,[]);
      const t=open(name+'.xlsx',result,opts);
      try{
        const reopened=verify(t,step+1);
        if(emit)write(name,result);
        assert.deepEqual(snapshotFromDisk(name,step+1),reopened);
        assert.equal(sha(load(name)),sha(result),name+' was not produced by this revision and mode');
        rec.outputs[mode]={name,sha256:sha(load(name)),reopened};
      }finally{t.close();}
    }
  }finally{s.close();assert.equal(sha(load(from)),sha(bytes));}
}
function snapshotFromDisk(name,step){
  const s=open(name+'.xlsx',load(name),opts);
  try{return verify(s,step);}finally{s.close();}
}

if(action==='prepare'){
  mkdirSync(dir,{recursive:true});
  write('wa',source);
  writeFileSync(metadata,JSON.stringify({sha256:expected,original:expected===registered}),{flag:'wx'});
}
handoff('wa',0,{incremental:'bi',full:'bf'},action==='prepare');
if(action!=='prepare'){
  handoff('wa-external',1,{incremental:'ai',full:'af'},action==='resume');
  for(const route of ['i','f']){
    handoff('b'+route+'-external',2,{incremental:'b'+route+'i',full:'b'+route+'f'},action==='resume');
    if(action==='verify')handoff('a'+route+'-external',3);
  }
}
console.log(JSON.stringify({build:buildId(),action,source:expected,original:expected===registered,report},null,2));
