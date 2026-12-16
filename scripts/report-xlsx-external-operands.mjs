// Replay the file handoffs, not the GUI. The checklist also requires the External
// action record, screenshots and a review of each individual test's scope.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {cases} from './xlsx-external-operand-cases.mjs';
import {inspect,reopen} from './check-xlsx-external-operands.mjs';
import {verifyPackage} from './xlsx-external-operand-handoff.mjs';

const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const modes=['incremental-ordinary','incremental-external','full-ordinary','full-external'];
const operations=[
  ['open','recalculate','activate','edit1','undo','redo'],
  ['open','recalculate','edit2','undo','redo'],
  ['open','recalculate','restore','undo','redo','deactivate','activate'],
  ['open','recalculate','trial','undo'],
];
export function report(dir){
  const get=file=>readFileSync(join(dir,file));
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
    assert.equal(hash(bytes),digest,name);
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
    files[name]={...files[name],sha256:digest,worksheet:hash(parts['xl/worksheets/sheet1.xml']),parts:Object.keys(parts).filter(k=>!k.endsWith('/')).sort()};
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
  assert.equal(hash(get('b.xlsx')),files.a.sha256);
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
if(import.meta.main){
  const result=report(process.argv[2]);
  writeFileSync(process.argv[3],JSON.stringify(result),{flag:'wx'});
  console.log('Files',Object.keys(result.files).length,'snapshots',result.order.length,
    'formulas',Object.keys(result.rows).length,'observed differences',Object.keys(result.differences));
}
