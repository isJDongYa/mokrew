// Each command consumes one real, closed workbook or creates the two originals.
// node scripts/xlsx-external-operand-handoff.mjs DIR init
// ... DIR read FILE STAGE ON        observe before/after a forced calculation
// ... DIR edit FILE STEP [OUTPUT]   steps 0..2 save, 3 tests edit + undo
// Use stems, not extensions. Existing files are never replaced.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {SaxesParser} from 'saxes';
import {strFromU8,unzipSync} from 'fflate';
import {cases} from './xlsx-external-operand-cases.mjs';
import {edit,inspect,prepare,publish,reopen} from './check-xlsx-external-operands.mjs';

const sha=b=>createHash('sha256').update(b).digest('hex');
const ledger=(dir,name,data)=>writeFileSync(join(dir,name+'.json'),JSON.stringify(data),{flag:'wx'});
function stem(s){
  assert.match(s,/^[a-z0-9-]+$/u);
  return s+'.xlsx';
}
// Inspect the physical cell cache independently. Never correct it from a
// later recalculation. Formula names and explicit parameter prefixes matter.
export function verifyPackage(bytes,result){
  const file=unzipSync(bytes)['xl/worksheets/sheet1.xml'];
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
if(import.meta.main){
  const [dir,action,file,index,arg]=process.argv.slice(2);
  run(dir,action,file,Number(index),arg);
}
