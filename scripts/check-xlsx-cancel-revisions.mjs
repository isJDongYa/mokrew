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
import { installed, treeLock } from './document-check.mjs';
// A live onProgress callback re-enters the real evaluator. The first result
// must neither replace newer edits nor reach the XML cache on disk.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync as read,writeFileSync as write,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
const { createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const name='arch07-input-2c48c867e20f.xlsx',sheet='workbook:sheet:1';
const file=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','xlsx',name),input=read(file);
const sha=data=>createHash('sha256').update(data).digest('hex');
const out=resolve(process.argv[2]);mkdirSync(out,{recursive:true});
const set=value=>({kind:'sheet.setCell',sheet,cell:'A1',value});
const check=(s,root)=>{
  const tab=s.ast().worksheets.get(sheet),cells=new Map(tab.cells.map(c=>[c.reference,c]));
  const formulas=tab.cells.filter(c=>c.formula);
  assert.equal(formulas.length,917);
  const values={A1:root,B1:12/root,C1:root===4?-5:1/(root-4),H1:8515+130*root};
  for(let i=3;i<=132;i++){
    const a=i-2;
    for(const [j,n] of [a+root,2*a,(i===24?3:2)*a,33+root,7*a,a+root,Math.floor(100*a/8+0.5)/100].entries())values['BCDEFGH'[j]+i]=n;
  }
  for(const [key,expected] of Object.entries(values))assert.equal(cells.get(key).content.value,expected,key);
  const row=cell=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',cell,sheetId:sheet}}).xlsx.cell;
  for(const ref of ['A1','B1','C1','H1','G132'])assert.equal(row(ref).value,values[ref]);
  return {generation:s.state().generation,root,total:values.H1,asserted:Object.keys(values).length,
    digest:sha(JSON.stringify(formulas.map(c=>[c.reference,c.formula.text,c.content.value])))};
};
const outputs=[];
for(const mode of ['abort','stale','abort-only']){
  const controller=new AbortController(),events=[];
  let active=false;
  const s=open(name,input,{preview:false,calculateOnOpen:true,onProgress(e){
    if(!active||e.phase!=='calculate'||e.completed!==255)return;
    active=false;
    assert.ok(e.total>e.completed);events.push({progress:e});
    if(mode!=='abort-only'){
      for(const v of [6,12]){
        assert.ok(s.apply(set(v),s.state()).changed);
        events.push(check(s,v));
      }
    }
    if(mode!=='stale')controller.abort();
  }});
  try{
    events.push(check(s,4));
    const first=s.state(),initial=s.ast();
    active=true;
    assert.throws(()=>s.prepare(set(99),first,controller.signal),error=>{
      if(error.name==="AssertionError")throw error;
      const rejected=mode==='stale'?error.code:error.name;
      assert.equal(rejected,mode==='stale'?'XLSX_STALE_REVISION':'AbortError');
      events.push({rejected});return true;
    });
    assert.equal(active,false);
    if(mode==='abort-only'){
      assert.equal(s.ast(),initial);assert.deepEqual(s.state(),first);
      assert.equal(sha(s.serialize()),sha(input));
      assert.throws(()=>s.apply(set(99),first,controller.signal),{name:'AbortError'});
      assert.deepEqual(s.state(),first);
      for(const v of [6,12]){assert.ok(s.apply(set(v)).changed);events.push(check(s,v))}
    }
    assert.equal(s.historyInfo().undo,2);assert.equal(s.state().generation,2);
    events.push(check(s,12));
    for(const [action,v] of [['undo',6],['undo',4],['redo',6],['redo',12]]){
      assert.ok(s[action]());events.push({action,...check(s,v)});
    }
    const dest=join(out,mode+'.xlsx');
    write(dest,s.serialize());const bytes=read(dest);
    const xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    assert.match(xml,/<c r="A1"[^>]*><v>12<\/v>/u);
    const cold=open(name,bytes,{preview:false,calculateOnOpen:false});
    try{
      const reopened=check(cold,12);
      assert.equal(reopened.digest,events.at(-1).digest);
      events.push({reopened});assert.ok(cold.apply(set(6)).changed);
      events.push(check(cold,6));assert.ok(cold.undo());events.push(check(cold,12));assert.ok(cold.redo());events.push(check(cold,6));
    }finally{cold.close()}
    outputs.push({mode,sha:sha(bytes),events});console.log('verified',mode);
  }finally{s.close()}
}
assert.equal(sha(read(file)),sha(input));
write(join(out,'cycles.json'),JSON.stringify({name,original:sha(input),build:sha(read(treeLock)),outputs},null,2)+'\n');
