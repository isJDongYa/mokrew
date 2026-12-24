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
// The same caller as ordinary Save, with an explicit file write and a fresh provider on reopening.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
const { create } = await installed('growth.document.xlsx/dist/format.js');

const folder=resolve(process.argv[2]), name='arch07-X417-73b932fb.xlsx',id='working',sheet='workbook:sheet:1';
const body=readFileSync(join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','xlsx',name));
const hash=b=>createHash('sha256').update(b).digest('hex');
const original=hash(body),build=hash(readFileSync(treeLock));
assert.ok(original.startsWith('73b932fb'));
mkdirSync(folder,{recursive:true});
async function open(filename,bytes=body,history=[],cleanCursor=0) {
  const f=create();
  await f.open({id,path:join(folder,filename),name:filename,bytes,history,cursor:history.length,cleanCursor,isolatedRead:false});
  const s=f.get(id).native;
  const query=cell=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell;
  const read=()=>{
    const cells=['A1','B1','C1'].map(query);
    const {mode,calculationCompleted,calculateOnSave}=s.ast().workbook.calculation;
    const {dirty,revision,generation,filePath}=s.state();
    return {values:cells.map(c=>c.value),formulas:cells.slice(1).map(c=>c.formula.text),
      issues:cells.slice(1).map(c=>c.calculationIssue?.state??null),mode,calculationCompleted,calculateOnSave,
      revision,generation,dirty,filePath};
  };
  return {s,f,query,read,close:()=>f.close(id)};
}
const update=value=>({kind:'sheet.setCell',sheet,cell:'A1',value});
const save=(label,data)=>writeFileSync(join(folder,label+'.json'),JSON.stringify({build,name,original,...data},null,2)+'\n');
const mismatch={code:'DOCUMENT_STALE_SAVE'};
for(const calculateOnSave of [true,false]){
  const label=calculateOnSave?'recompute':'retain',file=label+'.xlsx';
  const {s,f,read,close}=await open(file);
  const history=[{kind:'workbook.setCalculation',mode:'manual',calculateOnSave},update(618)];
  const initial=read();
  for(const command of history){
    const before=read();
    assert.ok(s.apply(command).changed);
    const after=read();
    assert.ok(s.undo());assert.deepEqual(read().values,before.values);
    assert.ok(s.redo());assert.deepEqual(read().values,after.values);
  }
  const pending=read();
  assert.deepEqual(pending.values,[618,418,836]);
  assert.deepEqual(pending.issues,['cached','cached']);
  const token=label+'-1';
  const bytes=await f.serialize(id,false,{saveId:token});
  const receipt=s.outputReceipt();
  assert.equal(receipt.outputHash,hash(bytes));
  assert.deepEqual(read(),pending);
  const wrong=Uint8Array.from(bytes);wrong[wrong.length-1]^=1;
  assert.throws(()=>f.saved(id,wrong,token),mismatch);
  assert.deepEqual(read(),pending);
  const preview=await f.serialize(id,false);
  // A snapshot still contains the source caches and must not consume the pending publication.
  assert.equal(hash(preview)===hash(bytes),!calculateOnSave);
  assert.deepEqual(read(),pending);
  writeFileSync(join(folder,file),bytes);
  const saved=readFileSync(join(folder,file));
  f.saved(id,Uint8Array.from(saved),token);
  const confirmed=read();
  const expected=calculateOnSave?[618,619,1238]:[618,418,836];
  const verify=value=>{
    assert.deepEqual(value.values,expected);
    assert.deepEqual(value.formulas,['A1+1','B1*2']);
    assert.equal(value.mode,'manual');
    assert.equal(value.calculationCompleted,calculateOnSave);
    assert.equal(value.calculateOnSave,calculateOnSave);
    assert.equal(value.dirty,false);
    assert.deepEqual(value.issues,calculateOnSave?[null,null]:['cached','cached']);
  };
  verify(confirmed);
  assert.equal(confirmed.revision,pending.revision);
  assert.ok(s.undo());assert.deepEqual(read().values,initial.values);
  assert.ok(s.redo());verify(read());
  assert.throws(()=>f.saved(id,bytes,token),mismatch);
  close();
  const parts=unzipSync(saved);
  const flags=strFromU8(parts['xl/workbook.xml']).match(/<(?:\w+:)?calcPr\b[^>]*>/u)[0];
  const row=strFromU8(parts['xl/worksheets/sheet1.xml']).match(/<(?:\w+:)?row\b[^>]*r="1".*?<\/(?:\w+:)?row>/su)[0];
  assert.match(flags,/calcMode="manual"/u);
  for(const v of expected)assert.ok(row.includes('>'+v+'<'));
  const reopened=await open(file,saved);
  const cold=reopened.read();verify(cold);
  assert.equal(hash(await reopened.f.serialize(id,true)),hash(saved));
  reopened.s.apply(update(700));assert.equal(reopened.read().values[0],700);
  assert.ok(reopened.s.undo());verify(reopened.read());
  reopened.close();
  const restored=await open(file,body,history,history.length);
  const journal=restored.read();verify(journal);restored.close();
  save(label,{initial,pending,confirmed,cold,journal,flags,row,output:hash(saved),preview:hash(preview),receipt});
  console.log(label,cold.values,cold.issues);
}

{
  const file='bound.xlsx';
  const {s,f,read,close}=await open(file);
  s.apply(update(618));
  const old=await f.serialize(id,false,{saveId:'first'}),a=s.outputReceipt();
  s.apply(update(725));
  const current=await f.serialize(id,false,{saveId:'second'}),b=s.outputReceipt();
  assert.notEqual(a.outputHash,b.outputHash);
  const before=read(),rejected=[];
  for(const [data,token] of [[old,'second'],[current,'first'],[old,'first'],[current,undefined]]){
    assert.throws(()=>f.saved(id,Uint8Array.from(data),token),mismatch);
    assert.deepEqual(read(),before);
    rejected.push({output:hash(data),token:token??null,code:mismatch.code});
  }
  writeFileSync(join(folder,file),current);
  const fromDisk=readFileSync(join(folder,file));
  f.saved(id,Uint8Array.from(fromDisk),'second');
  const confirmed=read();
  assert.equal(confirmed.dirty,false);
  assert.throws(()=>f.saved(id,current,'second'),mismatch);
  assert.ok(s.undo());assert.equal(read().values[0],618);
  assert.ok(s.redo());assert.equal(read().values[0],725);
  close();
  const next=await open(file,fromDisk),cold=next.read();
  assert.deepEqual(cold.values,[725,726,1452]);next.close();
  save('bound',{a,b,before,rejected,confirmed,cold,output:hash(fromDisk)});
  console.log('publication',rejected.length,cold.values);
}
