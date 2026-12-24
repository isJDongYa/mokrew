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
import { treeLock } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync, copyFileSync, openSync, fsyncSync, closeSync } from 'node:fs';
import { join } from 'node:path';
import { engine, read, sample, sha, out, save, setup } from './support/runtime.mjs';

const name='pdf-ui-visual-native-backgrounds-20261210.pdf';
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const baseline=sample(name);
const record={name,original:sha(baseline),build:sha(readFileSync(treeLock)),
  monotonic:'performance.now, milliseconds',scope:'single paired local observation, no percentile claim',routes:[]};
const options={scope:'text',page:1,lastPage:1};
const inspect=doc=>read(doc.ast(),options).items;
const text=rows=>rows.map(t=>t.text).join('');
const old='White native textPlain BOLD ItalicImage baseTurn typeUnchanged footer';
const changed=old.replace('BOLD','RED');
const edit=rows=>{
  assert.equal(text(rows),old);
  return {operation:'replaceText',pageNumber:1,target:rows.find(v=>v.text==='BOLD ').editTarget,
    flow:'inline',replacements:[{start:0,end:4,text:'RED'}]};
};
function verify(rows){
  assert.equal(text(rows),changed);
  const italic=rows.find(r=>r.text==='Italic');
  assert.ok(Math.abs(italic.x-154.967)<.00001);
  assert.equal(italic.y,264);
}
function timing(route){
  const stages={};
  const result={route,stages,confirmation:null};
  record.routes.push(result);
  const elapsed=async(key,task)=>{
    const t=performance.now();
    const value=await task();
    stages[key]=performance.now()-t;
    return value;
  };
  return {elapsed,result};
}
{
  const {elapsed,result}=timing('native');
  const file=join(out,'engine.pdf');
  writeFileSync(file,baseline,{flag:'wx'});
  const doc=await elapsed('open',()=>open(name,readFileSync(file)));
  const rows=await elapsed('read',()=>inspect(doc));
  const command=edit(rows);
  await elapsed('edit',()=>doc.apply(command));
  verify(inspect(doc));
  assert.ok(doc.undo());assert.equal(text(inspect(doc)),old);
  assert.ok(doc.redo());verify(inspect(doc));
  assert.equal(sha(readFileSync(file)),record.original);
  await elapsed('save',()=>{
    const bytes=doc.serialize();
    const fd=openSync(file,'w');
    try{writeFileSync(fd,bytes);fsyncSync(fd)}finally{closeSync(fd)}
  });
  await doc.close();
  const fresh=await elapsed('reopen',()=>open(name,readFileSync(file)));
  verify(inspect(fresh));
  result.output=sha(readFileSync(file));result.text=text(inspect(fresh));
  await fresh.close();
}
await setup(async({project,tool,send})=>{
  const {elapsed,result}=timing('agent');
  const path=join(project,name);
  writeFileSync(path,baseline,{flag:'wx'});
  const {id}=await elapsed('open',()=>tool('document_open',{path}));
  const projectRows=async key=>(await tool('document_read',{id:key,pdf:options})).content.items;
  const rows=await elapsed('read',()=>projectRows(id));
  const command=edit(rows);
  await elapsed('enterEditMode',()=>send('document.mode',{id,edit:true}));
  const {revision}=await send('document.status',{id});
  const args={id,revision,requestId:'staged-local-change',edit:command};
  await elapsed('edit',()=>tool('document_edit',args));
  verify(await projectRows(id));
  await send('document.command',{id,direction:'undo'});
  assert.equal(text(await projectRows(id)),old);
  await send('document.command',{id,direction:'redo'});
  verify(await projectRows(id));
  assert.equal(sha(readFileSync(path)),record.original);
  const updated=await send('document.status',{id});
  await elapsed('save',()=>tool('document_save',{id,revision:updated.revision}));
  await send('document.discard',{id});
  const {id:fresh}=await elapsed('reopen',()=>tool('document_open',{path}));
  assert.notEqual(fresh,id);
  const cold=await projectRows(fresh);
  verify(cold);
  result.output=sha(readFileSync(path));result.text=text(cold);
  copyFileSync(path,join(out,'agent.pdf'));
});
assert.equal(record.routes[0].output,record.routes[1].output);
assert.equal(sha(sample(name)),record.original);
save('stages',record);
