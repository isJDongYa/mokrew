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
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync as file, writeFileSync as write } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { buildId } from '../document-check.mjs';
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { engine, read, sha, compile, out as base, sample, fixtures, verifier } from './support/runtime.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const build=buildId();
const script=fileURLToPath(new URL('./support/field-revisions.py',import.meta.url));
for(const field of ['Amount','Approved','rotate'])test('Reopen and continue the desktop revision for '+field,()=>{
  const folder=desktopOutputs('sourceRevision-'+field);
  const out=join(base,field);
  mkdirSync(out,{recursive:true});
  const {name,steps,original,build:expected}=JSON.parse(file(join(folder,'session.json')));
  const bytes=file(join(folder,name));
  assert.equal(build,expected);
  assert.equal(sha(sample(name)),original);
  assert.equal(steps.at(-1).step,'verified');
  assert.equal(steps.at(-1).output,sha(bytes));
  const events=Object.fromEntries(steps.map(v=>[v.step,v]));
  const a=field==='Amount'?'417':field==='Approved'?'Off':'ROTATED 27';
  const b=field==='Amount'?'842':field==='Approved'?'Yes':'ROTATED 327';
  for(const phase of ['original','ui-undo','agent-undo','disk-control','undo-before-agent'])assert.equal(events[phase].value,a);
  for(const phase of ['ui-live','agent-live','ui-redo','agent-redo','reopen'])assert.equal(events[phase].value,b);
  const doc=open(name,bytes);
  const report={field,name,original,saved:sha(bytes)};
  try{
    const fields=ast=>Object.fromEntries(read(ast,{scope:'fields'}).items.map(x=>[x.name,x]));
    if(field==='rotate'){
      const run=ast=>read(ast,{scope:'text',page:1,lastPage:1}).items.find(v=>v.text.startsWith('ROTATED'));
      const control=events.original.detail.target;
      const current=run(doc.ast());
      for(const key of ['style','transform','fontSize','fontName','x','y'])assert.deepEqual(current[key],control[key]);
      assert.equal(current.text,b);
      assert.equal(current.sourceCodes[8].hex,'33');
      report.before=control;report.after=current;
      doc.apply({operation:'replaceText',pageNumber:1,target:current.editTarget,text:'ROTATED 427'});
      assert.equal(run(doc.ast()).text,'ROTATED 427');
      doc.undo();assert.equal(run(doc.ast()).text,b);
      doc.redo();assert.equal(run(doc.ast()).text,'ROTATED 427');
    }else{
      const active=fields(doc.ast());
      report.after=active;
      assert.equal(active[field].value,b);
      assert.equal(active.Amount.defaultValue,'417');
      if(field==='Amount'){
        doc.apply({operation:'resetForm',fieldNames:['Amount']});
        const value=()=>fields(doc.ast()).Amount.value;
        assert.equal(value(),'417');
        doc.undo();assert.equal(value(),'842');
        doc.redo();assert.equal(value(),'417');
        const reset=compile(doc.ast());
        write(join(out,'reset.pdf'),reset);
        report.reset=sha(reset);
        const cold=open(name,file(join(out,'reset.pdf')));
        try{
          const again=fields(cold.ast());
          assert.equal(again.Amount.value,'417');assert.equal(again.Amount.defaultValue,'417');
          assert.equal(again.Approved.value,'Off');
        }finally{cold.close()}
      }else{
        const value=()=>fields(doc.ast()).Amount.value;
        doc.apply({operation:'setFormFieldValue',fieldName:'Amount',value:'418'});
        assert.equal(value(),'418');doc.undo();assert.equal(value(),'417');doc.redo();assert.equal(value(),'418');
        assert.equal(fields(doc.ast()).Approved.value,'Yes');
      }
    }
  }finally{doc.close()}
  write(join(out,'revision.json'),JSON.stringify({build,report},null,2));
  execFileSync(verifier,[script,out,folder,fixtures,build],{stdio:'inherit',timeout:60000});
  assert.equal(sha(sample(name)),original);
});
