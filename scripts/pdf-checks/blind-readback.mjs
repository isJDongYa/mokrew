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
import { execFileSync, spawnSync } from 'node:child_process';
import { existsSync, lstatSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildId, installed, packageFile } from '../document-check.mjs';
import { compile, engine, parse, read, save, sha, verifier } from './support/runtime.mjs';
import { environmentBonds, raster } from './support/raster.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {decodePdfTextString:decode}=await installed('document/dist/pdf/syntax/pdfTextString.js');
const dir=realpathSync(process.env.MOKREW_PDF_CORPUS);
const manifest=readFileSync(join(dir,'manifest.json'));
const digest='824433d56d64038bf73a7fe276a24cedfccfe1a42c12a5b2f7574db9195c0a82';
assert.equal(sha(manifest),digest);
const {samples,policy}=JSON.parse(manifest);
const selected=samples.filter(s=>s.group==='unseen');
assert.equal(selected.length,26);

const name=s=>s.id.slice(0,16);
const here=fileURLToPath(import.meta.url);
const source=s=>join(dir,name(s),'source.pdf');
const selectedCase=process.argv[2];
async function measure(spec,out){
  const filename=name(spec),dest=join(out,filename);
  mkdirSync(dest);
  const bytes=readFileSync(source(spec));
  assert.equal(sha(bytes),spec.sha256);
  const result={key:filename,sha256:spec.sha256,source:spec.source,errors:{}};
  const flush=()=>writeFileSync(join(dest,'measure.json'),JSON.stringify(result));
  const stage=async(k,fn)=>{
    try{return await fn()}catch(e){
      // Messages can contain page text. Retain only the failure class.
      result.errors[k]={type:e.name??'error'};
    }finally{
      flush();
    }
  };
  // Opening a read-only AST and requesting an editor are different trials.
  const ast=await stage('open',()=>{
    const initial=parse(bytes);
    result.ending=initial.source.ending;
    result.pages=initial.pages.length;
    result.repair=Boolean(initial.source.pageTreeRepairs?.length||initial.source.crossReferenceRepairs?.length);
    result.open=result.pages===spec.pages && !result.repair;
    return initial;
  });
  if(!ast)return;
  await stage('extract',()=>{
    let offset=0,all=[];
    for(;;) {
      const r=read(ast,{scope:'text',page:1,order:'drawing',offset,limit:100},{environmentBonds});
      all.push(...r.items.map(v=>v.text));
      if(r.nextOffset===undefined)break;
      assert.ok(r.nextOffset>offset && r.nextOffset<100000);
      offset=r.nextOffset;
    }
    const raw=all.join('');
    writeFileSync(join(dest,'actual.txt'),raw);
    result.runs=all.length;
  });
  await stage('render',async()=>{
    const file=await raster(filename+'.pdf',ast,1,policy.scale);
    writeFileSync(join(dest,'actual.png'),file);
    result.rendered=sha(file);
  });
  const doc=await stage('authorizeEdit',()=>open(filename+'.pdf',bytes,{environmentBonds}));
  if(!doc) return;
  const editBase=doc.ast();
  const title='Document inspection '+filename.slice(0,8);
  await stage('edit',()=>{
    const status=doc.apply({operation:'setMetadata',values:{Title:title}});
    assert.equal(status.changed,true);
    const after=doc.ast();
    const get=a=>decode(a.model.resolve(a.model.resolve(a.model.trailer.entries.Info)?.entries?.Title));
    assert.equal(get(after),title);
    assert.deepEqual(after.pages.map(p=>p.pageRef),ast.pages.map(p=>p.pageRef));
    assert.equal(after.contentStreams.size,0);
    result.changed=status.changedNodeIds;
    result.versions=[ast.revision,after.revision];
    doc.undo();
    assert.equal(doc.ast(),editBase);
    doc.redo();
    assert.equal(doc.ast(),after);
    result.history=true;
    assert.equal(sha(compile(ast)),spec.sha256);
  });
  if(result.history && !result.errors.edit) await stage('save',()=>{
    const output=doc.serialize();
    assert.ok(output.subarray(0,bytes.length).equals(bytes));
    const path=join(dest,'saved.pdf');
    writeFileSync(path,output);
    result.written=sha(output);
    const fresh=parse(readFileSync(path));
    assert.equal(decode(fresh.model.resolve(fresh.model.resolve(fresh.model.trailer.entries.Info).entries.Title)),title);
    assert.equal(fresh.pages.length,spec.pages);
    result.reopened=true;
  });
  doc.close();
  assert.equal(sha(readFileSync(source(spec))),spec.sha256);
  flush();
}


if (selectedCase) {
  const spec=selected.find(s=>name(s)===selectedCase);
  assert.ok(spec?.controlled);
  const work=realpathSync(process.argv[3]);
  assert.equal(dirname(work),realpathSync(tmpdir()));
  assert.match(basename(work),/^pdf-readback-[a-zA-Z0-9]{6}$/);
  await measure(spec,work);
} else {
  const work=mkdtempSync(join(tmpdir(),'pdf-readback-'));
  try {
    const measures=[];
    assert.equal(new Set(selected.map(name)).size,26);
    for(const spec of selected){
      assert.equal(spec.controlled,true);
      const key=name(spec);
      assert.match(key,/^[0-9a-f]{16}$/);
      for (const part of ['source.pdf','expected.txt','expected.png']) {
        const file=join(dir,key,part);
        assert.equal(realpathSync(file),file);
        assert.ok(lstatSync(file).isFile());
      }
      const result=spawnSync(process.execPath,[here,key,work],{timeout:30000,killSignal:'SIGKILL'});
      const receipt=join(work,key,'measure.json');
      const row=existsSync(receipt)?JSON.parse(readFileSync(receipt)):{key,sha256:spec.sha256,source:spec.source};
      row.process=result.error?.code??result.signal??result.status;
      assert.equal(sha(readFileSync(source(spec))),spec.sha256);
      measures.push(row);
    }
    writeFileSync(join(work,'holdout.json'),JSON.stringify({manifest:digest,measures}));
    const check=fileURLToPath(new URL('./support/blind-readback.py',import.meta.url));
    const qpdf=process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
    execFileSync(verifier,[check,dir,work,qpdf],{timeout:120000,stdio:'pipe'});
    const report=JSON.parse(readFileSync(join(work,'checked.json')));
    assert.equal(report.rows.length,selected.length);
    save('checked',{...report,build:buildId()});
    console.log('Independent outcomes',JSON.stringify(report.metrics));
    assert.ok(report.rows.every(r=>r.sourceIntact && r.bytesValid && r.process===0));
  } finally {
    rmSync(work,{recursive:true,force:true});
  }
}
