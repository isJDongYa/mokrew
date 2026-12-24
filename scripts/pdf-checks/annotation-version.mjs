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
import {installed} from '../document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import test from 'node:test';

import {setup, parse, compile, engine, save, out, sha} from './support/runtime.mjs';
import {fixture} from './support/commands.mjs';

const {effectivePdfVersion}=await installed('document/dist/pdf/document/pdfVersion.js');
const {applyPdfDocumentAstMutation}=await engine('document/pdfDocumentAst');
const {pdfDict}=await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const describe=bytes=>{
  const {model}=parse(bytes);
  return {header:model.header.version,effective:effectivePdfVersion(model),
    catalog:model.resolve(model.catalog.entries.Version)?.value??null,digest:sha(bytes)};
};

test('FreeText BS and pending Redact versions survive edits, undo and real reopening',()=>setup(async ({project,open,send,query})=>{
  const evidence=[];
  for(const kind of ['FreeText','Redact'])for(const [name,header] of [['H','1.3'],['65','2.0']]){
    let {id,path}=await open(fixture(name));
    const initial=readFileSync(path);
    const status=()=>send('document.status',{id});
    const list=async()=> (await query(id,'annotations',{page:1})).items.map(x=>x.annotation);
    const target=async note=>(await list()).find(x=>x.subtype===kind && x.contents===note);
    const check=async (op,base)=>{
      const value=op+' '+kind;
      const old=await status();
      const prior=op==='update'?await target('add '+kind):undefined;
      if(op==='update')assert.ok(prior);
      const edit={operation:op+kind+'Annotation',pageNumber:1,text:value,
        ...(prior?{annotationId:prior.id}:{x:46,y:80,width:152,height:36}),
        ...(kind==='FreeText'?{borderStyle:'D',borderWidth:1.5}:{color:[1,0,0]})};
      await send('document.pdfEdit',{id,edit,revision:old.revision});
      const result=await target(value);
      assert.ok(result);
      if(kind==='FreeText')assert.equal(result.borderStyle.style,'D');
      if(prior)assert.equal(result.id,prior.id);
      assert.equal((await status()).cursor,old.cursor+1);
      await send('document.command',{id,direction:'undo'});
      assert.equal(await target(value),undefined);
      if(prior)assert.equal((await target(prior.contents))?.id,prior.id);
      await send('document.command',{id,direction:'redo'});
      assert.deepEqual((await target(value)).rect,result.rect);
      assert.deepEqual(readFileSync(path),base);
      await send('document.save',{id,revision:(await status()).revision});
      await send('document.discard',{id});
      const after=readFileSync(path),before=describe(base),report=describe(after);
      assert.equal(before.header,header);
      assert.equal(before.effective,header);
      assert.equal(report.header,header);
      assert.equal(report.effective,header==='1.3'?'1.7':header);
      if(header==='1.3')assert.equal(report.catalog,'1.7');
      else assert.equal(report.catalog,before.catalog);
      id=(await send('document.open',{path,editor:true})).id;
      assert.equal((await status()).dirty,false);
      const reopened=await target(value);
      assert.deepEqual(reopened.rect,result.rect);
      if(kind==='FreeText')assert.equal(reopened.borderStyle.style,'D');
      writeFileSync(join(out,[name,op,kind].join('-')+'.pdf'),after);
      evidence.push({name,op,kind,before,report,rect:reopened.rect,border:reopened.borderStyle});
      return after;
    };
    const added=await check('add',initial);
    await send('document.discard',{id});
    // Keep the object and its appearance. Simulate an older editor that did
    // not declare the version required by an annotation it retained.
    let updateInput=added;
    if(header==='1.3'){
      const ast=parse(added),{Version,...entries}=ast.model.catalog.entries;
      assert.ok(Version);
      const root=ast.model.xref.trailer.entries.Root;
      updateInput=compile(applyPdfDocumentAstMutation(ast,{objects:[{ref:root,value:pdfDict(entries)}]}));
    }
    path=join(project,'from-'+name+'-'+kind+'.pdf');
    writeFileSync(path,updateInput);
    id=(await send('document.open',{path,editor:true})).id;
    await send('document.mode',{id,edit:true});
    await check('update',updateInput);
    await send('document.discard',{id});
  }
  save('version-boundaries',evidence);
}));
