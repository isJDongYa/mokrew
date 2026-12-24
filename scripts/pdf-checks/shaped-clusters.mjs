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
import { buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {syncBuiltinESMExports} from 'node:module';
import child from 'node:child_process';
import {source,targets,material} from '../pdf-core-shaping-inputs.mjs';

// Keep verification independent from the optional external proof and export
// programs. This process must complete without starting any process.
const attempts=[];
const methods=new Map();
const environment=new Map();
test.after(()=>{
  for (const [name,method] of methods) child[name]=method;
  for (const [name,value] of environment) process.env[name]=value;
  syncBuiltinESMExports();
});

for(const name of ['spawn','exec','execFile','execFileSync','execSync','spawnSync','fork']){
  methods.set(name,child[name]);
  child[name]=function(program){
    attempts.push([name,String(program).slice(0,60)]);
    throw Error('No subprocesses permitted in the native PDF test');
  };
}
syncBuiltinESMExports();
for(const name of ['MOKREW_MUTOOL','MOKREW_TEST_QPDF','MOKREW_REFERENCE_PDFJS','MOKREW_GS_WASM','MOKREW_VERAPDF_JAR']){
  if (process.env[name] !== undefined) environment.set(name,process.env[name]);
  delete process.env[name];
}
const {sample,engine,parse,read,out,save,sha,setup}=await import('./support/runtime.mjs');
const {raster}=await import('./support/raster.mjs');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const original=sample(source);
const inspect=ast=>read(ast,{scope:'text',page:1,glyphDetails:true}).items;
const edit=(row,text,data)=>({operation:'replaceTextWithFont',target:row.editTarget,pageNumber:1,start:0,end:row.text.length,
  replacement:{fontBase64:data.toString('base64'),text,fitOriginal:true}});
const describe=(rows,expected)=>{
  const [title,footer]=rows;
  assert.equal(rows.length,2);
  assert.equal(title.text,expected.text);
  assert.equal(title.actualText,expected.text);
  assert.equal(title.nativeText,expected.text);
  assert.equal(title.shaped,true);
  assert.deepEqual(title.actions,['replaceTextWithFont']);
  assert.deepEqual(title.legalOffsets,[0,expected.text.length]);
  assert.deepEqual(title.clusters.map(c=>[c.start,c.end]),expected.ranges);
  assert.equal(title.clusters.map(c=>c.text).join(''),expected.text);
  assert.equal(title.x,36);
  assert.equal(title.y,145);
  assert.equal(footer.text,'Unchanged footer');
  const origins=title.clusters.flatMap(c=>c.glyphs.map(g=>g.origin));
  const xs=origins.map(pt=>pt[0]);
  if(expected.key==='arabic'){
    assert.ok(xs[0]>xs[1]&&xs[1]>xs[2]&&xs[2]>xs[3]&&xs[3]>xs[4]);
    assert.ok(xs[5]<xs[6]&&xs[6]<xs[7]&&xs[7]<xs[4]);
  }
  return {text:title.text,width:title.width,clusters:title.clusters,footer:[footer.text,footer.x,footer.y]};
};
for(const t of targets)test('PDF-K-098 native positioned text with no helper programs '+t.key,async()=>{
  const data=material(t);
  const session=open(source,original);
  const initial=session.ast();
  const first=inspect(initial)[0];
  assert.equal(first.text,'LEFT RED TIDE RIGHT');
  const command=edit(first,t.text,data);
  assert.throws(()=>session.apply({...command,replacement:{...command.replacement,text:t.text+'\u202e'}}));
  assert.equal(session.ast(),initial);
  assert.equal(session.apply(command).changed,true);
  const committed=session.ast(),rows=inspect(committed);
  const result=describe(rows,t);
  assert.equal(inspect(initial)[0].text,first.text);
  const next=edit(rows[0],t.again,data);
  for(const denied of [command,{...next,start:1},{operation:'replaceText',pageNumber:1,target:rows[0].editTarget,text:'x'}]){
    assert.throws(()=>session.apply(denied));
    assert.equal(session.ast(),committed);
  }
  const picture=await raster(source,committed,1,2);
  session.undo();assert.equal(inspect(session.ast())[0].text,first.text);
  assert.ok(Buffer.from(session.serialize()).equals(original));
  session.redo();assert.deepEqual(describe(inspect(session.ast()),t),result);
  const file=join(out,t.key+'.pdf'),bytes=Buffer.from(session.serialize());
  assert.ok(bytes.subarray(0,original.length).equals(original));
  writeFileSync(file,bytes);writeFileSync(join(out,t.key+'.png'),picture);
  const reopened=open(file,readFileSync(file));
  assert.deepEqual(describe(inspect(reopened.ast()),t),result);
  assert.ok((await raster(file,reopened.ast(),1,2)).equals(picture));
  assert.equal(reopened.apply(edit(inspect(reopened.ast())[0],t.again,data)).changed,true);
  const twice=Buffer.from(reopened.serialize());
  assert.equal(inspect(parse(twice))[0].text,t.again);
  writeFileSync(join(out,t.key+'-again.pdf'),twice);
  save(t.key,{...result,original:sha(original),saved:sha(bytes),twice:sha(twice),picture:sha(picture),font:t.sha,version:t.version,
    denied:['stale','partial','direct'],undo:true,redo:true,subprocesses:attempts});
  assert.deepEqual(attempts,[]);
});

test('PDF-K-098 Agent and editor read the active AST before saving, bind each target to its revision',async()=>setup(async ctx=>{
  const {id,path}=await ctx.open(source);
  const evidence=[];
  const query=async()=>ctx.query(id,'text',{page:1,glyphDetails:true});
  for(const t of targets){
    const before=(await query()).items[0];
    const status=await ctx.send('document.status',{id});
    const request={id,revision:status.revision,edit:edit(before,t.text,material(t))};
    const reply=await ctx.tool('document_edit',request);
    const next=await query();
    describe(next.items,t);
    assert.equal(sha(readFileSync(path)),sha(original));
    await assert.rejects(ctx.tool('document_edit',request));
    await ctx.send('document.command',{id,direction:'undo'});
    assert.equal((await query()).items[0].text,before.text);
    await ctx.send('document.command',{id,direction:'redo'});
    describe((await query()).items,t);
    evidence.push({key:t.key,revision:next.revision,transaction:reply.pdfTransaction});
  }
  await ctx.send('document.save',{id});
  const bytes=readFileSync(path);
  writeFileSync(join(out,'agent.pdf'),bytes);
  describe(inspect(parse(bytes)),targets.at(-1));
  assert.deepEqual(attempts,[]);
  save('agent',{build:buildId(),evidence,sha:sha(bytes),subprocesses:attempts});
}));
