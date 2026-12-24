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
import test from 'node:test';
import assert from 'node:assert/strict';
import {chmodSync,copyFileSync,existsSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {out,save,setup,sha} from './support/runtime.mjs';
import {fixture} from './support/commands.mjs';

test('PDF-K-LOCAL-024 multiple output copies never rewrite similar body or unrelated marks',()=>setup(async ctx=>{
  const {project,open,send,tool,query}=ctx;
  const files=[];
  const body={operation:'appendText',pageNumber:1,text:'DRAFT',x:50,y:120,fontSize:17};
  const watermark={action:'add',groupId:'audit',text:'DRAFT'};
  const removal={...watermark,action:'remove'};
  const plan=(id,path,pages,revision,mark=watermark)=>({id,revision,copy:'pdf-watermark-copy',watermark:mark,path,pages,format:'pdf'});
  const saveAs=request=>send('document.save',request);
  for(const [name,pages] of [[fixture('A'),[1]],[fixture(9),[1,3,5]],[fixture(49),[1,3]]]){
    const {id,path}=await open(name);
    const source=sha(readFileSync(path));
    const status=()=>send('document.status',{id});
    const revision=(await status()).revision;
    const edits=[body,{...body,y:148,decoration:{role:'header',id:'audit'}},
      {...body,y:173,opacity:.45,decoration:{role:'watermark',id:'keep'}}];
    await tool('document_edit',{id,revision,edit:{operation:'batch',edits}});
    const before=await status();
    const target=join(project,'marked-'+name),request=plan(id,target,pages,before.revision);
    const inspect=await saveAs({...request,inspect:true});
    assert.deepEqual(inspect.written,pages);
    assert.ok(!existsSync(target));
    await assert.rejects(saveAs({...request,revision}),/已修改/u);
    await assert.rejects(saveAs({...request,path}),/独立/u);
    await assert.rejects(saveAs({...request,pages:[1,1]}),/页码/u);
    await assert.rejects(saveAs({...request,replaceVersion:'reviewed'}),/独立/u);
    await assert.rejects(send('document.preview',{id,view:'watermark-copy'}),/独立/u);
    assert.ok(!existsSync(target));
    const written=await saveAs(request);
    assert.deepEqual(written.written,pages);
    await assert.rejects(saveAs(request),/已存在/u);
    assert.deepEqual(await status(),before);
    assert.equal(sha(readFileSync(path)),source);
    assert.equal((await query(id,'page',{page:1})).decorations.length,2);
    const marked=await send('document.open',{path:target,editor:true});
    const check=async(doc,num)=>{
      const page=await query(doc,'page',{page:1});
      assert.deepEqual(page.decorations.map(t=>[t.decoration.role,t.decoration.id,t.text]),[
        ['header','audit','DRAFT'],['watermark','keep','DRAFT'],...(num?[['watermark','audit','DRAFT']]:[])]);
      const body=(await query(doc,'text',{page:1,order:'drawing',limit:100})).items;
      assert.equal(body.filter(t=>t.text==='DRAFT').length,3+num);
    };
    await check(marked.id,1);
    const removed=join(project,'removed-'+name);
    const pageCount=(await query(marked.id,'overview')).pageCount;
    const all=Array.from({length:pageCount},(_,i)=>i+1);
    const remove=plan(marked.id,removed,all,marked.revision,removal);
    const unmapped=await saveAs({...remove,watermark:{...removal,text:'OTHER'},inspect:true});
    assert.deepEqual(unmapped.written,[]);
    await assert.rejects(saveAs({...remove,watermark:{...removal,text:'OTHER'}}),/未写出/u);
    assert.ok(!existsSync(removed));
    const report=await saveAs(remove);
    assert.deepEqual(report.written,pages);
    assert.deepEqual(report.skipped,all.filter(n=>!pages.includes(n)));
    assert.equal(sha(readFileSync(target)),written.version);
    const final=await send('document.open',{path:removed,editor:true});
    await check(final.id,0);
    assert.equal(sha(readFileSync(path)),source);
    await send('document.command',{id,direction:'undo'});
    assert.deepEqual((await query(id,'page',{page:1})).decorations??[],[]);
    await send('document.command',{id,direction:'redo'});
    await check(id,0);
    for(const [name,doc] of [['marked-',target],['removed-',removed]])copyFileSync(doc,join(out,name+files.length+'.pdf'));
    files.push({name,source,pages,written,report,unmapped});
  }
  save('watermark-copies',files);
}));

test('Read-only source, missing group, changed source and new destination are never overwritten',()=>setup(async ctx=>{
  const {project,open,send}=ctx;
  const {id,path}=await open(fixture(9));
  const revision=(await send('document.status',{id})).revision;
  const bytes=readFileSync(path);
  const output=join(project,'out.pdf');
  const watermark={action:'add',groupId:'office',text:'保密'};
  const args={id,revision,path:output,copy:'pdf-watermark-copy',pages:[1,3],format:'pdf',watermark};
  const failures=[];
  const reject=async(op,re)=>await assert.rejects(send('document.save',op),e=>{
    failures.push(e.message);return re.test(e.message);
  });
  await reject({...args,watermark:{...watermark,action:'remove'}},/未写出/u);
  chmodSync(path,0o444);
  try{await reject(args,/只读/u)}finally{chmodSync(path,0o644)}
  assert.ok(!existsSync(output));
  await send('document.save',{...args,inspect:true});
  writeFileSync(path,Buffer.concat([bytes,Buffer.from('\n')]));
  await reject(args,/磁盘/u);
  assert.ok(!existsSync(output));
  writeFileSync(path,bytes);
  await send('document.save',{...args,inspect:true});
  writeFileSync(output,bytes);
  await reject(args,/已存在/u);
  assert.deepEqual(readFileSync(output),bytes);
  assert.deepEqual(readFileSync(path),bytes);
  save('watermark-rejections',{failures,source:sha(bytes)});
}));
