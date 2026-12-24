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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import { verifier, fixtures, out, sample, save, setup, sha } from './support/runtime.mjs';
import {ready,png} from './support/views.mjs';

const file='pdf-49-canal-map-background-and-image-watermark.pdf';
const directory=fixtures;
const target=(pageNumber,groupId,nodeId)=>({operation:'removePageWatermark',pageNumber,groupId,nodeId});
const stamp=(pageNumber,id='audit',text='DRAFT',y=102)=>({operation:'appendText',pageNumber,x:70,y,text,fontSize:21,
  opacity:.44,color:[.76,.15,.04],rotationDegrees:27,decoration:{role:'watermark',id}});
const oracle=(path)=>JSON.parse(execFileSync(verifier,['-c',`
import json,pikepdf,pymupdf,sys,hashlib
with pikepdf.open(sys.argv[1],attempt_recovery=False) as f,pymupdf.open(sys.argv[1]) as doc:
 assert not f.check_pdf_syntax()
 out=[]
 for i,p in enumerate(f.pages):
  streams=p.Contents if isinstance(p.Contents,pikepdf.Array) else [p.Contents]
  marks=[]
  for s in streams:
   if '/MokrewDecoration' not in s: continue
   d=s.MokrewDecoration
   marks.append([str(d.Role),str(d.Group)])
   ops=[str(op)for args,op in pikepdf.parse_content_stream(s)]
   assert ops[0]=='BDC' and ops[-1]=='EMC'
  text=doc[i].get_text()
  pixmap=doc[i].get_pixmap()
  out.append(dict(marks=marks,draft=text.count('DRAFT'),chinese=text.count('保密'),
    pixels=hashlib.sha256(pixmap.samples).hexdigest()))
 print(json.dumps(out))
`,path],{encoding:'utf8'}));
test('PDF-K-LOCAL-024 selective watermark changes are bound to page, unique group and isolated marked stream',()=>setup(async ctx=>{
  let {id,path}=await ctx.open(file);
  const state=()=>ctx.send('document.status',{id});
  const q=(scope,params)=>ctx.query(id,scope,params);
  const preview=async(view,params)=>(await ctx.send('document.preview',{id,revision:(await state()).revision,view,...params})).content;
  const list=async()=>await preview('page-watermarks');
  const tx=async(edit,verify,label)=>{
    const original=await list(),start=sha(readFileSync(path));
    await ctx.tool('document_edit',{id,revision:(await state()).revision,edit});
    const staged=await list();
    await verify(staged);
    await ctx.send('document.command',{id,direction:'undo'});
    assert.deepEqual(await list(),original);
    await ctx.send('document.command',{id,direction:'redo'});
    assert.deepEqual(await list(),staged);
    await verify(staged);
    assert.equal(sha(readFileSync(path)),start);
    await ctx.send('document.save',{id,revision:(await state()).revision});
    await ctx.send('document.discard',{id});
    id=(await ctx.send('document.open',{path,editor:true})).id;
    await ctx.send('document.mode',{id,edit:true});
    await verify(await list());
    const bytes=readFileSync(path);
    writeFileSync(join(out,label+'.pdf'),bytes);
    return {sha:sha(bytes),targets:(await list()).targets,oracle:oracle(path)};
  };
  const source=sha(sample(file));
  assert.equal((await q('overview')).pageCount,3);
  assert.deepEqual((await list()).targets,[]);
  const edits=[1,2,3].flatMap(pageNumber=>[
    {operation:'appendText',pageNumber,x:80,y:251,text:'DRAFT',fontSize:15},
    {operation:'appendText',pageNumber,x:80,y:286,text:'DRAFT',fontSize:12,decoration:{role:'header',id:'audit'}},
    stamp(pageNumber),stamp(pageNumber,'other','DRAFT',148),stamp(pageNumber,'zh','保密',191)]);
  const verify=async(kept,targets)=>{
    assert.deepEqual(targets.ambiguous,[]);
    for(let page=1;page<=3;page++){
      const items=targets.targets.filter(row=>row.pageNumber===page);
      assert.deepEqual(items.map(r=>r.groupId),kept.includes(page)?['audit','other','zh']:['other','zh']);
      assert.equal(items.at(-1).text,'保密');
      const marks=(await q('page',{page})).decorations;
      assert.equal(marks.length,items.length+1);
      assert.equal(marks.filter(t=>t.decoration.role==='header'&&t.decoration.id==='audit'&&t.text==='DRAFT').length,1);
      const text=(await q('text',{page,order:'drawing',limit:100})).items;
      assert.equal(text.filter(t=>t.text==='DRAFT'&&t.fontSize===15).length,1);
    }
  };
  const first=await tx({operation:'batch',edits},t=>verify([1,2,3],t),'marked');
  const pick=n=>first.targets.find(t=>t.groupId==='audit'&&t.pageNumber===n).nodeId;
  const initial=await state();
  const rejected=[];
  for(const edit of [target(1,'absent',pick(1)),target(2,'audit',pick(1)),target(1,'other',pick(1)),
    target(1,'audit','stale'),{operation:'batch',edits:[target(1,'audit',pick(1)),target(3,'audit',pick(1))]}]){
    await assert.rejects(ctx.tool('document_edit',{id,revision:initial.revision,edit}),error=>{
      rejected.push(error.message);return /水印/u.test(error.message);
    });
    assert.deepEqual(await state(),initial);
    assert.deepEqual((await list()).targets,first.targets);
  }
  const draft=png('without-first',(await preview('page-decoration-draft',{page:1,edit:target(1,'audit',pick(1))})).image);
  assert.deepEqual(await state(),initial);
  const second=await tx({operation:'batch',edits:[1,3].map(page=>target(page,'audit',pick(page)))},t=>verify([2],t),'odd-removed');
  for(const [i,page] of first.oracle.entries()){
    assert.equal(page.draft,4);
    assert.equal(page.chinese,1);
    assert.equal(second.oracle[i].draft,i===1?4:3);
    assert.equal(second.oracle[i].chinese,1);
    assert.equal(page.pixels===second.oracle[i].pixels,i===1);
  }
  assert.equal(source,sha(sample(file)));
  save('K-LOCAL-024',{file,source,first,rejected,draft,second});
}));

test('Watermark outlines and Unicode survive first and last page preview, history and a cold reopen',()=>setup(async ctx=>{
  await ready(ctx,9,async({q,view,status,apply,restored,saveAs,name,source,path})=>{
    const before=await status(),labels=['保密','绝密','严禁复制','内部资料','合同2026第12批保密资料请勿复制'];
    const previews=[];
    for(const text of labels){
      for(const page of [1,6]){
        const edit=stamp(page,'secret',text);
        const result=await view('page-decoration-draft',{page,edit});
        previews.push({page,text,digest:png('preset-'+labels.indexOf(text)+'-'+page,result.image)});
      }
    }
    assert.equal(new Set(previews.map(row=>row.digest)).size,previews.length);
    assert.deepEqual(await status(),before);
    const marks=()=>view('page-watermarks');
    const markCheck=async()=>{
      const {targets}=await marks();
      assert.deepEqual(targets.map(t=>t.text),['保密','保密']);
      assert.deepEqual(targets.map(t=>t.pageNumber),[1,6]);
      for(const page of [1,6])assert.equal((await q('page',{page})).decorations.at(-1).text,'保密');
    };
    await apply({operation:'batch',edits:[1,6].map(n=>stamp(n,'secret','保密'))});
    await markCheck();
    await restored(async()=>assert.deepEqual((await marks()).targets,[]),markCheck);
    const output=await saveAs('unicode-marks');
    await markCheck();
    const checked=oracle(path);
    assert.deepEqual(checked.map(page=>page.chinese),[1,0,0,0,0,1]);
    const original=oracle(join(directory,name));
    for(const [index,page] of checked.entries())assert.equal(page.pixels!==original[index].pixels,[0,5].includes(index));
    save('unicode-marks',{name,source,previews,output,checked,original});
  });
}));

test('PDF-K-LOCAL-026 moving a page preserves scoped decoration replacements and same-text body runs',()=>setup(async ctx=>{
  await ready(ctx,48,async({status,apply,view,q,restored,saveAs,name,source})=>{
    const mark=(pageNumber,role,text)=>({operation:'appendText',pageNumber,text,fontSize:11,x:57,y:80,
      decoration:{role,id:'edition'}});
    const body={operation:'appendText',pageNumber:1,text:'8',fontSize:15,x:82,y:160};
    const batch=(...edits)=>apply({operation:'batch',edits});
    const targets=async role=>(await view('page-decorations',{role})).targets;
    const page=async number=>(await q('page',{page:number})).decorations?.map(d=>[d.decoration.role,d.text])??[];
    const text=async()=> (await view('workbench',{page:2})).pages[0].textItems.filter(i=>i.text==='8').map(i=>i.fontSize);
    const remove=async role=>({operation:'removePageDecoration',role,...(await targets(role)).find(i=>i.pageNumber===2)});
    await batch(body,mark(1,'page-number','8'),mark(1,'header','Old'),mark(1,'footer','8'),mark(2,'header','Other'));
    await apply({operation:'movePage',pageNumber:1,position:2});
    assert.deepEqual(await page(1),[['header','Other']]);
    await apply(mark(2,'header','New'));
    assert.deepEqual(await page(2),[['page-number','8'],['footer','8'],['header','New']]);
    await restored(async()=>assert.ok((await page(2)).some(([,t])=>t==='Old')),
      async()=>assert.ok((await page(2)).some(([,t])=>t==='New')));
    const number=await remove('page-number'),header=await remove('header');
    const start=await status();
    for(const edit of [{...header,role:'footer'},{...number,nodeId:'stale'},{...header,role:'body'}])
      await assert.rejects(apply(edit),/装饰/);
    await assert.rejects(batch(number,number),/第 2 项.*页面装饰/);
    assert.deepEqual(await status(),start);
    await batch(number,header);
    const check=async()=>{
      assert.deepEqual(await page(1),[['header','Other']]);
      assert.deepEqual(await page(2),[['footer','8']]);
      assert.deepEqual((await text()).sort(),[11,15]);
    };
    await check();
    await restored(async()=>assert.equal((await page(2)).length,3),check);
    const output=await saveAs('decorations');
    await check();
    save('decorations',{name,source,output,number,header,kept:await page(2)});
  });
}));
