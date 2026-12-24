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
import test from 'node:test';
import {readFileSync,writeFileSync,rmSync} from 'node:fs';
import {join} from 'node:path';
import { canvas } from './support/raster.mjs';
const { createCanvas } = canvas;
import {sample,save,setup,sha} from './support/runtime.mjs';
import {fixture} from './support/commands.mjs';
import {ready,png,pixels} from './support/views.mjs';

async function importEdit(ctx,id,pageNumbers){
  const {revision}=await ctx.send('document.status',{id});
  return {operation:'importPages',pageNumbers,source:{id,revision,kind:'active'}};
}

test('PDF-KV2-009 preview preserves link dependencies and discloses duplicate field mappings',()=>setup(async ctx=>{
  await ready(ctx,9,async({view,q,apply,status,name,source,restored,saveAs})=>{
    const donor=fixture('H');
    const {id}=await ctx.open(donor);
    const routeTitle='First route';
    await ctx.send('document.pdfEdit',{id,revision:(await ctx.send('document.status',{id})).revision,
      edit:{operation:'addOutlineItem',pageNumber:1,title:routeTitle}});
    const initial=await status();
    const edit=await importEdit(ctx,id,[1,2]);
    const one={name:donor,edit};
    const preview=sources=>view('page-import-preview',{sources});
    await assert.rejects(preview([{...one,edit:{...edit,pageNumbers:[1]}}]),/引用了未选中/);
    const {pages,summaries,thumbnails}=await preview([one,one]);
    assert.deepEqual(pages.map(p=>[p.source,p.destination]),[[1,7],[2,8],[1,9],[2,10]]);
    const names=[['overlap','overlap (2)'],['next','next (2)']];
    assert.deepEqual(summaries.map(s=>[s.links,s.bookmarks,s.renamed]),[[1,1,[]],[1,1,names]]);
    const hashes=thumbnails.map(s=>png('KV2-009-'+s.destination,s.image));
    assert.equal(hashes.length,4);assert.deepEqual(hashes.slice(0,2),hashes.slice(2));
    assert.notEqual(hashes[0],hashes[1]);
    assert.deepEqual(await status(),initial);
    const inspect=async()=>({
      fields:(await q('fields')).items.map(f=>[f.name,f.widgets[0].pageNumber]),
      outlines:(await q('outline')).items.map(b=>[b.title,b.pageNumber]),
      pages:(await q('overview')).pageCount
    });
    const old=await inspect();
    const verify=async()=>{
      assert.deepEqual(await inspect(),{fields:[['overlap',7],['next',8],['overlap (2)',9],['next (2)',10]],
        outlines:old.outlines,pages:10});
      for(const page of [7,9]) {
        const links=(await q('annotations',{page})).items.map(n=>n.annotation).filter(a=>a.subtype==='Link');
        assert.deepEqual(links.map(a=>a.destination.pageNumber),[page+1]);
      }
    };
    await apply({operation:'batch',edits:[edit,edit]});
    assert.equal((await status()).cursor,initial.cursor+1);
    assert.equal((await ctx.query(id,'outline')).items[0].title,routeTitle);
    await ctx.send('document.discard',{id});
    await verify();
    await restored(async()=>assert.deepEqual(await inspect(),old),verify);
    const saved=await saveAs('KV2-009');await verify();
    save('KV2-009',{name,source,donor,donorHash:sha(sample(donor)),routeTitle,pages,summaries,hashes,saved,reopened:await inspect()});
  });
}));

test('PDF-KV3-008 active source is private, versioned, permission-bound and remapped exactly once',()=>setup(async ctx=>{
  await ready(ctx,9,async({view,q,apply,status,name,source,restored,saveAs})=>{
    const shared='pdf-84-shared-form-instance-resources.pdf';
    const donor=await ctx.open(shared);
    const locked=fixture(34);
    const limited=join(ctx.project,locked);writeFileSync(limited,sample(locked));
    const {id}=await ctx.send('document.open',{path:limited,password:'synthetic-reader-34',editor:true});
    const initial=await status();
    const edit=await importEdit(ctx,donor.id,[1]);
    await assert.rejects(view('pdf-import-source'),/仅供导入/);
    await assert.rejects(ctx.send('document.preview',{id:donor.id,view:'pdf-import-source'}),/仅供导入/);
    await assert.rejects(apply(await importEdit(ctx,id,[1])),/不允许|保护/);
    await assert.rejects(apply({...edit,source:{...edit.source,revision:edit.source.revision+1}}),/来源版本/);
    assert.deepEqual(await status(),initial);
    const forms=rows=>rows.items.filter(r=>r.type==='form').map(({item})=>({
      number:item.source.formObjectNumber,shape:[item.points,item.matrix,item.fill],
    }));
    const imported=forms(await ctx.query(donor.id,'objects',{page:1}));
    assert.equal(imported.length,4);
    const verify=async()=>{
      const after=forms(await q('objects',{page:7}));
      assert.deepEqual(after.map(o=>o.shape),imported.map(o=>o.shape));
      const aliases=rows=>rows.map(o=>rows.findIndex(v=>v.number===o.number));
      assert.deepEqual(aliases(after),aliases(imported));
      for(const objectNumber of new Set(after.map(o=>o.number))) {
        assert.ok(!imported.some(o=>o.number===objectNumber));
        const value=await q('object',{objectNumber,generationNumber:0});
        assert.equal(value.value.kind,'stream');
      }
      return after.map(o=>o.number);
    };
    await apply(edit);
    await ctx.send('document.discard',{id:donor.id});rmSync(donor.path);
    await verify();
    await restored(async()=>assert.equal((await q('overview')).pageCount,6),verify);
    const saved=await saveAs('KV3-008');
    save('KV3-008',{name,source,shared,donorHash:sha(sample(shared)),locked,lockedHash:sha(sample(locked)),
      imported:imported.map(o=>o.number),saved,reopened:await verify()});
  });
}));

test('PDF-KV2-011 private image drafts affect just one occurrence and release every resource',()=>setup(async ctx=>{
  await ready(ctx,57,async({view,q,status,name,source,path})=>{
    const inspect=async()=>(await q('objects',{page:1})).items.filter(o=>o.type==='image');
    const items=await inspect();
    assert.deepEqual(items.map(o=>o.rect),[[50,180,150,240],[250,180,350,240]]);
    const initial=await status();
    const resources=ctx.runtime.resources;
    const cache=()=>({count:resources.transientResources.size,bytes:resources.transientBytes,stored:sha(JSON.stringify(resources.snapshot()))});
    const before=cache();
    const paint=async (color,label)=>{
      const canvas=createCanvas(48,24),brush=canvas.getContext('2d');
      brush.fillStyle=color;brush.fillRect(0,0,48,24);
      const {item}=items[1];
      const edit={operation:'replaceImageOccurrence',pageNumber:1,imageName:item.name,target:item.editTarget,
        mimeType:'image/png',dataBase64:canvas.toBuffer('image/png').toString('base64')};
      const {image}=await view('image-replacement-preview',{edit,page:1});
      return {digest:png('KV2-011-'+label,image),raster:await pixels(image)};
    };
    const red=await paint('#ff0000','red'),green=await paint('#00ff00','green');
    assert.notEqual(red.digest,green.digest);
    const {width,height,data}=red.raster;
    const other=green.raster.data;
    let changed=0;
    const [x0,y0,x1,y1]=items[1].rect;
    for(let pos=0;pos<data.length;pos+=4){
      if(data[pos]===other[pos]&&data[pos+1]===other[pos+1]&&data[pos+2]===other[pos+2]&&data[pos+3]===other[pos+3])continue;
      const x=(pos/4%width+0.5)*520/width,y=370-(Math.floor(pos/4/width)+0.5)*370/height;
      assert.ok(x>=x0-1&&x<=x1+1&&y>=y0-1&&y<=y1+1,'changed pixel '+x+','+y);
      changed++;
    }
    assert.ok(changed>width*height*0.02);
    assert.deepEqual(await status(),initial);
    assert.deepEqual(cache(),before);
    assert.deepEqual(await inspect(),items);
    assert.equal(sha(readFileSync(path)),source);
    save('KV2-011',{name,source,hashes:[red.digest,green.digest],width,height,rects:items.map(o=>o.rect),changed,before,after:cache()});
  });
}));
