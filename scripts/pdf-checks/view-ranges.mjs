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
import {join} from 'node:path';
import {out,sample,save,setup,sha} from './support/runtime.mjs';

import {stamp,ready,png,pixels} from './support/views.mjs';

test('Active views, page-scoped search, style sources and private text drafts',()=>setup(async ctx=>{
  await ready(ctx,9,async({q,view,status,apply,restored,saveAs,name,source})=>{
    const query='Native identity marker';
    const inspect=async label=>{
      const pages=(await q('overview')).pages;
      const all=await view('search',{query});
      assert.equal(all.matches.length,6);
      const shots=[];
      for(const {page,label:logical,pageId} of pages){
        const result=await view('search',{page,query});
        assert.equal(result.matches.length,1);
        assert.equal(result.matches[0].page,page);
        assert.equal(result.label,logical);
        assert.equal(result.pageId,pageId);
        assert.deepEqual(result.matches[0],all.matches.find(m=>m.page===page));
        const {image,...thumb}=await view('page-thumbnail',{page,source:'rendered'});
        assert.ok(thumb.width<=240 && thumb.height<=240);
        assert.equal(thumb.pageId,pageId);assert.equal(thumb.label,logical);
        assert.equal(result.revision,thumb.revision);
        shots.push({...thumb,png:png('KV1-005-'+label+'-'+page,image),text:result.matches[0].text});
      }
      return shots;
    };
    const original=await status(),initial=await inspect('before');
    const marker=(shots,index)=>shots[index].text.match(/marker P(\d)/)[1];
    assert.equal(marker(initial,5),'6');
    assert.equal(initial[5].label,'CAL-10');
    await assert.rejects(view('page-thumbnail',{page:7,source:'rendered'}),/页面/);
    await assert.rejects(view('search',{query,page:0}),/搜索页/);
    assert.deepEqual(await status(),original);
    const draft=page=>({operation:'setPageLabelRange',pageNumber:page,style:'D',prefix:'LIVE-',start:7});
    const previews=await Promise.allSettled([6,4,5].map((page,i)=>view('page-label-draft',{page,edit:draft(i===1?6:page)})));
    assert.deepEqual(previews.map(p=>p.status),['fulfilled','rejected','fulfilled']);
    assert.match(previews[1].reason.message,/起始页/);
    assert.deepEqual(previews[0].value.labels.map(o=>o.label),['LIVE-7']);
    assert.deepEqual(previews[2].value.labels.map(o=>o.label),['LIVE-7','LIVE-8']);
    assert.deepEqual(await status(),original);
    const labels=previews.map(p=>p.status==='fulfilled'?p.value.labels:p.reason.message);
    await apply({operation:'movePage',pageNumber:6,position:1});
    const active=await inspect('active');
    assert.equal(marker(active,0),'6');
    assert.equal(marker(active,5),'5');
    const identity=list=>list.map(t=>[t.pageId,t.png,t.text]);
    assert.deepEqual(identity(active),identity([initial[5],...initial.slice(0,5)]));
    const same=async (label,saved)=>assert.deepEqual(identity(await inspect(label)),identity(saved));
    await restored(()=>same('undo',initial),()=>same('redo',active));
    const output=await saveAs('KV1-005');
    await same('reopened',active);
    save('KV1-005',{name,source,output,initial,active,labels});
  });

  await ready(ctx,50,async({q,view,status,apply,restored,saveAs,name,source})=>{
    const inspect=async word=>{
      const direct=await q('text',{page:1});
      const screen=(await view('text',{pageNumbers:[1]})).pages[0];
      assert.equal(screen.text,direct.items.map(i=>i.text).join('\n'));
      assert.match(screen.text,new RegExp('UPPER '+word+' TIDE LOWER'));
      return screen;
    };
    const prior=await status(),initial=await inspect('RED');
    const target=(await q('text',{page:1})).items[1].editTarget;
    const command=(text,flow)=>({operation:'replaceText',pageNumber:1,target,flow,
      replacements:[{start:6,end:9,text}]});
    const invalid=command('SUPER LONG BLUE','preserve-position');
    const failures=[];
    for(const attempt of [()=>view('pdf-edit-plan',{edit:invalid}),()=>apply(invalid)]) {
      await assert.rejects(attempt(),e=>{assert.match(e.message,/范围 6–9.*可用.*pt/);failures.push(e.message);return true});
      assert.deepEqual(await status(),prior);
    }
    assert.equal(failures[0],failures[1]);
    const edit=command('BLUE','inline');
    const approved=await view('pdf-edit-plan',{edit});
    assert.equal(approved.canCompile,true);assert.deepEqual(await status(),prior);
    await apply(edit);
    const active=await inspect('BLUE');
    await restored(()=>inspect('RED'),()=>inspect('BLUE'));
    const output=await saveAs('KV1-016');
    assert.deepEqual(await inspect('BLUE'),active);
    save('KV1-016',{name,source,output,initial,active,failures,approved});
  });

  await ready(ctx,'A',async({q,view,status,apply,restored,saveAs,name,source})=>{
    const read=async()=> (await q('text',{page:1,glyphDetails:true,fontDiagnostics:true,order:'drawing'})).items;
    const before=await read(),initial=await status();
    const target=before[2].editTarget;
    const sheet=async()=> (await view('workbench',{page:1})).pages[0].textItems;
    const selected=(await view('search-matches',{page:1,query:'Plain BOLD Italic'}));
    assert.deepEqual(selected.matches.map(m=>m.range),[[1,0,3,6]]);
    const native=await sheet(),parts=[];
    for(const i of [1,2,3]){
      const r=native[i];
      assert.deepEqual([r.text,r.x,r.y,r.editTarget.nodeId],[before[i].text,before[i].x,before[i].y,before[i].editTarget.nodeId]);
      const edit={pageNumber:1,target:before[i].editTarget,start:0,end:before[i].text.length};
      const style=await view('text-style-source',{edit});
      parts.push({source:edit.target.nodeId,text:r.text,x:r.x,y:r.y,width:r.width,style});
    }
    assert.deepEqual(parts.map(p=>[p.style.size,p.style.bold,p.style.italic]),[[20,false,false],[23,true,false],[17,false,true]]);
    const draft=await view('inline-text-draft',{edit:{operation:'replaceText',target,pageNumber:1,text:'BOLu '}});
    assert.equal(draft.pages[0].textItems[2].text,'BOLu ');
    const shade=async color=>view('text-format-preview',{edit:{operation:'setTextStyle',pageNumber:1,target,start:0,end:2,style:{color}}});
    const first=await shade(parts[1].style.color),second=await shade([0,.2,.95]);
    const a=await pixels(first.image),b=await pixels(second.image);
    const diff={pixels:0,left:a.width,right:0};
    for(let i=0;i<a.data.length;i+=4){
      if(a.data[i]===b.data[i]&&a.data[i+1]===b.data[i+1]&&a.data[i+2]===b.data[i+2])continue;
      const x=(i/4%a.width)*draft.pages[0].width/a.width;
      diff.left=Math.min(diff.left,x);diff.right=Math.max(diff.right,x);diff.pixels++;
    }
    assert.ok(diff.pixels>0&&diff.left>=before[2].x-1&&diff.right<=before[2].glyphs[2].origin[0]+1,JSON.stringify(diff));
    png('KV2-016-before',first.image);png('KV2-016-preview',second.image);
    assert.deepEqual(await status(),initial);assert.deepEqual(await read(),before);
    const applyEdit={operation:'replaceText',pageNumber:1,target,text:'BOLD!'};
    const inspect=async word=>{
      const rows=await read(),visible=await sheet();
      assert.equal(rows[2].text,word);
      assert.equal(visible[2].text,word);
      assert.equal(visible[2].editTarget.nodeId,rows[2].editTarget.nodeId);
    };
    await apply(applyEdit);
    await inspect('BOLD!');
    assert.ok((await status()).dirty);
    await restored(()=>inspect('BOLD '),()=>inspect('BOLD!'));
    const output=await saveAs('KV1-004');
    await inspect('BOLD!');
    save('KV1-004',{name,source,output,initial:stamp(initial),selected,parts,draft:draft.pages[0].textItems.map(r=>r.text),diff});
  });

  await ready(ctx,'K108',async({view,q,status,name,source})=>{
    const before=await status();
    const target=(await q('text',{page:1})).items[1].editTarget;
    const plan=(width,height)=>view('text-block-layout',{edit:{operation:'reflowTextBlock',pageNumber:1,target,start:0,end:12,
      layout:{width,height,text:'WATCH REPORT\nARRIVAL',indent:0,align:'left',lineHeight:24}}});
    const wide=await plan(170,90),tight=await plan(114,38);
    assert.equal(wide.lines.length,2);assert.equal(wide.overflow,false);
    assert.equal(tight.overflow,true);assert.ok(tight.unfitted.length);
    assert.deepEqual(tight.lines.map(r=>[r.start,r.end,r.y+0]),[[0,6,0],[6,12,-24],[13,20,-48]]);
    assert.deepEqual(await status(),before);
    save('KV2-014',{name,source,target,wide,tight});
  });
}));
