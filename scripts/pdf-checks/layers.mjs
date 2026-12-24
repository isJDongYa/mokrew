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
import { writeFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { setup, save, sample, sha } from './support/runtime.mjs';

test('PDF-K-065 explicit layer selection retains read-only sources without changing screen, print or file',()=>setup(async ctx=>{
  const observations=[];
  for(const [name,page,enabled,disabled,scope] of [
    ['ast-verification/pdf-ast-screen-and-print-layers.pdf',1,'Print overlay',undefined,'text'],
    ['pdf-12-presentation-layers.pdf',2,'Green phase','Red phase','objects'],
    ['pdf-ui-118-hidden-visible-20261212-a9f3.pdf',1,'Hidden notes',undefined,'text'],
  ]) {
    const path=join(ctx.project,'case-'+page+'-'+scope+'-'+observations.length+'.pdf');
    writeFileSync(path,sample(name));
    const {id}=await ctx.send('document.open',{path,editor:true});
    await ctx.send('document.mode',{id,edit:true});
    const status=()=>ctx.send('document.status',{id});
    const start=await status();
    const before=await ctx.query(id,scope,{page});
    const groups=(await ctx.query(id,'layers')).items;
    const group=groups.find(g=>g.name===enabled);
    assert.equal(group.visible,false);
    const layerVisibility={[group.id]:true};
    const inspect=()=>ctx.query(id,scope,{page,layerVisibility});
    if(disabled) {
      const red=groups.find(g=>g.name===disabled);
      assert.ok(group.exclusiveWith.includes(red.id));
      await assert.rejects(inspect(),/互斥/);
      layerVisibility[red.id]=false;
    }
    if(enabled==='Print overlay') {
      assert.equal(group.printable,true);
      const required=groups.find(g=>g.locked);
      await assert.rejects(ctx.query(id,scope,{page,layerVisibility:{[required.id]:false}}),/锁定/);
    }
    await assert.rejects(ctx.query(id,scope,{page,layerVisibility,editHints:true}),/只读/);
    await assert.rejects(ctx.query(id,scope,{page,layerVisibility:{'ocg:9999:0':true}}),/不存在/);
    const temporary=await inspect();
    await assert.rejects(ctx.query(id,scope,{page,layerMode:'printable'}),/图层/);
    await assert.rejects(ctx.query(id,scope,{page,layerMode:'all',editHints:true}),/只读/);
    const all=await ctx.query(id,scope,{page,layerMode:'all',layerVisibility});
    const defaults=await ctx.query(id,scope,{page,layerMode:'all'});
    const entry=row=>[row.text,row.rect??row.x,row.type, (row.layerSources??row.item?.layerSources)?.map(c=>c.id)];
    for (const [full,projected] of [[all,temporary],[defaults,await ctx.query(id,scope,{page,layerMode:'visible'})]]) {
      assert.equal(full.snapshot,before.snapshot);
      assert.doesNotMatch(JSON.stringify(full.items),/"editTarget"|\beditTargets\b/);
      const present=full.items.filter(row=>row.layerProjection.visible);
      assert.deepEqual(present.map(entry),projected.items.map(entry));
      for(const row of full.items.filter(row=>!row.layerProjection.visible)) {
        assert.equal(row.layerProjection.reason,'optional-content');
        assert.ok((row.layerSources??row.item.layerSources).some(c=>c.id&&!c.visible));
      }
    }
    assert.deepEqual(defaults.items.map(entry),all.items.map(entry));
    assert.ok(defaults.items.some(row=>!row.layerProjection.visible));
    if(enabled==='Print overlay') {
      for (const [name,cond,now] of [['NEGATED GROUP','VE',false],['SINGLE GROUP','AllOn',true]]) {
        const row=all.items.find(r=>r.text===name);
        assert.equal(row.layerSources[0].policy,cond);
        assert.equal(row.layerProjection.visible,now);
        assert.equal(row.layerProjection.visibleByDefault,!now);
      }
    }
    save('all-'+observations.length,all.items.map(r=>[entry(r),r.layerProjection]));
    assert.equal(temporary.complete,true);
    assert.equal(temporary.snapshot,before.snapshot);
    assert.doesNotMatch(JSON.stringify(temporary.items),/"editTarget"|\beditTargets\b/);
    const hidden=temporary.items.filter(row=>row.layerProjection.visibleByDefault===false);
    assert.ok(hidden.length,JSON.stringify(temporary).slice(0,570));
    for(const row of hidden) {
      const original=row.astSelection??row.item.source;
      const node=await ctx.query(id,'node',{nodeId:original.nodeId});
      assert.equal(node.node.nodeId,original.nodeId);
      assert.deepEqual(row.layerProjection.visibility,layerVisibility);
      assert.equal(row.layerProjection.readOnly,true);
    }
    if(enabled==='Green phase') {
      assert.equal(hidden[0].type,'path');
      const original=await ctx.query(id,'objects',{page,layerVisibility:{[group.id]:false}});
      assert.notDeepEqual(hidden[0].rect,original.items[0].rect);
      assert.equal(original.items[0].layerProjection.visibleByDefault,true);
    } else {
      const term=enabled==='Print overlay'?'PRINT LAYER':'HIDDEN-118';
      assert.ok(hidden.some(r=>r.text===term && r.readOnly===true));
      assert.ok(!before.items.some(r=>r.text===term));
      assert.ok(temporary.items.some(r=>r.layerProjection.visibleByDefault));
    }
    assert.deepEqual(await ctx.query(id,scope,{page}),before);
    assert.deepEqual(await status(),start);
    assert.deepEqual(readFileSync(path),sample(name));
    observations.push({name,page,source:sha(sample(name)),groups,layerVisibility,scope,
      hidden:hidden.map(r=>({text:r.text,node:r.astSelection??r.item.source,rect:r.rect}))});
  }
  save('optional-content',observations);
}));
