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
import {unzipSync,zipSync,strToU8,strFromU8} from 'fflate';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

const layout=n=>'ppt/slideLayouts/slideLayout'+n+'.xml';
const address={slideId:'256',shapeId:'2'};
const update=(slideId,path)=>({kind:'presentation.setSlideLayout',slideId,layoutPartPath:path});
const reset=slideId=>({kind:'presentation.resetSlidePlaceholders',slideId});
const overflow=value=>({kind:'presentation.setTextBoxProperties',...address,properties:{overflow:value}});
export const designCases=Object.fromEntries(['PI-02','PI-03','PI-05'].map(name=>[name,['pptx-17-master-layout-design.pptx','Arrival checks']]));

// Only prepare the missing input variants. All changes after opening a sample
// go through the native Editor, including changes made before the first save.
export function prepareDesignInput(label,bytes){
  if(!['PI-02','PI-05'].includes(label))return bytes;
  const parts=unzipSync(bytes);
  function replace(i,pattern,token){
    const source=strFromU8(parts[layout(i)]);
    assert.ok(source.includes(pattern));
    parts[layout(i)]=strToU8(source.replace(pattern,token));
  }
  if(label==='PI-02')replace(3,'<p:ph type="body" idx="1"/>','<p:ph type="title"/>');
  else {
    replace(6,'<a:bodyPr/>','<a:bodyPr><a:normAutofit fontScale="80000" lnSpcReduction="10000"/></a:bodyPr>');
    replace(2,'<a:bodyPr/>','<a:bodyPr><a:spAutoFit/></a:bodyPr>');
  }
  return zipSync(parts);
}

export function prepareDesign(label,source){
  if(label==='PI-02'){
    const first=source.ast().presentation.slides[0];
    source.apply({kind:'presentation.duplicateSlideMaster',masterPartPath:first.master.partPath,name:'Peer master'});
    const design=source.ast().presentation;
    const other=design.layouts.find(l=>l.name===first.layout.name&&l.master?.partPath===design.masters.at(-1).partPath);
    assert.ok(other);
    source.apply(update('261',other.partPath));
    source.apply(reset('261'));
  }else if(label==='PI-03'){
    source.apply({kind:'presentation.setShapeText',slideId:'257',shapeId:'2',paragraphs:[{runs:[{text:''}]}]});
  }
}

export async function runDesign({ctx,read,edit,status,targets,label,record,changed}){
  const g=pptxGuideDesktopDriver(ctx);
  const session=ctx.host.runtime.tree.startById('mokrew.document.pptx').get(await ctx.activeDocument()).native;
  const query=async(scope,fields)=> (await read({pptx:{scope,...fields,detail:true}})).content;
  const inspect=async(stage,slideId='256')=>{
    const page=await query('slide',{slideId});
    const {snapshot}=page;
    const title=await query('shape',{slideId,shapeId:'2',snapshot});
    const shape=title.pptx.shape;
    const list=page.pptx.shapes.items;
    assert.equal(list.filter(t=>t.shapeId==='2').length,1);
    const layoutPartPath=title.pptx.slide.layout.partPath;
    const masterPartPath=title.pptx.slide.master.partPath;
    const design=(await query('master',{layoutPartPath,masterPartPath,snapshot})).pptx;
    const layoutShape=design.shapes.items.find(item=>item.shapeId===shape.placeholderSources.layout.shapeId);
    assert.ok(layoutShape);
    const report={slideId,masterPartPath,layoutPartPath,layoutShape,shape,ids:list.map(s=>s.shapeId),
      references:design.referencedBy.items.map(item=>item.slideId)};
    record(stage,{snapshot,...report});
    return report;
  };
  const undoRedo=async(action,check)=>{
    const before=await status();
    await action();
    await ctx.until(async()=>(await status()).cursor===before.cursor+1,'commit one authoring step');
    await g.painted();
    await check(true);
    for(const [name,delta] of [['撤销',0],['重做',1]]){
      await g.history(name);
      await ctx.until(async()=>(await status()).cursor===before.cursor+delta,name);
      await g.painted();
      await check(!!delta);
    }
  };
  const first=await inspect('first');
  if(label==='PI-02'){
    const other=await inspect('peer','261');
    assert.equal(first.layoutShape.name,other.layoutShape.name);
    assert.equal(first.layoutShape.placeholder.type,'title');
    assert.equal(other.layoutShape.placeholder.type,'title');
    assert.notEqual(first.masterPartPath,other.masterPartPath);
    assert.notEqual(first.layoutPartPath,other.layoutPartPath);
    assert.equal(first.shape.placeholderSources.layout.index,0);
    assert.equal(other.shape.placeholderSources.layout.index,0);
    const before=session.ast();
    const bounds={...first.shape.bounds,x:first.shape.bounds.x+213000};
    await undoRedo(()=>edit({kind:'presentation.setLayoutPlaceholder',layoutPartPath:first.layoutPartPath,shapeId:'2',bounds}),async applied=>{
      const live=await inspect('changed');
      assert.deepEqual(live.shape.bounds,applied?bounds:first.shape.bounds);
      assert.deepEqual(await inspect('independent','261'),other);
      assert.equal(session.ast().presentation.slides[5],before.presentation.slides[5]);
    });
    const blocked=await status(),root=session.ast();
    await assert.rejects(edit(update('256',layout(3))),e=>{
      record('ambiguous',{message:e.message,candidate:(/ambiguous/i.test(e.message))});
      return /ambiguous/i.test(e.message);
    });
    assert.equal(session.ast(),root);
    assert.equal((await status()).revision,blocked.revision);
    return async()=>{
      assert.deepEqual((await inspect('restored')).shape.bounds,bounds);
      assert.deepEqual(await inspect('peer-restored','261'),other);
    };
  }
  if(label==='PI-03'){
    const blank=await inspect('empty','257');
    assert.equal(blank.shape.text??'','');
    const moved=new Map();
    for(const row of [first,blank]){
      const bounds={...row.shape.bounds,x:row.shape.bounds.x+225000,width:row.shape.bounds.width-275000};
      moved.set(row.slideId,bounds);
      await edit({kind:'presentation.setShapeTransform',slideId:row.slideId,shapeId:'2',bounds});
      await edit(update(row.slideId,layout(2)));
      const assigned=await inspect('reassigned',row.slideId);
      assert.equal(assigned.shape.text??'',row.shape.text??'');
      assert.deepEqual(assigned.shape.bounds,bounds);
    }
    await g.painted();
    await g.tab('开始');
    await undoRedo(()=>g.tool('重置占位符位置'),async applied=>{
      const item=await inspect('reset');
      assert.equal(item.shape.text,changed);
      if(applied)assert.notDeepEqual(item.shape.bounds,moved.get('256'));
      else assert.deepEqual(item.shape.bounds,moved.get('256'));
    });
    await edit(reset('257'));
    const adjusted=await inspect('empty-after-reset','257');
    assert.notDeepEqual(adjusted.shape.bounds,moved.get('257'));
    assert.equal(adjusted.shape.text??'','');
    await g.painted();
    await ctx.hit('view empty title','.office-nav [data-slide-number="2"]');
    const selector='.document-body .slide-surface[data-document-page="2"]:not([hidden]) [data-slide-shape="2"] [data-slide-empty-text]';
    const prompt=await ctx.until(()=>ctx.evaluate(ctx.ui(selector)+'?.dataset.slideEmptyText'),'empty title hint');
    record('empty-title',{prompt});
    assert.equal(prompt,'单击填写占位文字');
    await ctx.shot('empty-placeholder');
    const titles=await inspect('populated');
    return async()=>{
      for(const row of [titles,adjusted]){
        const restored=await inspect('cold-layout',row.slideId);
        assert.deepEqual(restored.ids,row.ids);
        assert.equal(restored.shape.text??'',row.shape.text??'');
        assert.deepEqual(restored.shape.bounds,row.shape.bounds);
      }
    };
  }
  if(label==='PI-05'){
    const independent=session.ast().presentation.slides.at(-1);
    const measure=async(stage,owner,mode)=>{
      const before=await status();
      const {snapshot}=await query('shape',address);
      const rows=[];
      for(const target of targets){
        const result=await ctx.host.runtime.dispatch('document.preview',{id:await ctx.activeDocument(),view:'pptx-agent-ast',target,
          selector:{scope:'layout',...address,detail:true,snapshot}});
        const box=result.content.pptx.boxes.items.find(b=>b.shapeId===address.shapeId);
        rows.push({target,box});
      }
      const data=await inspect(stage);
      record('measured',{stage,rows});
      assert.equal(data.shape.placeholderSources.autofit,owner);
      for(const {box} of rows){
        assert.equal(box.fit,mode);
        if(mode==='text-autofit'){
          assert.equal(box.authoredFit.fontScale,80);
          assert.equal(box.authoredFit.lineSpaceReduction,10);
        }else{
          assert.equal(box.authoredFit.fontScale,undefined);
          assert.equal(box.authoredFit.lineSpaceReduction,undefined);
        }
      }
      assert.equal((await status()).revision,before.revision);
    };
    await measure('start','layout','text-autofit');
    await edit(overflow('none'));
    await measure('fixed','direct','none');
    await edit(update('256',layout(2)));
    await measure('other-layout','direct','none');
    await undoRedo(()=>edit(overflow(null)),active=>measure('clear',active?'layout':'direct',active?'shape-autofit':'none'));
    assert.equal(session.ast().presentation.slides.at(-1),independent);
    return ()=>measure('cold-inheritance','layout','shape-autofit');
  }
}
