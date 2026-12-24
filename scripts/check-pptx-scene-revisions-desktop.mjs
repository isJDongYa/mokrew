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
import {writeFileSync as write} from 'node:fs';
import {join} from 'node:path';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';

const trial=process.env.MOKREW_PPTX_417_EDIT;
const specs={
  move:['P417-8c10f25f','3','x',1051560,1305560,'左（pt）',['3','4','5']],
  rotate:['round2-6eee26ac0f8f','3','rotation',6,33,'角度（°）',['3','4','5','6','7']],
  width:['input-cb4f7920440a','2','width',7315200,5486400,'宽（pt）',['2']],
};
const [key,target,property,initial,changed,label,ids]=specs[trial];
export const sceneSamples=['arch07-'+key+'.pptx'];
const surface='.slide-surface[data-document-page="1"]:not([hidden])';
function measure(selector,ids){
  const paper=document.querySelector(selector);if(!paper)return;
  const view=paper.getBoundingClientRect();
  const shapes=[];
  for(const id of ids){
    const shape=paper.querySelector('[data-slide-text-object="slide:'+id+'"]');
    if(!shape)return;
    const box=shape.getBoundingClientRect(),css=getComputedStyle(shape);
    const center=[box.x+box.width/2-view.x,box.y+box.height/2-view.y];
    let linear=new DOMMatrix();
    for(let el=shape;el!==paper;el=el.parentElement){
      const tr=getComputedStyle(el).transform;
      if(tr!=='none')linear=new DOMMatrix(tr).multiply(linear);
    }
    const angle=t=>Math.atan2(t.b,t.a)*180/Math.PI;
    const local=css.transform==='none'?0:angle(new DOMMatrix(css.transform));
    const w=parseFloat(css.width),h=parseFloat(css.height);
    const corners=[[-1,-1],[1,-1],[1,1],[-1,1]].map(([x,y])=>{
      const u=linear.transformPoint({x:x*w/2,y:y*h/2,w:0});
      return [center[0]+u.x,center[1]+u.y];
    });
    const paths=[...shape.querySelectorAll('svg path')].map(p=>p.getAttribute('d')).filter(Boolean);
    shapes.push({id,w,h,local,absolute:angle(linear),center,corners,paths});
  }
  return {width:view.width,height:view.height,shapes};
}
export async function checkSceneRevisions(ctx){
  const {hit,ui,until,evaluate,valueOf,host,activeDocument,savedChecklistSamples}=ctx;
  const stages=[];
  const sample=()=>evaluate('('+measure.toString()+')('+JSON.stringify(surface)+','+JSON.stringify(ids)+')');
  const propertyValue=shape=>property==='rotation'?shape.rotation:shape.bounds[property];
  const side='.office-properties:not([hidden]) .office-slide-geometry-fields input[aria-label="'+label+'"]:enabled';
  const ribbon='.document-ribbon:not([hidden])';
  await checkSessionDesktop(ctx,{
    name:sceneSamples[0],surface,initial,changed,
    async show(expected){
      const id=await activeDocument();
      const native=host.runtime.tree.startById('mokrew.document.pptx').get(id).native;
      const ast=native.ast(),p=ast.presentation;
      const outer=p.slides[0].elements.find(s=>s.id===target);
      assert.equal(propertyValue(outer),expected);
      const page=p.slideSize??p.size;
      const revision=(await host.runtime.dispatch('document.status',{id})).astRevision;
      await until(()=>evaluate(ui(surface)+'?.dataset.astRevision==='+JSON.stringify(String(revision))),'current scene revision '+revision);
      const rendered=await until(sample,'projected shapes '+ids.join(','));
      const author=item=>({id:item.id,bounds:item.bounds,childBounds:item.childBounds,rotation:item.rotation,
        flipH:item.flipHorizontal,flipV:item.flipVertical,children:item.children?.map(author),geometry:trial==='width'?item.geometry:undefined});
      stages.push({revision,expected,page,object:author(outer),rendered});
      write(join(savedChecklistSamples,'geometry.json'),JSON.stringify(stages,null,2));
      console.log('rendered',trial,revision,expected,page,rendered.shapes.map(s=>[s.id,s.local]));
    },
    async query(read){
      const {content}=await read({pptx:{scope:'slide',page:1}});
      const slideId=content.pptx.slide.slideId;
      const reply=await read({pptx:{scope:'shape',slideId,shapeId:target,detail:true,snapshot:content.snapshot}});
      const shape=reply.content.pptx.shape;
      const children=[];
      for(const id of ids.slice(1)){
        const child=await read({pptx:{scope:'shape',slideId,shapeId:id,detail:true,snapshot:content.snapshot}});
        assert.equal(child.content.snapshot,content.snapshot);
        children.push(child.content.pptx.shape);
      }
      return {reply,value:propertyValue(shape),shape,children,slideId};
    },
    async manual(){
      await hit('select drawing',surface+' [data-slide-shape="'+target+'"]');
      if(!await evaluate('!!'+ui(side))){
        await hit('open view ribbon',ribbon+' [role=tab][aria-label="视图"]');
        await hit('open geometry pane',ribbon+' button[aria-label="属性窗格"]');
      }
      await until(()=>evaluate('!!'+ui(side)),'selected shape numeric property '+label);
      const units=property==='rotation'?1:12700;
      assert.ok(Math.abs(await evaluate('Number('+ui(side)+'.value)')-initial/units)<0.0001);
      await valueOf(side,String(changed/units));
    },
    agent({slideId}){return {kind:'presentation.setShapeTransform',slideId,shapeId:target,transformProperty:property,value:changed}},
    compare(a,b){assert.deepEqual(a.shape.bounds,b.shape.bounds);assert.deepEqual(a.children,b.children)},
  });
}
