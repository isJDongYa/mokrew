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

const flattened=elements=>elements.flatMap(el=>[el,...flattened(el.children??[])]);
async function stations(b,deck,label){
  const items=flattened(deck.slides[2].elements);
  const line=items.find(item=>item.name==='Connection outside assembly');
  assert.ok(line);
  const refs=[line.startConnection,line.endConnection];
  const plotted=id=>b.canvas(3)+' [data-slide-text-object="slide:'+id+'"] > .office-slide-geometry';
  const targets=refs.map(ref=>{
    const item=items.find(n=>n.id===ref?.shapeId);
    const point=item?.geometry?.connections?.[ref.index];
    return point&&{x:point.x,y:point.y,selector:plotted(ref.shapeId)};
  });
  if(b.key==='P131'){
    assert.equal(line.id,'77');
    assert.deepEqual(refs.map(ref=>[ref.shapeId,ref.index]),[['72',1],['75',3]]);
    assert.ok(targets.every(Boolean),'both cross-group anchors must be mapped');
  }else assert.ok(targets.some(Boolean));
  const distances=await b.evaluate(`(()=>{
    const path=${b.ui(plotted(line.id)+' > path[d]')},m=path.getScreenCTM();
    return ${JSON.stringify(targets)}.map((p,i)=>{
      if(!p)return null;
      const station=document.querySelector(p.selector);
      const anchor=new DOMPoint(p.x,p.y).matrixTransform(station.getScreenCTM());
      const end=path.getPointAtLength(i*path.getTotalLength()).matrixTransform(m);
      return Math.hypot(anchor.x-end.x,anchor.y-end.y);
    });
  })()`);
  (b.run.endpoints??=[]).push({label,id:line.id,refs,distances});
  assert.equal(distances.length,targets.length);
  for(const [i,target] of targets.entries()){
    if(target)assert.ok(Number.isFinite(distances[i])&&distances[i]>=0&&distances[i]<1,label+' anchor '+i);
    else assert.equal(distances[i],null);
  }
}

export async function dragObjects(b){
  const {key,go,run,click,canvas,shape,initial,measure,frames,ui,evaluate,call,shown,status,ast,now,quick,
    frameReady,until,save,verifyDisk,reopen}=b;
  const cross=key==='P130'||key==='P131',id=cross?'79':'8',surface=canvas(3),owner=shape(3,id);
  await go(3);
  await click('.slide-status-tools:not([hidden]) button[aria-label="适应整页"]');await frames();
  const ids=initial.slides[2].elements.map(s=>s.id).sort();
  const get=deck=>deck.slides[2].elements.find(s=>s.id===id);
  const all=deck=>flattened(deck.slides[2].elements).map(({id,bounds,startConnection,endConnection})=>({id,bounds,startConnection,endConnection}));
  const selection=suffix=>evaluate('Array.from('+ui(surface)+'.querySelectorAll("[data-slide-shape]"+'+JSON.stringify(suffix)+'),e=>e.dataset.slideShape).sort()');
  const mouse=(type,at)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  async function gesture(label,from,to,check){
    await measure(label,async step=>{
      step.from=from;step.to=to;step.moves=[];
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...from});await mouse('mousePressed',from);
      for(let i=1;i<=10;i++){
        const t=now();
        await mouse('mouseMoved',{x:from.x+(to.x-from.x)*i/10,y:from.y+(to.y-from.y)*i/10});
        await evaluate('new Promise(r=>requestAnimationFrame(()=>r(true)))');
        step.moves.push(now()-t);
      }
      if(label==='marquee'){
        await shown('.office-slide-marquee');
        step.preview=await selection('[data-slide-marquee-candidate]');
      }
      step.release=now();await mouse('mouseReleased',to);await check(step);await frames();
    });
  }
  if(cross)await stations(b,initial,'author');
  const point=await evaluate(`(()=>{
    const node=${ui(owner)},r=node.getBoundingClientRect();
    for(let i=1;i<=16;i++)for(let j=1;j<=12;j++){
      const x=r.x+i*r.width/17,y=r.y+j*r.height/13;
      const hit=document.elementFromPoint(x,y);
      if(hit?.closest('[data-slide-shape]')===node&&!hit.closest('button,[data-slide-text-offset]'))return {x,y};
    }
    throw new Error('No group hit point for '+node.dataset.slideShape);
  })()`);
  const prior=await status();
  await gesture('drag',point,{x:point.x+14,y:point.y+9},async step=>{
    const v=await until(async()=>{const s=await status();return s.revision>prior.revision&&s},'native move',4000);
    step.accepted=now();await frameReady(3,v.revision);
  });
  const moved=await ast();
  assert.notDeepEqual(get(moved).bounds,get(initial).bounds);
  const verifySelection=async(label,expected)=>{
    const selected=await selection('.office-active-object');
    (run.dragSelections??=[]).push({label,selected});
    assert.deepEqual(selected,expected,label+' active objects');
  };
  await verifySelection('moved',[id]);
  if(cross)await stations(b,moved,'moved');
  const frame=await evaluate(`(()=>{
    const r=${ui(surface)}.getBoundingClientRect();
    for(const p of [-9,-3,2]){
      const x=r.left+p,y=r.top+p;
      const target=document.elementFromPoint(x,y);
      if(target?.closest('.office-slide-workspace')&&!target?.closest('[data-slide-shape],button,input'))
        return [{x,y},{x:r.right+28,y:r.bottom+25}];
    }
    throw new Error('No empty origin for marquee');
  })()`);
  await gesture('marquee',frame[0],frame[1],async step=>{
    step.selected=await selection('.office-active-object');
    assert.deepEqual(step.preview,ids);assert.deepEqual(step.selected,ids);
  });
  const check=async(label,button)=>{
    const before=await status();
    await measure(label,async step=>{
      await click(button);
      const current=await until(async()=>{const s=await status();return s.revision>before.revision&&s},label,4000);
      step.accepted=now();step.revision=current.revision;step.cursor=current.cursor;
      await frameReady(3,current.revision);
    });
  };
  await click('.office-slide-quick-tools button[aria-label="对齐对象"]');
  await check('align','[role=menuitem][aria-label="顶端对齐"]:not(:disabled)');
  const aligned=await ast();
  assert.notDeepEqual(all(aligned),all(moved));
  await verifySelection('align',ids);
  if(cross)await stations(b,aligned,'align');
  // Keep geometry and selection probes outside the original timing windows.
  const history=async(label,command,expected)=>{
    await check(label,quick(command));
    const actual=await ast();
    assert.deepEqual(all(actual),all(expected),label+' nested shapes and connector references');
    await verifySelection(label,ids);
    if(cross)await stations(b,actual,label);
  };
  await history('undo','撤销',moved);
  const saveAligned=process.env.MOKREW_UI_DRAG_SAVE_ALIGNED==='1';
  if(process.env.MOKREW_UI_DRAG_HISTORY==='1'||saveAligned){
    await history('redo','重做',aligned);
    await history('undoAgain','撤销',moved);
    run.checks.push('alignment redo and second undo restore selection, geometry and connector references');
  }
  if(saveAligned){
    run.dragSaveAligned=true;
    await history('redoToSave','重做',aligned);
  }
  await save('button');
  const stored=await verifyDisk(),reloaded=await reopen(null,3);
  const expected=saveAligned?aligned:moved;
  for(const deck of [stored,reloaded])assert.deepEqual(all(deck),all(expected));
  if(saveAligned){
    // Flattening alone cannot detect a descendant reparented in the same order.
    const hierarchy=elements=>elements.map(({id,children})=>({id,children:hierarchy(children??[])}));
    const tree=hierarchy(aligned.slides[2].elements);
    for(const deck of [stored,reloaded])assert.deepEqual(hierarchy(deck.slides[2].elements),tree);
    run.checks.push('final alignment redo persisted, including group ancestry, bounds and connector references');
  }
  if(cross)await stations(b,reloaded,'reopened');
  run.checks.push('group drag, marquee preview equals selection, align undo, all nested identities and endpoint mappings');
}
