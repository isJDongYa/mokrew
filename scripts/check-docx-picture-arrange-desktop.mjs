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
import {createHash} from 'node:crypto';
import {readFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
import {arrangePictures,arrangementSource as name} from './docx-picture-arrangement-fixture.mjs';

export const fixtures=[name];
function controls(c){
  const evaluate=expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ? 'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr);
  return pictures({...c,evaluate});
}
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const frame=id=>'.document-body .office-page [data-word-picture="'+id+'"]';
const item=label=>'[role^=menuitem][aria-label="'+label+'"]';
const close=(a,b)=>assert.ok(Math.abs(a-b)<.003,a+' vs '+b);

export const checkPictureArrangement=c=>arrangement(c,'alignment');
export const checkPictureSizes=c=>arrangement(c,'sizes');
export const checkPictureReferences=c=>arrangement(c,'references');

async function arrangement(c,mode){
  const t=probe(c,name),d=controls(c);
  const file=join(c.project,name),disk=()=>hash(readFileSync(file)),events=[];
  const source=disk();
  t.prepare(arrangePictures);
  const input=disk(),initial=unzipSync(readFileSync(file));
  const report=()=>t.report('positions',{source,input,events});
  await t.open();
  const read=async()=>(await Promise.all(['1','2','3'].map(async id=>(await t.read({scope:'drawings',id})).item))).map(i=>({
    id:i.id,x:i.anchor.horizontal.offset,y:i.anchor.vertical.offset,w:i.width,h:i.height,
    lock:!!i.lockAspect,resource:i.resourceId,anchor:i.paragraphId,
  }));
  const observe=async(label)=>{
    await d.idle();
    const {revision,cursor,dirty}=await d.status(),onDisk=disk();
    const rows=await read();
    const paper=await c.evaluate(`[...document.querySelectorAll('.document-body .office-page [data-word-picture]')].map(p=>{
      const r=p.getBoundingClientRect(),page=p.closest('.office-page'),box=page.getBoundingClientRect(),u=page.offsetWidth/box.width*.75;
      return {id:p.dataset.wordPicture,x:(r.left-box.left)*u,y:(r.top-box.top)*u,w:r.width*u,h:r.height*u,
        picked:p.hasAttribute('data-word-group-selected')};
    })`);
    events.push({label,revision,cursor,dirty,onDisk,rows,paper});
    report();
    assert.equal(rows.length,3);
    for(const row of rows){
      const visible=paper.find(p=>p.id===row.id);
      for(const key of ['x','y','w','h'])assert.ok(Math.abs(row[key]-visible[key])<1.4,label+' '+JSON.stringify({row,visible}));
    }
    return rows;
  };
  const seed=await observe('input');
  assert.deepEqual(seed.map(i=>[i.x,i.y,i.w,i.h,i.lock]),[[70,87,115,46,true],[182,223,80,72,false],[366,378,130,60,true]]);
  const click=async(id,shift=false)=>{
    const selector=frame(id);
    await d.node(selector,'n.scrollIntoView({block:"center"})');
    const point=await c.mousePoint(selector);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...point,modifiers:shift?8:0,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await d.observe(selector+'[data-word-group-selected]');
  };
  const testCase=async(tag,label,order,validate,reference)=>{
    const prior=disk();
    const current=await read();
    if(JSON.stringify(current)!==JSON.stringify(seed)){
      await t.edit({kind:'document.batch',commands:seed.map(p=>({kind:'word.setImageProperties',drawingId:p.id,
        horizontalOffset:p.x,verticalOffset:p.y,width:p.w,height:p.h}))});
      await d.idle();
    }
    const menu=()=>d.tool(order.length===1?'图片对齐':'对象对齐');
    for(const [index,id] of order.entries()){
      await click(id,index>0);
      if(index===1 && tag==='154'){
        await menu();
        for(const op of ['横向分布','纵向分布'])await d.observe(item(op)+':disabled');
        await c.shot('two-pictures');
        await d.press('Escape','Escape',27);await d.idle();
      }
    }
    const start=await d.status();
    const before=await observe(tag+'-before');
    assert.deepEqual(before,seed);
    await menu();
    if(reference){
      const first=await c.evaluate(`[...document.querySelectorAll('[role^=menuitem]')].find(node=>node.ariaLabel?.startsWith('相对于'))?.ariaLabel`);
      assert.ok(first);
      if(first!==reference){
        await d.click(item(first));
        await d.observe(item(reference));
        await c.shot(tag+'-references');
        await d.click(item(reference));
        await menu();
      }
      await d.observe(item(reference));
    }
    await d.observe(item(label));
    await c.shot(tag+'-menu');
    await d.click(item(label));
    await c.until(async()=>(await d.status()).cursor===start.cursor+1,tag+' single transaction');
    const changed=await observe(tag+'-changed');
    validate(changed);
    for(let i=0;i<3;i++)for(const key of ['id','lock','resource','anchor'])assert.equal(changed[i][key],seed[i][key]);
    await c.shot(tag+'-edited');
    for(const [button,expected,k] of [['撤销',before,0],['重做',changed,1]]){
      await d.history(button);
      await c.until(async()=>(await d.status()).cursor===start.cursor+k,tag+' '+button);
      assert.deepEqual(await observe(tag+'-'+button),expected);
      assert.equal(disk(),prior);
    }
    await t.reopen();
    copyFileSync(file,join(c.savedChecklistSamples,tag+'.docx'));
    const archive=unzipSync(readFileSync(file));
    for(const path of Object.keys(initial).filter(k=>k.startsWith('word/media/')||k.endsWith('.rels')))assert.equal(hash(archive[path]),hash(initial[path]));
    assert.deepEqual(await observe(tag+'-reopened'),changed);
    await c.shot(tag+'-reopened');
    const edit='button.document-mode[aria-label="编辑"]';
    if(await d.node(edit,'!!n'))await d.click(edit);
    await d.idle();
  };
  const align=(axis,edge,expected)=>rows=>rows.forEach((row,i)=>{
    const other=axis==='x'?'y':'x';
    close(row[axis]+row[axis==='x'?'w':'h']*edge,expected);
    for(const key of [other,'w','h'])assert.equal(row[key],seed[i][key]);
  });
  if(mode==='alignment'){
    for(const [n,label,axis,edge,at] of [
      [148,'左对齐','x',0,70],[149,'水平居中','x',.5,283],[150,'右对齐','x',1,496],
      [151,'顶端对齐','y',0,87],[152,'垂直居中','y',.5,262.5],[153,'底端对齐','y',1,438],
    ])await testCase(String(n),label,[1,2,3],align(axis,edge,at),'相对于对象组');
    for(const [n,label,pos,size] of [['154','横向分布','x','w'],['155','纵向分布','y','h']]){
      await testCase(n,label,[1,2,3],([a,b,k])=>{
        assert.deepEqual([a,k],[seed[0],seed[2]]);
        close(b[pos]-a[pos]-a[size],k[pos]-b[pos]-b[size]);
        assert.deepEqual({...b,[pos]:seed[1][pos]},seed[1]);
      });
    }
  }else if(mode==='sizes'){
    const size=dimensions=>rows=>rows.forEach((row,i)=>{
      close(row.w,dimensions[i][0]);close(row.h,dimensions[i][1]);
      assert.deepEqual([row.x,row.y],[seed[i].x,seed[i].y]);
    });
    await testCase('156','等高',[1,2,3],size([[150,60],[80,60],[130,60]]));
    await testCase('157','等宽',[3,1,2],size([[80,32],[80,72],[80,60*80/130]]));
    await testCase('158','等尺寸',[1,2,3],size([[130,60],[130,60],[130,60]]));
  }else{
    await testCase('147last','左对齐',[1,3,2],align('x',0,182),'相对于后选对象');
    await testCase('147page','水平居中',[1,2,3],align('x',.5,306),'相对于页');
    await testCase('149page','水平居中',[1],rows=>{
      close(rows[0].x+rows[0].w/2,306);assert.equal(rows[0].y,87);assert.deepEqual(rows.slice(1),seed.slice(1));
    });
  }
  c.passed('DOCX picture '+mode);
}

export async function checkPictureGrid(c){
  const t=probe(c,name),d=controls(c);
  const file=join(c.project,name),events=[];
  t.prepare(arrangePictures);
  const initial=hash(readFileSync(file));
  await t.open();
  const image=async()=>(await t.read({scope:'drawings',id:'1'})).item;
  const initialState=await d.status(),first=await image();
  const observe=async(label)=>{
    const current=await image(),{revision,cursor,dirty}=await d.status();
    const grid=await c.evaluate(`(()=>{
      const page=document.querySelector('.document-body .office-page');
      const style=getComputedStyle(page);
      return {background:style.backgroundImage,spacing:style.backgroundSize,
        visible:!!page.closest('[data-word-screen-grid]')};
    })()`);
    events.push({label,current,revision,cursor,dirty,grid,hash:hash(readFileSync(file))});
    t.report('grid',{initial,events});
    return grid;
  };
  const menu=async label=>{
    await d.selected('1');await d.tool('图片对齐');await d.click(item(label));
  };
  const before=await observe('initial');
  assert.equal(before.visible,false);
  await menu('网格线');
  const grid=await observe('show');
  assert.equal(grid.visible,true);
  assert.ok(grid.background.includes('linear-gradient'));
  await c.shot('grid-visible');
  const print='.word-print-preview[open] .word-print-paper .office-page';
  await d.click('.document-ribbon:not([hidden]) .word-preview-button');await d.observe(print);
  const printed=await d.node(print,'getComputedStyle(n).backgroundImage');
  assert.ok(!printed.includes('linear-gradient'),printed);
  events.push({label:'print-preview',printed});
  await c.shot('grid-print-preview');
  await d.press('Escape','Escape',27);await c.until(()=>d.node(print,'!n'),'close print preview');
  const modal='dialog.word-settings[open]';
  for(const cancel of [true,false]){
    await menu('绘图网格…');
    await d.observe(modal);
    await d.fill('horizontal',18);await d.fill('vertical',24);
    await d.click(modal+' [name=snap]');
    await c.shot(cancel?'grid-cancel':'grid-accept');
    if(cancel)await d.press('Escape','Escape',27);
    else await d.click(modal+' button[type=submit]');
    await c.until(()=>d.node(modal,'!n'),'dismiss grid');
    const current=await observe(cancel?'cancel':'accept');
    if(cancel)assert.deepEqual(current,grid);
    else assert.equal(current.spacing,'24px 32px, 24px 32px');
    assert.deepEqual(await image(),first);
    assert.equal((await d.status()).revision,initialState.revision);
    assert.equal((await d.status()).dirty,initialState.dirty);
    assert.equal(hash(readFileSync(file)),initial);
  }
  await d.selected('1');
  const at=await c.mousePoint(frame('1')),end={x:at.x+52,y:at.y+36};
  const drag=(type,p)=>c.call('Input.dispatchMouseEvent',{type,button:'left',buttons:type==='mouseReleased'?0:1,...p,clickCount:1});
  await drag('mousePressed',at);await drag('mouseMoved',end);
  await d.observe('.word-floating-drag[data-word-snapped]');
  await c.shot('grid-snap-feedback');
  await drag('mouseReleased',end);
  await c.until(async()=>(await d.status()).cursor===initialState.cursor+1,'snap commits a single move');
  const moved=await image();
  assert.notDeepEqual(moved.anchor,first.anchor);
  const {horizontal,vertical}=moved.anchor;
  for(const [position,origin,pitch] of [[horizontal.offset,61.2,18],[vertical.offset,56.15,24]]){
    const index=(position-origin)/pitch;
    close(index,Math.round(index));
  }
  await observe('snapped');
  for(const [button,target] of [['撤销',first],['重做',moved]]){
    await d.history(button);
    await c.until(async()=>(await image()).anchor.horizontal.offset===target.anchor.horizontal.offset,button);
    assert.deepEqual((await image()).anchor,target.anchor);
    await observe(button);
  }
  await t.reopen();
  assert.deepEqual((await image()).anchor,moved.anchor);
  await observe('reopened');await c.shot('grid-reopened');
  c.passed('DOCX screen grid and snap');
}

export async function checkPictureLayers(c) {
  await installMemoryClipboard(c);
  const t=probe(c,name),d=controls(c);
  const file=join(c.project,name),events=[];
  const overlay=(xml)=>arrangePictures(xml)
    .replace('>'+182*12700+'</wp:posOffset>','>'+102*12700+'</wp:posOffset>')
    .replace('>'+223*12700+'</wp:posOffset>','>'+97*12700+'</wp:posOffset>')
    .replace('>'+366*12700+'</wp:posOffset>','>'+126*12700+'</wp:posOffset>')
    .replace('>'+378*12700+'</wp:posOffset>','>'+103*12700+'</wp:posOffset>');
  t.prepare(overlay);
  const initial=hash(readFileSync(file));
  await t.open();
  const state=async(label,expected)=>{
    const rows=await Promise.all(['1','2','3'].map(async id=>(await t.read({scope:'drawings',id})).item));
    const order=rows.slice().sort((a,b)=>a.anchor.relativeHeight-b.anchor.relativeHeight).map(i=>i.id).join('');
    const {revision,cursor,dirty}=await d.status();
    const paper=await c.until(async()=>{
      const hit=await c.evaluate(`(()=>{
        const all=[...document.querySelectorAll('.document-body [data-word-float-plane] [data-word-picture]')];
        const rects=all.map(e=>e.getBoundingClientRect());
        if(rects.length!==3)return;
        const x=(Math.max(...rects.map(r=>r.left))+Math.min(...rects.map(r=>r.right)))/2,
              y=(Math.max(...rects.map(r=>r.top))+Math.min(...rects.map(r=>r.bottom)))/2;
        return {order:all.map(el=>el.dataset.wordPicture).join(''),top:document.elementsFromPoint(x,y)
          .find(el=>el.matches('[data-word-picture]'))?.dataset.wordPicture};
      })()`);
      return hit?.order===order && hit.top===order.at(-1) && hit;
    },label+' stacking on paper '+order);
    events.push({label,revision,cursor,dirty,order,paper,rows,digest:hash(readFileSync(file))});
    t.report('layers',{initial,events});
    assert.equal(order,expected,label);
    assert.deepEqual(rows.map(i=>[i.anchor.horizontal.offset,i.anchor.vertical.offset]),[[70,87],[102,97],[126,103]]);
    return order;
  };
  let order=await state('initial','123');
  const select=async()=>{
    await d.observe('.document-body[data-word-paper-editor]');
    const point=await c.until(()=>d.node(frame(1),'(()=>{if(!n)return;const r=n.getBoundingClientRect();const x=r.x+17,y=r.y+19;return document.elementFromPoint(x,y)?.closest("[data-word-picture]")===n && {x,y}})()'),'left exposed area');
    await d.idle();
    for (const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await d.observe(frame(1)+'[data-selected]');
    await d.observe('.document-ribbon [data-office-tab=picture][aria-selected=true]');
    return point;
  };
  const right=async point=>{
    for (const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await d.observe(item('置于顶层'));
  };
  for(const [tag,label,expected,source] of [
    ['144step','上移一层','213','button'],['144front','置于顶层','231','menu'],
    ['145step','下移一层','213','button'],['145back','置于底层','123','menu'],
    ['080step','上移一层','213','arrow'],['081step','下移一层','123','arrow'],
    ['080','置于顶层','231','context'],['081','置于底层','123','context'],
  ]){
    const point=await select(),start=await d.status(),before=order;
    const options=label.includes('顶')||label.includes('上')?'上移选项':'下移选项';
    for(const [edge,disabled] of [['上移一层',before.endsWith('1')],['下移一层',before.startsWith('1')]])
      assert.equal(await d.node('.document-ribbon button[aria-label="'+edge+'"]','n.disabled'),disabled);
    if(source==='button')await d.tool(label);
    else{
      if(source==='menu')await d.tool(options);
      else{
        await right(point);
        for(const [edge,disabled]of [['置于顶层',before.endsWith('1')],['置于底层',before.startsWith('1')]])
          assert.equal(await d.node(item(edge),'n.disabled'),disabled);
        if(source==='arrow')await d.click(item(options));
      }
      await c.shot(tag+'-entry');
      await d.click(item(label));
    }
    await c.until(async()=>(await d.status()).cursor===start.cursor+1,tag+' one change');
    order=await state(tag,expected);
    await c.shot(tag+'-stack');
    for(const [action,k,stack] of [['撤销',0,before],['重做',1,expected]]){
      await d.history(action);
      await c.until(async()=>(await d.status()).cursor===start.cursor+k,action);
      await state(tag+'-'+action,stack);
    }
    await t.reopen();copyFileSync(file,join(c.savedChecklistSamples,tag+'.docx'));
    await state(tag+'-reopened',order);
    await c.shot(tag+'-reopened');
    const edit='button.document-mode[aria-label="编辑"]';
    if(await d.node(edit,'!!n'))await d.click(edit);
  }
  c.passed('DOCX picture stacking order, split menu and limits');
}
