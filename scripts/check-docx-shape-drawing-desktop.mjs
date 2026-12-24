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
import {copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';

export const book=['docx-01-operations-handbook.docx'];
export const guides=['docx-92-basin-shape-guides.docx'];
const paper='.document-body .office-page';
const frame=id=>paper+' [data-word-native-shape="'+id+'"]';
const tab=name=>'.document-ribbon:not([hidden]) [data-office-tab="'+name+'"]';
const picker='.document-body[data-word-place-text-box="word.insertShape"]';
const ghost='.word-text-box-placement[data-geometry]';
const group=label=>'.menu [role=menuitem][aria-label="'+label+'"]';
const preset=key=>'.menu [data-word-shape-preset="'+key+'"]';
const pathList=n=>Array.from(n.querySelectorAll('svg.word-native-shape-outline > path'),path=>path.getAttribute('d'));
const near=(x,y,t=.1)=>assert.ok(Math.abs(x-y)<=t,x+' expected '+y);
const categories={
  snip1Rect:'矩形和多边形',leftRightArrow:'箭头',bentArrow:'箭头',mathDivide:'括号和运算符',mathNotEqual:'括号和运算符',
  star5:'星与旗帜',ribbon:'星与旗帜',flowChartProcess:'流程图',flowChartDecision:'流程图',wedgeRectCallout:'标注',line:'线条与连接符',bentConnector3:'线条与连接符',curvedConnector3:'线条与连接符',
};
export async function session(c,key,name=book[0]){
  const t=probe(c,name),events=[];
  const evaluate=expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ?'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr);
  const d=pictures({...c,evaluate});
  copyFileSync(join(c.project,name),join(c.savedChecklistSamples,'input-'+name));
  await t.open();
  const note=(label,data)=>{
    console.log(label,JSON.stringify(data).slice(0,168));
    events.push({label,...data});t.report('placements',{name,key,events});
  };
  const draw=async id=>(await t.read({scope:'drawings',id})).item;
  const list=async()=>(await t.read({scope:'drawings',limit:60})).items.map(i=>i.id);
  const pages=await t.pages('original');
  const target=pages[0].items.find(p=>p.text.trim().length>2);
  await d.clickGlyph(paper+' p[data-paragraph="'+target.paragraphId+'"]',1);await d.idle();
  const wait=depth=>c.until(async()=>(await d.status()).cursor===depth,'drawing history '+depth);
  const history=async(label,depth)=>{await d.history(label);await wait(depth);await d.idle()};
  const point=async(type,pt,shift=false)=>{
    await c.call('Input.dispatchMouseEvent',{type,...pt,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1,modifiers:shift?8:0});
    await d.idle();
  };
  const bounds=selector=>d.node(selector,'n.getBoundingClientRect().toJSON()');
  const paths=selector=>d.node(selector,'('+pathList+')(n)');
  const select=async id=>{
    const locator=frame(id);
    await d.observe(locator);
    if(!await d.node(locator,'n.hasAttribute("data-selected")')){
      const svg=locator+' .word-native-shape-outline path';
      const p=await d.node(svg,`(()=>{
        n.scrollIntoView({block:'center',behavior:'instant'});
        const mid=n.getPointAtLength(n.getTotalLength()*.41).matrixTransform(n.getScreenCTM());
        return {x:mid.x,y:mid.y};
      })()`);
      await point('mousePressed',p);await point('mouseReleased',p);
    }
    await d.observe(locator+'[data-selected]');
    return locator;
  };
  const invoke=async(geometry,arrow,repeat)=>{
    if(!await d.node(tab('insert'),'n.ariaSelected==="true"'))await d.click(tab('insert'));
    await d.tool(repeat?'连续绘制形状':'插入形状');
    await d.observe(preset('ellipse')+' svg path');
    const category=categories[geometry];
    if(category){
      const title=group(category);
      await d.node(title,'n.scrollIntoView({block:"nearest",behavior:"instant"})');await d.idle();
      await d.click(title);
    }
    const tile=arrow?'.menu [data-word-line-arrow]':preset(geometry);
    await d.observe(tile+' svg path');
    await d.node(tile,'n.scrollIntoView({block:"nearest",behavior:"instant"})');await d.idle();
    await d.click(tile);await d.observe(picker);
  };
  const place=async(geometry,index,options={})=>{
    const {shift=false,cancel=false,click=false,arrow=false,repeat=false,armed=false}=options;
    const label=geometry+'-'+index+(cancel?'-cancel':'')+(repeat?'-repeat':'');
    const depth=(await d.status()).cursor;
    const ids=await list();
    if(!armed)await invoke(geometry,arrow,repeat);
    await d.node(paper,'n.scrollIntoView({block:"start",behavior:"instant"})');await d.idle();
    const page=await bounds(paper);
    const start={x:Math.round(page.x+120+(index%2)*305),y:Math.round(page.y+226+Math.floor(index/2)*215)};
    const end=click?start:{x:start.x+172,y:start.y+116};
    await point('mousePressed',start,shift);
    let preview;
    if(!click){
      await point('mouseMoved',end,shift);await d.observe(ghost+' svg path');
      preview={box:await bounds(ghost),paths:await paths(ghost)};
      note(label+'-preview',{start,end,shift,preview});await c.shot(key+'-'+label+'-preview');
    }
    if(cancel)await d.press('Escape','Escape',27);
    await point('mouseReleased',end,shift);
    await c.until(()=>d.node(ghost,'!n'),'clear placement preview');
    if(!repeat||cancel)await c.until(()=>d.node(picker,'!n'),'exit placement');
    if(cancel){
      assert.deepEqual(await list(),ids);await wait(depth);return;
    }
    await wait(depth+1);
    const inserted=(await list()).filter(id=>!ids.includes(id));
    assert.equal(inserted.length,1);
    const id=inserted[0],shape=await draw(id);
    if(repeat)await d.observe(picker+'[data-word-repeat-shape="'+geometry+'"]');
    const locator=repeat?frame(id):await select(id);
    await d.observe(locator);
    const box=await bounds(locator),actual=await paths(locator);
    note(label+'-insert',{id,geometry,box,shape,actual});
    assert.equal(shape.geometry,geometry);assert.equal(shape.placement,'floating');
    near(shape.horizontalOffset,(start.x-page.x)*.75);near(shape.verticalOffset,(start.y-page.y)*.75);
    if(preview){
      near(box.width,preview.box.width);near(box.height,preview.box.height);
      assert.deepEqual(actual,preview.paths);
    }
    if(shift)near(box.width,box.height);
    await c.shot(key+'-'+label+'-insert');
    return {id,shape,box,actual};
  };
  return {d,t,note,draw,list,wait,history,paths,bounds,place,select};
}

async function pair(c,key,names,code){
  const {d,t,note,draw,wait,history,paths,bounds,place,select}=await session(c,key);
  const want=[];
  const change=async(id,stage,work,check)=>{
    const depth=(await d.status()).cursor,before=await draw(id);
    await work();await wait(depth+1);await d.idle();
    const after=await draw(id);
    note(stage,{before,after});
    assert.notDeepEqual(after,before);check(before,after);
    await c.shot(key+'-'+stage);
    await history('撤销',depth);assert.deepEqual(await draw(id),before);
    await history('重做',depth+1);assert.deepEqual(await draw(id),after);
    return after;
  };
  for(const [i,name] of names.entries()){
    const {id,shape,box}=await place(name,i,{shift:key==='basic'&&i>1});
    if(key==='basic'){
      near(shape.width,129);near(shape.height,i>1?129:87);
      assert.ok(/^#[a-f0-9]{6}$/i.test(shape.fill));
      if(!i){
        const depth=(await d.status()).cursor;
        await history('撤销',depth-1);await history('重做',depth);assert.deepEqual(await draw(id),shape);
      }
    }else{
      const hit=await select(id);
      const resize=hit+' [data-word-resize="1,0"]';
      await d.observe(resize);
      await change(id,'resize-'+name,()=>d.drag(resize,36,0),(prior,now)=>{
        near(now.width,prior.width+27,.6);near(now.height,prior.height,.6);
        assert.equal(now.geometry,prior.geometry);
        assert.notDeepEqual(now.geometryDetail.paths,prior.geometryDetail.paths);
      });
      if(key==='math'){
        await select(id);
        if(await d.node(tab('word-shapes'),'!!n&&n.ariaSelected!=="true"'))await d.click(tab('word-shapes'));
        const fill='.document-ribbon:not([hidden]) input[aria-label="形状填充"]';
        const color=i?'#087555':'#973451';
        await change(id,'paint-'+name,()=>d.change(fill,color),(prior,now)=>{
          assert.equal(now.fill,color);assert.deepEqual(now.geometryDetail,prior.geometryDetail);
        });
        assert.equal(await d.node('.word-equation-editor','!!n'),false);
      }else if(key!=='arrows'){
        await select(id);
        const handle=frame(id)+' [data-word-shape-adjustment="0"]';
        await d.observe(handle);
        const delta=name==='star5'?[0,-12]:name==='ribbon'?[0,10]:[12,8];
        await change(id,'adjust-'+name,()=>d.drag(handle,...delta),(prior,now)=>{
          assert.equal(now.geometry,prior.geometry);
          assert.notDeepEqual(now.geometryDetail.adjustments,prior.geometryDetail.adjustments);
          assert.notDeepEqual(now.geometryDetail.paths,prior.geometryDetail.paths);
          near(now.width,prior.width);near(now.height,prior.height);
        });
      }
    }
    const current=await draw(id);
    const points=await paths(frame(id));
    if(name==='star5')assert.equal((points[0].match(/L/g)||[]).length,9);
    assert.deepEqual(points,current.geometryDetail.paths.map(p=>p.d));
    note(name+'-'+i+'-final',{id,shape:current,points,box:await bounds(frame(id)),placed:box});
    want.push({id,shape:current,points});
  }
  await t.reopen();
  for(const {id,shape,points} of want){
    const cold=await draw(id);assert.deepEqual(cold,shape);
    await d.observe(frame(id));assert.deepEqual(await paths(frame(id)),points);
    note('reopened-'+id,{cold});
  }
  await c.shot(key+'-reopened');
  c.passed(code);
}

export const basicShapes=c=>pair(c,'basic',['triangle','ellipse','triangle','ellipse'],'UI-I068');
export const shapeCorners=c=>pair(c,'corners',['roundRect','snip1Rect'],'UI-I067');
export const shapeArrows=c=>pair(c,'arrows',['leftRightArrow','bentArrow'],'UI-I069');
export const shapeMath=c=>pair(c,'math',['mathDivide','mathNotEqual'],'UI-I070');
export const shapeStars=c=>pair(c,'stars',['star5','ribbon'],'UI-I072');

async function captions(c,callout) {
  const key=callout?'callout':'flowchart';
  const {d,t,note,draw,wait,history,place,select,bounds,paths}=await session(c,key);
  const items=callout?[['wedgeRectCallout','观测点']]:[['flowChartProcess','检查'],['flowChartDecision','合格']];
  const expected=[];
  const caption=id=>frame(id)+' .word-native-shape-label';
  const field='.form-popover form input[aria-label="文字"]';
  for(const [index,[name,value]] of items.entries()){
    const {id,shape}=await place(name,index);
    assert.ok(shape.canEditShapeText);
    const set=async(text,original)=>{
      let depth=(await d.status()).cursor;
      const before=await draw(id);
      await select(id);
      if(await d.node(tab('word-shapes'),'!!n&&n.ariaSelected!=="true"'))await d.click(tab('word-shapes'));
      await d.tool('形状文字');await d.observe(field);
      assert.equal(await d.node(field,'n.value'),original);
      await d.node(field,'(n.focus(),n.select())');
      await c.call('Input.insertText',{text});
      await d.click('.form-popover form button[type=submit]');
      await wait(depth+1);await d.idle();
      const after=await draw(id);
      note(name+'-label',{id,value:text,after});
      assert.equal(after.text,text);assert.equal(after.drawingKind,'shape');
      assert.deepEqual(after.geometryDetail,before.geometryDetail);
      await d.observe(caption(id));
      assert.equal(await d.node(caption(id),'n.textContent'),text);
      const format=after.shapeLabel.paragraphFormat;
      assert.equal(format.lineRule,'exact');
      near(await d.node(caption(id),'parseFloat(getComputedStyle(n).lineHeight)*.75'),format.lineSpacing,.02);
      if(original)assert.deepEqual(format,before.shapeLabel.paragraphFormat);
      if(text===overflow){
        await d.observe(frame(id)+'[data-word-box-overflow]');
        assert.match(await d.node(frame(id),'n.title'),/文字溢出/u);
        assert.ok(await d.node(caption(id),'n.scrollHeight>n.clientHeight+1'));
      }else{
        assert.ok(await d.node(caption(id),'n.scrollHeight<=n.clientHeight+1'));
        assert.ok(!await d.node(frame(id),'n.hasAttribute("data-word-box-overflow")'));
      }
      await history('撤销',depth);assert.deepEqual(await draw(id),before);
      await history('重做',depth+1);assert.deepEqual(await draw(id),after);
    };
    const overflow='请逐项核对'.repeat(8);
    const initial=callout?'位置':name==='flowChartDecision'?overflow:'';
    if(initial)await set(initial,'');
    await set(value,initial);
    const depth=(await d.status()).cursor;
    const locator=await select(id),before=await draw(id);
    const label=await bounds(caption(id));
    await c.shot(key+'-'+name+'-before');
    const move=callout?[27,14]:[42,23];
    const target=locator+(callout?' [data-word-shape-adjustment="0"]':' .word-native-shape-outline path');
    await d.observe(target);
    await d.drag(target,...move);
    await wait(depth+1);await d.idle();
    const after=await draw(id),moved=await bounds(caption(id));
    note(name+'-moved',{before,after,label,moved});
    assert.equal(after.text,value);assert.equal(after.geometry,name);
    assert.deepEqual(after.shapeLabel,before.shapeLabel);
    near(moved.width,label.width);near(moved.height,label.height);
    if(callout){
      near(moved.left,label.left);near(moved.top,label.top);
      assert.notDeepEqual(before.geometryDetail.adjustments,after.geometryDetail.adjustments);
      const p=before.geometryDetail.handles[0],q=after.geometryDetail.handles[0];
      near((q.x-p.x)/9525,move[0],1);near((q.y-p.y)/9525,move[1],1);
    }else{
      near(moved.left-label.left,move[0],1);near(moved.top-label.top,move[1],1);
      near(after.horizontalOffset-before.horizontalOffset,move[0]*.75,.6);
      near(after.verticalOffset-before.verticalOffset,move[1]*.75,.6);
    }
    await c.shot(key+'-'+name+'-after');
    await history('撤销',depth);assert.deepEqual(await draw(id),before);
    await history('重做',depth+1);assert.deepEqual(await draw(id),after);
    expected.push([id,after]);
  }
  await t.reopen();
  for(const [id,shape] of expected){
    const cold=await draw(id);assert.deepEqual(cold,shape);
    await d.observe(caption(id));
    assert.equal(await d.node(caption(id),'n.textContent'),shape.text);
    assert.deepEqual(await paths(frame(id)),shape.geometryDetail.paths.map(p=>p.d));
    note('reopened-'+id,{cold});
  }
  await c.shot(key+'-reopened');
  c.passed(callout?'UI-I073':'UI-I071');
}

export const shapeFlowchart=c=>captions(c,false);
export const shapeCallout=c=>captions(c,true);

export async function shapeLines(c){
  const {t,d,draw,place,note,wait,history,select}=await session(c,'lines');
  const endpoints=id=>d.node(frame(id)+' .word-native-shape-outline > path',`(()=>{
    const matrix=n.getScreenCTM();
    const ends=[0,n.getTotalLength()].map(i=>n.getPointAtLength(i).matrixTransform(matrix)).map(p=>[p.x,p.y]);
    return {d:n.getAttribute('d'),ends,arrow:n.hasAttribute('marker-end')};
  })()`);
  const expected=[];
  for(const [i,geometry] of ['line','line','bentConnector3','curvedConnector3'].entries()){
    const arrow=i===1;
    const {id,shape}=await place(geometry,i,{arrow});
    const locator=await select(id);
    const end=i===2?'start':'end';
    const grip=locator+' [data-word-line-end="'+end+'"]';
    await d.observe(grip);
    const prior=await endpoints(id),depth=(await d.status()).cursor;
    assert.equal(prior.arrow,arrow);
    const move=arrow?[-202,-18]:i===2?[-38,12]:[28,-20];
    await d.drag(grip,...move);
    await wait(depth+1);await d.idle();
    const after=await draw(id),visible=await endpoints(id);
    note('endpoint-'+i,{shape,prior,after,visible,move});
    assert.equal(after.geometry,geometry);
    assert.equal(visible.arrow,arrow);
    assert.equal(after.tailEnd?.type,arrow?'triangle':undefined);
    assert.equal(Boolean(after.flipH),arrow);
    for(const [j,p] of prior.ends.entries()){
      const delta=(end==='end')===Boolean(j)?move:[0,0];
      near(visible.ends[j][0]-p[0],delta[0],.8);
      near(visible.ends[j][1]-p[1],delta[1],.8);
    }
    if(i===2)assert.equal(visible.d.match(/L/g)?.length,3);
    if(i===3)assert.ok(visible.d.includes('C'));
    await c.shot('lines-endpoint-'+i);
    await history('撤销',depth);assert.deepEqual(await draw(id),shape);
    await history('重做',depth+1);assert.deepEqual(await draw(id),after);
    expected.push([id,after,visible]);
  }
  await place('line',0,{cancel:true});
  await t.reopen();
  for(const [id,after,visible] of expected){
    assert.deepEqual(await draw(id),after);
    await d.observe(frame(id));
    const cold=await endpoints(id);
    assert.equal(cold.d,visible.d);assert.equal(cold.arrow,visible.arrow);
    note('reopened-'+id,{after,cold});
  }
  await c.shot('lines-reopened');
  c.passed('UI-I066');
}

export async function repeatDrawing(c) {
  const {t,d,draw,place,note,history}=await session(c,'repeat',guides[0]);
  const originals=await Promise.all(['920','921','922'].map(draw)),expected=[];
  for(const [idx,name] of ['rect','line'].entries()){
    await place(name,idx,{cancel:true});
    const {id,shape}=await place(name,idx,{click:true});
    near(shape.width,180);near(shape.height,64);
    const tools=tab('word-shapes');
    await d.observe(tools);
    if(!await d.node(tools,'n.ariaSelected==="true"'))await d.click(tools);
    await d.observe(tools+'[aria-selected=true]');
    await d.node(frame(id),'n.focus({preventScroll:true})');
    await d.press('Escape','Escape',27);
    await c.until(()=>d.node(tools,'!n||n.ariaSelected!=="true"'),'leave shape context');
    note(name+'-context-exit',{id,active:await d.node('.document-ribbon [role=tab][aria-selected=true]','n.ariaLabel')});
    expected.push([id,shape]);
    const depth=(await d.status()).cursor;
    await history('撤销',depth-1);await history('重做',depth);
    assert.deepEqual(await draw(id),shape);
    const one=await place(name,idx+2,{repeat:true});
    const two=await place(name,idx+4,{repeat:true,armed:true});
    expected.push([one.id,one.shape],[two.id,two.shape]);
    await d.press('Escape','Escape',27);
    await c.until(()=>d.node(picker,'!n'),'escape repeat placement');
    assert.equal((await d.status()).cursor,depth+2);
    assert.notEqual(await d.node('.document-body','getComputedStyle(n).cursor'),'crosshair');
    await c.shot('repeat-exit-'+idx);
  }
  await t.reopen();
  for(const [id,shape] of expected){
    const cold=await draw(id);assert.deepEqual(cold,shape);
    note('reopened-'+id,{cold});
  }
  assert.deepEqual(await Promise.all(['920','921','922'].map(draw)),originals);
  await c.shot('repeat-reopened');
  c.passed('UI-T132');
}
