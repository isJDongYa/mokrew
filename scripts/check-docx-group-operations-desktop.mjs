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
import {unzipSync} from 'fflate';
import {readFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';
import {arrangePictures,arrangementSource} from './docx-picture-arrangement-fixture.mjs';

export const nested=['docx-75-gantry-word-group.docx'];
export const shapes=['docx-97-basin-native-groups.docx'];
export const images=[arrangementSource];
const paper='.document-body .office-page ';
const frame=id=>paper+'[data-word-group-member="'+id+'"]';
const child=id=>paper+'[data-word-group-child="'+id+'"]';
const row=id=>'[data-word-object-child="'+id+'"]';
const menu=label=>'[role^=menuitem][aria-label="'+label+'"]';
const near=(a,b,d=.2)=>assert.ok(Math.abs(a-b)<=d,a+' vs '+b);

async function session(c,name,prepare) {
  const evaluate=expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ? 'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr);
  const t=probe(c,name),d=pictures({...c,evaluate}),file=join(c.project,name),events=[];
  d.gone=selector=>c.until(()=>d.node(selector,'!n'),'close '+selector);
  if (prepare)t.prepare(prepare);
  else copyFileSync(file,join(c.savedChecklistSamples,'input-'+name));
  await t.open();
  const read=async()=>Promise.all((await t.read({scope:'drawings',limit:20})).items.map(async({id})=>(await t.read({scope:'drawings',id})).item));
  const snapshot=async label=>{
    await d.idle();
    const ast=await read();
    const text=(await t.pages('paper-'+label.replaceAll('/','-'))).flatMap(p=>p.items.map(i=>i.text));
    const {cursor,revision,dirty}=await d.status();
    const ui=await c.evaluate(`(() => {
      const nodes=[...document.querySelectorAll('.document-body .office-page [data-word-group-member],.document-body .office-page [data-word-group-child]')];
      return nodes.map(n=>{
        const page=n.closest('.office-page'),box=page.getBoundingClientRect(),r=n.getBoundingClientRect(),zoom=box.width/page.offsetWidth;
        return {id:n.dataset.wordGroupMember||n.dataset.wordGroupChild,x:r.left-box.left,y:r.top-box.top,w:r.width,h:r.height,zoom,
          selected:n.hasAttribute('data-word-group-selected')||n.hasAttribute('data-word-child-selected'),focused:document.activeElement===n};
      });
    })()`);
    events.push({label,cursor,revision,dirty,ast,ui,text});
    t.report('groups',{name,events});
    return {ast,ui,cursor,text};
  };
  async function transaction(label,action){
    const initial=readFileSync(file);
    const before=await snapshot(label+'-before');
    await action();
    const wait=inc=>c.until(async()=>(await d.status()).cursor===before.cursor+inc,'single transaction '+label);
    await wait(1);
    const changed=await snapshot(label+'-after');
    assert.notDeepEqual(changed.ast,before.ast);
    assert.deepEqual(changed.text.filter(Boolean),before.text.filter(Boolean));
    await c.shot(label+'-changed');
    for(const [b,target,inc] of [['撤销',before,0],['重做',changed,1]]){
      await d.history(b);await wait(inc);
      const state=await snapshot(label+'-'+b);
      assert.deepEqual(state.ast,target.ast);
      assert.ok(initial.equals(readFileSync(file)));
    }
    return changed;
  }
  const reopen=async (label,expected)=>{
    await t.reopen();
    copyFileSync(file,join(c.savedChecklistSamples,label+'.docx'));
    const edit='button.document-mode[aria-label="编辑"]';
    if(await d.node(edit,'!!n'))await d.click(edit);
    const state=await snapshot(label+'-reopened');
    assert.deepEqual(state.ast,expected.ast);
    assert.deepEqual(state.text,expected.text);
    await c.shot(label+'-reopened');
    return state;
  };
  const select=async (id,shift=false)=>{
    await d.node(frame(id),'n.scrollIntoView({block:"center",inline:"center",behavior:"instant"})');
    const point=await c.mousePoint(frame(id));
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...point,modifiers:shift?8:0,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await d.observe(frame(id)+'[data-word-group-selected]');
  };
  const tab=async name=>d.click('[role=tab][aria-label="'+name+'"]');
  const esc=()=>d.press('Escape','Escape',27);
  return {d,t,read,snapshot,transaction,reopen,select,tab,esc};
}

function verifyMotion(before,after,id,dx,dy) {
  for(const source of before.ui) {
    const dest=after.ui.find(item=>item.id===source.id);
    assert.ok(dest,source.id);
    for(const key of ['x','y','w','h'])near(dest[key],source[key]+(source.id!==id?0:key==='x'?dx:key==='y'?dy:0),.4);
  }
}
async function groupMenu(d,group,ungroup){
  await d.tool('组合选项');
  for(const [op,allow] of [['组合',group],['取消组合',ungroup]])await d.observe(menu(op)+(allow?':enabled':':disabled'));
}
async function marquee(c,s,ids,excludeLast=false){
  const {d,tab}=s;
  await tab('视图');await d.tool('框选对象');await d.observe('[data-word-object-box="objects"]');
  const bounds=await c.evaluate(`(() => {
    const boxes=${JSON.stringify(ids.map(frame))}.map(selector=>document.querySelector(selector).getBoundingClientRect());
    return {x:Math.min(...boxes.map(b=>b.left))-8,y:Math.min(...boxes.map(b=>b.top))-8,
      right:Math.max(...boxes.map(b=>b.right))+${excludeLast?-20:8},bottom:Math.max(...boxes.map(b=>b.bottom))+8};
  })()`);
  const {x,y,right,bottom}=bounds;
  await drag(c,d,{x,y},{x:right,y:bottom},excludeLast?'box-partial-preview':'box-preview');
  return c.evaluate('Array.from(document.querySelectorAll("[data-word-group-selected]"),n=>n.dataset.wordGroupMember)');
}
async function drag(c,d,start,end,label){
  const event=(type,at)=>c.call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  await event('mousePressed',start);
  await event('mouseMoved',end);await d.idle();
  if(label)await c.shot(label);
  await event('mouseReleased',end);await d.idle();
}
async function reselectText(c,d){
  await d.gone('[data-word-object-box]');
  const points=await c.evaluate(`(() => {
    const p=[...document.querySelectorAll('.document-body .office-page p[data-word-paper-text]')].find(p=>p.innerText.trim().length>8);
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);let node;
    while ((node=walker.nextNode())) {
      if (node.length<8) continue;
      const range=document.createRange();range.setStart(node,0);range.setEnd(node,6);
      const r=range.getBoundingClientRect();
      if(r.width>0)return [{x:r.left+1,y:r.top+r.height/2},{x:r.right-1,y:r.top+r.height/2}];
    }
  })()`);
  assert.ok(points);
  await drag(c,d,...points);
  const selected=await c.evaluate('getSelection().toString()');
  assert.ok(selected.length>=4,JSON.stringify({points,selected}));
  await c.shot('text-after-escape');
}
// D116's ellipse uses a 20 by 40 local path. The nested group is reflected
// horizontally before its 90 degree turn. Project each quadrant boundary
// from known page coordinates independently of the SVG renderer.
async function checkLocalPath(c,t,stage,state){
  const ellipse=state.ast[0].group.items[0].items[1].items[0];
  assert.equal(ellipse.geometryDetail.preset,'ellipse');
  const path=child('102/103')+' .word-native-shape-outline path';
  const results=await c.evaluate(`(() => {
    const line=document.querySelector(${JSON.stringify(path)}),box=line.getBoundingClientRect();
    const inverse=line.getScreenCTM().inverse(),length=line.getTotalLength();
    return [[.5,1],[1,.5],[.5,0],[0,.5]].map(([nx,ny],index)=>{
      const x=box.left+nx*box.width,y=box.top+ny*box.height;
      const point=new DOMPoint(x,y).matrixTransform(inverse),want=line.getPointAtLength(index*length/4);
      const inside=new DOMPoint(x+(x<box.left+1?2:nx===1?-2:0),y+(y<box.top+1?2:ny===1?-2:0));
      return {x,y,index,local:[point.x,point.y],curve:[want.x,want.y],
        hit:document.elementFromPoint(inside.x,inside.y)===line,filled:line.isPointInFill(inside.matrixTransform(inverse))};
    });
  })()`);
  t.report('path-'+stage,results);
  for(const point of results){
    near(point.local[0],point.curve[0],.05);
    near(point.local[1],point.curve[1],.05);
    assert.ok(point.filled && point.hit,JSON.stringify(point));
  }
}
export async function nestedMove(c){
  const s=await session(c,nested[0]);
  const {d,snapshot,transaction,reopen,tab,esc}=s;
  const input=await snapshot('input');
  await checkLocalPath(c,s.t,'initial',input);
  const source=input.ast[0].group.items[0].items[1];
  assert.deepEqual([source.name,source.rotation,source.flipH,source.items[0].name],['Survey group 102',90,true,'Survey shape 103']);
  assert.deepEqual(await marquee(c,s,['75']),[]);
  await tab('视图');await d.tool('选择窗格');
  await d.click('[data-word-object="75"] .word-object-name');
  await groupMenu(d,false,false);await c.shot('inline-group-disabled');await esc();
  const focused=async(id,label)=>{
    const state=await snapshot(label);
    assert.deepEqual(state.ui.filter(i=>i.selected).map(i=>i.id),id?['75',id]:['75']);
    assert.ok(state.ui.find(i=>i.id==='75').focused);
  };
  for(const id of ['102','102/103']){
    await d.click(row(id));await d.observe(child(id)+'[data-word-child-selected]');
    await focused(id,'select-'+id);await c.shot('select-'+id.split('/').at(-1));
  }
  const target=child('102/103');
  await d.drag(target,8,-2,true);
  const cancelled=await snapshot('cancel');
  assert.deepEqual(cancelled.ast,input.ast);
  assert.equal(cancelled.cursor,input.cursor);
  const changed=await transaction('nested-move',()=>d.drag(target,12,-9));
  const expected=structuredClone(input.ast);
  const ellipse=expected[0].group.items[0].items[1].items[0];
  // 90° clockwise after horizontal reflection. The local 100 by 100
  // viewport maps to 80 by 60 before rotation, in CSS pixels.
  ellipse.x+=11;ellipse.y-=20;
  assert.deepEqual(changed.ast,expected);
  verifyMotion(input,changed,'102/103',12,-9);
  await checkLocalPath(c,s.t,'transformed',changed);
  await d.click(row('102/103'));
  const nudged=await transaction('nudge',async()=>{
    await d.press('ArrowDown','ArrowDown',40);
    await c.until(async()=>(await d.status()).cursor===changed.cursor+1,'keyboard moves selected member');
    await focused('102/103','nudge-focus');
  });
  ellipse.x-=1;
  assert.deepEqual(nudged.ast,expected);
  verifyMotion(changed,nudged,'102/103',0,1);
  await d.tool('返回父组');await focused('102','ascend-102');
  await esc();await focused(undefined,'ascend-75');
  await c.shot('ascend');
  const final=await reopen('nested-move',nudged);
  verifyMotion(nudged,final);
  await checkLocalPath(c,s.t,'reopened',final);
  c.passed('J055','GE-03');
}
export async function mixedGroup(c){
  const s=await session(c,shapes[0]);
  const {d,snapshot,transaction,reopen,select,esc}=s;
  const input=await snapshot('input');
  const ids=['970','971','972'];
  assert.deepEqual(await marquee(c,s,ids,true),ids.slice(0,2));
  await c.shot('box-two');
  await esc();await d.gone('[data-word-group-selected]');await reselectText(c,d);
  assert.deepEqual(await marquee(c,s,ids),ids);
  await d.observe('.word-group-selection-outline');await c.shot('box-three');
  await groupMenu(d,true,false);
  const grouped=await transaction('group',()=>d.click(menu('组合')));
  const id=grouped.ast[0].id;
  const contents=grouped.ast[0].group.items[0].items;
  assert.equal(contents[1].rotation,15);
  assert.deepEqual(contents[2].crop,input.ast[2].crop);
  verifyMotion(input,grouped);
  await select(id);
  await d.observe('.word-group-selection-outline');
  const member=child('971');
  const point=await c.mousePoint(member);
  for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
    {type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:2});
  await d.observe(member+'[data-word-child-selected]');
  const moved=await transaction('group-move',()=>d.drag(member,14,-8));
  verifyMotion(grouped,moved,'971',14,-8);
  await d.tool('返回父组');await d.gone('[data-word-child-selected]');
  await d.observe('.word-group-selection-outline');
  await groupMenu(d,false,true);await c.shot('ungroup-available');
  const free=await transaction('ungroup',()=>d.click(menu('取消组合')));
  verifyMotion(input,free,'971',14,-8);
  assert.deepEqual(free.ast.map(i=>[i.id,i.name,i.rotation??0,i.crop]),input.ast.map(i=>[i.id,i.name,i.rotation??0,i.crop]));
  await d.gone('.word-group-selection-outline');
  const final=await reopen('mixed-group',free);
  verifyMotion(free,final);
  c.passed('T380','T400');
}
export async function pictureGroup(c){
  const s=await session(c,images[0],arrangePictures);
  const {d,t,snapshot,transaction,reopen,select,esc}=s;
  const input=await snapshot('input');
  await t.edit({kind:'word.setImageProperties',drawingId:'1',placement:'inline'});
  await d.selected('1');
  for(const label of ['组合','取消组合'])await d.observe('.document-ribbon button[aria-label="'+label+'"]:disabled');
  await groupMenu(d,false,false);await c.shot('inline-guards');await esc();
  await d.history('撤销');
  await d.observe(frame('1'));await d.idle();
  assert.deepEqual((await snapshot('floats')).ast,input.ast);
  await select('1');await select('2',true);
  await groupMenu(d,true,false);await c.shot('group-available');
  const grouped=await transaction('group',()=>d.click(menu('组合')));
  assert.equal(grouped.ast.length,2);
  const group=grouped.ast.find(i=>i.group);
  const id=group.id;
  assert.deepEqual(group.group.items[0].items.map(i=>i.name),input.ast.slice(0,2).map(i=>i.name));
  verifyMotion(input,grouped);
  await reopen('pictures-grouped',grouped);
  await select(id);await groupMenu(d,false,true);await c.shot('ungroup-available');
  const free=await transaction('ungroup',()=>d.click(menu('取消组合')));
  verifyMotion(input,free);
  assert.deepEqual(free.ast.map(i=>[i.id,i.name,i.width,i.height,i.rotation,i.resourceId,i.lockAspect,i.anchor.relativeHeight]),input.ast.map(i=>[i.id,i.name,i.width,i.height,i.rotation,i.resourceId,i.lockAspect,i.anchor.relativeHeight]));
  const final=await reopen('pictures-free',free);
  verifyMotion(input,final);
  c.passed('O079','O143');
}

export async function mixedAlign(c) {
  const s=await session(c,shapes[0]);
  const {d,t,snapshot,transaction,reopen,select,esc}=s;
  const input=await snapshot('input');
  const ids=input.ast.map(i=>i.id);
  const bounds=(i,axis)=>i.anchor[axis].offset;
  let edited;
  for(const [label,axis,edge] of [
    ['左对齐','horizontal',0],['水平居中','horizontal',.5],['右对齐','horizontal',1],
    ['顶端对齐','vertical',0],['垂直居中','vertical',.5],['底端对齐','vertical',1],
    ['横向分布','horizontal'],['纵向分布','vertical'],
  ]){
    if(edited) {
      await t.edit({kind:'document.batch',commands:input.ast.map(i=>({kind:'word.setImageProperties',drawingId:i.id,
        horizontalOffset:bounds(i,'horizontal'),verticalOffset:bounds(i,'vertical')}))});
      await d.idle();
    }
    await select(ids[0]);await select(ids[1],true);
    if(!edited){
      await d.tool('对象对齐');
      for(const op of ['横向分布','纵向分布'])await d.observe(menu(op)+':disabled');
      await c.shot('two-guards');await esc();
    }
    await select(ids[2],true);
    await d.tool('对象对齐');await d.observe(menu('相对于对象组'));await c.shot(label+'-menu');
    const before=await snapshot(label+'-reference');
    const size=axis==='horizontal'?'width':'height';
    const start=i=>bounds(i,axis);
    const ordered=[...before.ast].sort((a,b)=>start(a)-start(b));
    const first=start(ordered[0]),last=Math.max(...ordered.map(i=>start(i)+i[size]));
    const gap=(last-first-ordered.reduce((n,i)=>n+i[size],0))/2;
    edited=await transaction(label,()=>d.click(menu(label)));
    let next=first;
    for(const original of ordered){
      const actual=edited.ast.find(i=>i.id===original.id);
      near(start(actual),edge===undefined?next:first+(last-first-original[size])*edge,.001);
      next+=original[size]+gap;
      const expect=structuredClone(original);
      expect.anchor[axis].offset=start(actual);
      if (axis+'Offset' in expect) expect[axis+'Offset']=start(actual);
      assert.deepEqual(actual,expect);
    }
    await reopen(label,edited);
  }
  c.passed('T399');
}

export const lockedCanvas=['docx-75-locked-canvas-strict.docx'];
export const customGuides=['docx-92-basin-shape-guides.docx'];

export async function lockedCoordinates(c){
  const {d,t,snapshot,reopen}=await session(c,lockedCanvas[0]);
  const state=await snapshot('locked-initial');
  const [canvas]=state.ast,root=canvas.group.items[0],nested=root.items[1];
  assert.equal(canvas.drawingKind,'locked-canvas');assert.equal(canvas.access,'read-only');
  assert.deepEqual(canvas.operations,[]);
  assert.deepEqual(canvas.group.viewport,{x:2040000,y:916000,width:2540000,height:1270000});
  assert.deepEqual(root.padding,{x:100000,y:200000,width:400000,height:200000});
  assert.deepEqual(nested.padding,{x:10,y:20,width:100,height:100});
  assert.deepEqual([nested.rotation,nested.flipH,nested.flipV],[90,true,false]);
  const selector=paper+'[data-word-locked-canvas]';
  const project=async step=>{
    await d.observe(selector);
    await d.node(selector,'n.scrollIntoView({block:"center",behavior:"instant"})');
    await d.idle();
    const boxes=await d.node(selector,'(()=>{const b=n.getBoundingClientRect(),box=id=>{'+
      'const r=n.querySelector("[data-diagram-model=\\""+id+"\\"]").getBoundingClientRect();'+
      'return [(r.x+r.width/2-b.x)/b.width,(r.y+r.height/2-b.y)/b.height,r.width/b.width,r.height/b.height]};'+
      'return [101,103,104,105].map(box)})()');
    // The 100x100 nested space maps into a 60x45pt rectangle, followed
    // by reflection and a quarter turn about its centre at (120,37.5).
    const quarterTurn=(x,y,w,h)=>{
      const dx=(x+w/2-10-50)*.6,dy=(y+h/2-20-50)*.45;
      return [(120-dy)/200,(37.5-dx)/100,h*.45/200,w*.6/100];
    };
    const expected=[
      [.25,.25,.25,.25],
      quarterTurn(20,40,20,40),
      quarterTurn(70,70,30,30),
      [0,.725,.25,.15],
    ];
    t.report('locked-'+step,{boxes,expected});
    for(const [i,b] of boxes.entries())for(const [j,v] of b.entries())near(v,expected[i][j],.002);
    await c.shot('locked-'+step);
  };
  await project('before');
  await d.click(selector);
  assert.match(await d.node(selector,'n.getAttribute("aria-description")'),/锁定/u);
  await d.press('ArrowRight','ArrowRight',39);
  assert.equal((await d.status()).cursor,state.cursor);
  const id='word:para:E0000001',line=paper+'p[data-paragraph="'+id+'"]';
  assert.equal(await d.select(line,line,0,9),'Unrelated');
  await c.call('Input.insertText',{text:'Adjacent'});
  const wait=async(cursor,prefix)=>{
    await c.until(async()=>(await d.status()).cursor===cursor && await d.node(line,'n.textContent.startsWith('+JSON.stringify(prefix)+')'),prefix);
    const current=await snapshot('locked-'+prefix+'-'+cursor);
    assert.deepEqual(current.ast,state.ast);return current;
  };
  await wait(state.cursor+1,'Adjacent');
  await d.history('撤销');await wait(state.cursor,'Unrelated');
  await d.history('重做');const after=await wait(state.cursor+1,'Adjacent');
  await project('edited');await reopen('locked-canvas',after);await project('cold');
  c.passed('DR-04 locked canvas');
}

export async function customCoordinates(c){
  const {t,d,snapshot,transaction,reopen}=await session(c,customGuides[0]);
  const base=await snapshot('guides-source');
  const selector=paper+'[data-word-native-shape="921"]';
  const prove=async(label,state,neck,clock)=>{
    const [arrow,shape,line]=state.ast;
    assert.deepEqual([arrow.id,shape.id,line.id],['920','921','922']);
    assert.deepEqual([arrow,line],[base.ast[0],base.ast[2]]);
    const g=shape.geometryDetail;
    assert.equal(g.kind,'custom');assert.equal(g.paths.length,2);
    assert.deepEqual(g.adjustments,[{name:'neck',formula:'val '+neck},{name:'clock',formula:'val '+clock}]);
    const gateX=2032000*neck/100000;
    assert.deepEqual(g.handles.map(h=>[h.kind,h.x,h.y]),[['xy',gateX,571500],['polar',2032000,571500]]);
    assert.equal(g.paths[0].d,'M 0 0 L '+gateX+' 0 Q 2032000 0 2032000 571500 L 2032000 1143000 C 1016000 1143000 0 571500 0 0 Z');
    const known=base.ast[1].geometryDetail;
    assert.deepEqual(g.guides,known.guides);
    assert.deepEqual(g.paths.map(p=>p.commands),known.paths.map(p=>p.commands));
    await d.observe(selector+' svg path');
    await d.node(selector,'n.scrollIntoView({block:"center",behavior:"instant"})');
    const rendered=await d.node(selector,'[...n.querySelectorAll(".word-native-shape-outline path")].map(p=>p.getAttribute("d"))');
    assert.deepEqual(rendered,g.paths.map(p=>p.d));
    t.report('guide-'+label,{neck,clock,gateX,rendered,handles:g.handles});
    await c.shot('guide-'+label);
  };
  await prove('original',base,42000,1800000);
  const adjust=(handle,values)=>t.edit({kind:'word.setImageProperties',drawingId:'921',shapeAdjustment:{handle,values}});
  const moved=await transaction('neck',()=>adjust(0,{neck:61500}));
  await prove('cartesian',moved,61500,1800000);
  const turned=await transaction('clock',()=>adjust(1,{clock:3600000}));
  assert.notEqual(turned.ast[1].geometryDetail.paths[1].d,moved.ast[1].geometryDetail.paths[1].d);
  await prove('polar',turned,61500,3600000);
  const cold=await reopen('guides',turned);
  await prove('reopened',cold,61500,3600000);
  c.passed('DR-04 custom geometry');
}

// Preserve a future preset as an opaque element while grouping its neighbours.
// The label is intentionally different from the shape's solid fill and line.
const futurePreset='<a:prstGeom prst="basinValveV3"><a:avLst><a:gd name="caliber" fmla="val 32500"/></a:avLst></a:prstGeom>';
const inspectionRun='<w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:i/><w:color w:val="803144"/><w:sz w:val="26"/></w:rPr>';
function labelsAndUnknown(xml) {
  return xml.replace('<wps:cNvSpPr/>','<wps:cNvSpPr txBox="0"/>')
    .replace('<wps:bodyPr/>','<wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r>'+
      inspectionRun+'<w:t>Valve 8</w:t></w:r></w:p></w:txbxContent></wps:txbx>'+
      '<wps:bodyPr anchor="ctr" lIns="50800" tIns="38100" rIns="50800" bIns="38100"/>')
    .replace('<a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom>',futurePreset);
}

export async function groupCaption(c) {
  const s=await session(c,shapes[0],labelsAndUnknown);
  const {d,t,snapshot,transaction,reopen,select}=s;
  async function label(selector,tag){
    const marker=selector+' .word-native-shape-label';
    await d.observe(marker);
    const state=await d.node(marker,'(()=>{const style=getComputedStyle(n),rect=n.getBoundingClientRect();return {'+
      'text:n.textContent,color:style.color,family:style.fontFamily,weight:style.fontWeight,style:style.fontStyle,size:style.fontSize,'+
      'width:rect.width,height:rect.height,padding:style.padding}})()');
    t.report('caption-'+tag,state);
    assert.equal(state.weight,'700');assert.equal(state.style,'italic');
    assert.equal(state.color,'rgb(128, 49, 68)');assert.equal(state.family,'Arial');
    near(parseFloat(state.size),13*4/3,.01);
    return state;
  }
  const input=await snapshot('input');
  const named=input.ast.find(i=>i.id==='970'),unknown=input.ast.find(i=>i.id==='971');
  const original=await label(frame('970'),'source');
  assert.equal(original.text,'Valve 8');
  assert.deepEqual(named.shapeLabel.insets,{left:4,right:4,top:3,bottom:3});
  assert.equal(unknown.geometry,'basinValveV3');assert.equal(unknown.geometryDetail.paths,undefined);
  const ids=['970','971','972'];
  const raised=await transaction('raise',()=>t.edit({kind:'word.setImageProperties',drawingId:'970',layerTarget:'971',layerPosition:'above'}));
  const order=state=>[...state.ast].sort((a,b)=>a.anchor.relativeHeight-b.anchor.relativeHeight).map(item=>item.id);
  assert.deepEqual(order(raised),['971','970','972']);
  verifyMotion(input,raised);
  const grouped=await transaction('group-caption',()=>t.edit({kind:'word.groupShapes',drawingIds:ids}));
  assert.equal(grouped.ast.length,1);
  const [group]=grouped.ast,members=group.group.items[0].items;
  assert.deepEqual(members.map(n=>n.modelId),order(raised));
  assert.deepEqual(members[0].geometryDetail,unknown.geometryDetail);
  assert.deepEqual(members[1].shapeLabel,named.shapeLabel);
  assert.deepEqual(await label(child('970'),'group'),original);
  verifyMotion(input,grouped);
  await select(group.id);await groupMenu(d,false,true);
  const released=await transaction('split-caption',()=>d.click(menu('取消组合')));
  verifyMotion(raised,released);
  assert.deepEqual(order(released),order(raised));
  for(const source of raised.ast) {
    const current=released.ast.find(item=>item.id===source.id);
    for(const field of ['geometryDetail','shapeLabel','rotation','name','crop','width','height','resourceId'])
      assert.deepEqual(current[field],source[field]);
  }
  assert.deepEqual(await label(frame('970'),'release'),original);
  const edited=await transaction('edit-caption',()=>t.edit({kind:'word.setImageProperties',drawingId:'970',shapeText:'Valve 9'}));
  const final=await reopen('caption',edited);
  verifyMotion(input,final);
  assert.deepEqual(await label(frame('970'),'cold'),{...original,text:'Valve 9'});
  const xml=Buffer.from(unzipSync(readFileSync(join(c.project,shapes[0])))['word/document.xml']).toString();
  const preset=xml.match(/<a:prstGeom prst="basinValveV3"[^>]*>[\s\S]*?<\/a:prstGeom>/u)?.[0];
  assert.equal(preset?.replace(/ xmlns:a="[^"]+"/u,''),futurePreset);assert.ok(xml.includes(inspectionRun));
  c.passed('OB-03 grouped caption, z-order and opaque geometry');
}
