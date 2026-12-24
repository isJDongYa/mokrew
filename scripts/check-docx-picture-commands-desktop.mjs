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
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';
export const copies=['docx-43-east-canal-shift-register.docx'];
export const layers=['docx-24-gantry-clearance-anchors.docx'];
const rib='.document-ribbon:not([hidden]) ';
const frame=id=>'.document-body [data-word-picture="'+id+'"]';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const fields=['drawingId','placement','alt','width','height','resourceId','crop','lockAspect','anchor'];
const project=image=>JSON.parse(JSON.stringify(Object.fromEntries(fields.map(name=>[name,image[name]]))));
const summary=w=>w.blocks.flatMap(b=>b.runs??[]).flatMap(r=>r.image?[project(r.image)]:[]);
async function start(c,key,name){
  const d=await layoutRibbonScenario({...c,passed:(...ids)=>c.passed(...ids.map(id=>id.replace(/^UI-WC-/u,'WC-')))},key,name,summary);
  async function inspect(step) {
    const id=await c.activeDocument(),state=await d.status(),w=await d.word(),items=summary(w);
    const read=async args=>{
      let res=await c.host.runtime.dispatch('tool.invoke',{workspace:c.workspace.id,name:'document_read',input:{id,word:{scope:'drawings',...args}}});
      if(res.detailResource)res=JSON.parse(c.host.runtime.resources.bytes(res.detailResource).toString());
      assert.ok(res.ok,res.text);const data=JSON.parse(res.text);
      assert.deepEqual(data.source,{kind:'session',id,revision:state.revision});
      return data.content.word;
    };
    const ids=(await read({limit:30})).items.map(i=>i.id);
    assert.deepEqual(ids,items.map(i=>i.drawingId));
    for(const [index,id] of ids.entries()) assert.deepEqual(project((await read({id})).item),items[index]);
    d.note(step+'-read',{items,revision:state.revision,dirty:state.dirty});
    return items;
  }
  return {...pictures(c),...d,inspect};
}
export async function duplicate(c){
  const name=copies[0],d=await start(c,'picture-copy',name);
  const file='docx-72-berth-route.png',source=join(c.mediaFixture,'__echoink_document_fixtures__','docx',file);
  const directory=join(c.project,'files'),path=join(directory,file);
  copyFileSync(source,path);
  const insert=async index=>{
    await d.choose((await d.word()).blocks.findIndex(block=>block.id===d.original.blocks[index].id),2);
    await d.edit('insert-'+index,async()=>{
      await d.tab('insert');await d.tool('图片');
      await c.until(()=>c.evaluate('Boolean('+c.pickerAddress+')'),'image file chooser');
      await c.evaluate('(()=>{const t='+c.pickerAddress+';t.value='+JSON.stringify(directory)+';t.form.requestSubmit()})()');
      await c.waitForFolder(directory);
      await c.evaluate(c.pickerRow(path)+'.click();'+c.pathPicker+'.querySelector(".path-picker-accept").click()');
      await c.until(()=>c.evaluate('!'+c.pathPicker),'file chosen');
    });
    return d.inspect('insert-'+index);
  };
  const [first]=await insert(0),id=first.drawingId;
  await d.selected(id);
  for(const label of ['上移一层','下移一层'])await d.observe(rib+'button[aria-label="'+label+'"]:disabled');
  await d.edit('width',()=>d.change(rib+'input[aria-label="图片宽度（厘米）"]',3.7));
  const [left,right]=await insert(1);
  assert.equal(left.resourceId,right.resourceId);assert.notEqual(left.width,right.width);assert.notEqual(left.drawingId,right.drawingId);
  const form=async(label,field,value)=>{
    await d.tool(label);await d.observe('.form-popover form');
    await d.node('.form-popover form','(n.querySelector('+JSON.stringify('[aria-label="'+field+'"]')+').value='+JSON.stringify(value)+',n.requestSubmit())');
    await c.waitForForm();
  };
  const description='北岸航线 · Route <A> & B';
  for(const [label,action] of [['crop',()=>form('裁剪数值','左侧（%）','14')],['lock',()=>d.tool('锁定纵横比')],['alt',()=>form('替代文本','图片说明',description)]]){
    await d.selected(id);await d.edit(label,action);
    const [current,other]=await d.inspect(label);assert.deepEqual(other,right);
    if(label==='crop')assert.equal(current.crop.left,14);
    if(label==='lock')assert.notEqual(!!current.lockAspect,!!left.lockAspect);
    if(label==='alt')assert.equal(current.alt,description);
  }
  await d.cold('duplicate');const [a,b]=await d.inspect('reopen');
  assert.equal(a.alt,description);assert.equal(a.crop.left,14);assert.deepEqual(b,right);
  const zip=unzipSync(readFileSync(join(c.project,name))),imageHash=hash(readFileSync(source));
  const same=Object.keys(zip).filter(k=>k.includes('/media/')&&hash(zip[k])===imageHash);
  assert.deepEqual(same,[a.resourceId]);assert.equal(hash(readFileSync(path)),imageHash);
  assert.equal(await d.node(frame(id)+' img','n.alt'),description);
  d.note('media',{same,imageHash});d.finish('WC-071','WC-073');
}
export async function order(c){
  const d=await start(c,'picture-order',layers[0]);
  const row=id=>'[data-word-object="'+id+'"]';
  const button=label=>rib+'button[aria-label="'+label+'"]';
  const active=async id=>{
    await d.observe(row(id)+'[data-word-object-active=true]');
    await d.observe(frame(id)+'[data-selected]');
    await d.observe(rib+'[data-office-tab=picture][aria-selected=true]');
  };
  const select=async id=>{await d.click(row(id)+' .word-object-name');await active(id)};
  const stack=async(label,expected)=>{
    await d.observe('.word-object-pane');
    const items=[...await d.inspect(label)];
    const panel=await c.evaluate('[...document.querySelectorAll(".word-object-pane [data-word-object]")].map(row=>row.dataset.wordObject).join("")');
    const ids=items.sort((a,b)=>Number(a.anchor.behindText)-Number(b.anchor.behindText)||b.anchor.relativeHeight-a.anchor.relativeHeight)
      .map(p=>p.drawingId).join('');
    d.note(label+'-stack',{panel,ids});
    assert.equal(panel,expected);assert.equal(ids,expected);
  };
  const at=async x=>{
    await d.node(frame('2'),'n.scrollIntoView({block:"center"})');await d.idle();
    return d.node(frame('2'),'(()=>{const b=n.getBoundingClientRect(),x=Math.round(b.x+b.width*'+x+'),y=Math.round(b.y+b.height*.5);return {x,y,id:document.elementFromPoint(x,y)?.closest("[data-word-picture]")?.dataset.wordPicture}})()');
  };
  const clickAt=async fraction=>{
    const {x,y,id}=await at(fraction);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await d.idle();return id;
  };
  const sample=async(label,expected)=>{
    const {createCanvas,loadImage}=await import('@napi-rs/canvas');
    const points=await Promise.all([.34,.7].map(at));
    const [width,height]=await c.evaluate('[innerWidth,innerHeight]');
    const shot=await c.call('Page.captureScreenshot',{format:'png'}),image=await loadImage(Buffer.from(shot.data,'base64'));
    const ctx=createCanvas(1,1).getContext('2d'),colors={'2':[36,117,196],'3':[197,57,71],'4':[57,137,77]};
    for(const point of points){
      ctx.drawImage(image,Math.round(point.x*image.width/width),Math.round(point.y*image.height/height),1,1,0,0,1,1);
      point.rgb=Array.from(ctx.getImageData(0,0,1,1).data).slice(0,3);
    }
    d.note(label+'-occlusion',{points,expected});
    for(const [i,p]of points.entries()){
      assert.equal(p.id,expected[i]);assert.ok(p.rgb.every((v,j)=>Math.abs(v-colors[p.id][j])<7),label+' '+p.rgb);
    }
  };
  const pages=await c.evaluate('[...document.querySelectorAll(".document-body [data-word-picture]")].map(n=>[n.dataset.wordPicture,n.closest("[data-document-page]").dataset.documentPage]).sort()');
  assert.deepEqual(pages,[['1','1'],['2','2'],['3','2'],['4','2'],['5','2']]);
  d.note('stacking-context',{pages});
  await d.tab('view');await d.button('选择窗格');
  await select('3');await select('2');await stack('initial','43215');await sample('initial','34');
  await d.button('选择窗格');await c.until(()=>c.evaluate('!document.querySelector(".word-object-pane")'),'hide pane');
  assert.equal(await clickAt(.12),'2');await d.observe(rib+'[data-office-tab=picture][aria-selected=true]');
  await d.button('选择窗格');await active('2');
  assert.equal(await clickAt(.34),'3');await active('3');
  assert.equal(await clickAt(.12),'2');await active('2');
  const gap=await c.evaluate('('+function(){
    const b=document.querySelector('.document-body').getBoundingClientRect(),y=(b.top+b.bottom)/2;
    for(let x=b.left+12;x<b.right-18;x+=12)if(document.elementFromPoint(x,y)?.matches('.document-body'))return {x,y};
  }+')()');
  assert.ok(gap,'blank workspace beside paper');
  for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{...gap,type,button:'left',clickCount:1});
  await d.idle();d.note('blank',{gap,rows:await c.evaluate('[...document.querySelectorAll(".word-object-pane [data-word-object-active=true]")].map(n=>n.dataset.wordObject)')});
  assert.equal(await c.evaluate('document.querySelectorAll(".word-object-pane [data-word-object-active=true],.document-body [data-word-picture][data-selected]").length'),0);
  d.note('deselected',{id:'2'});await c.shot('picture-order-deselected');
  for(const [i,[label,expected,colors]]of [
    ['上移一层','42315','24'],['上移一层','24315','22'],['下移一层','42315','24'],['下移一层','43215','34'],
  ].entries()){
    await select('2');const tag='move-'+i;
    await d.edit(tag,()=>d.button(label));await stack(tag,expected);await sample(tag,colors);
    if([1,3].includes(i)){await select('2');await d.observe(button(label)+':disabled');await c.shot('picture-order-boundary-'+i)}
  }
  await select('2');await d.edit('plane',async()=>{
    await d.button('文字环绕');await d.click('[role^=menuitem][aria-label="衬于文字下方"]');
  });
  await stack('plane','43152');await select('2');await d.observe(button('下移一层')+':disabled');
  assert.equal(await d.node(frame('2'),'n.parentElement.dataset.wordFloatPlane'),'behind');
  await d.cold('plane');const items=await d.inspect('reopen');
  assert.ok(items.find(p=>p.drawingId==='2').anchor.behindText);
  assert.equal(await d.node(frame('2'),'n.parentElement.dataset.wordFloatPlane'),'behind');
  d.finish('T377','T378','T379','WC-075');
}
