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
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync,readdirSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pictures } from './check-docx-picture-alignment-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { buttons,ribbon,tab,item,para,q } from './check-docx-table-surface-desktop.mjs';

const files={
  8:['docx-01-operations-handbook.docx','07aca519153f'],
  34:['docx-23-valve-marker-pictures.docx','3802ca01a370'],
  35:['docx-24-gantry-clearance-anchors.docx','bd0262fa9ac9'],
  116:['docx-75-gantry-word-group.docx','8bfec9c385fb'],
  151:['mokrew-docx-visual-locked-picture-anchor-20261210-01.docx','2743e4e95937'],
};
export const paperPictureFiles=Object.values(files).map(([name])=>name);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const frame=(id=1)=>'.document-body .office-page [data-word-picture="'+id+'"]';
const get=(w,id=1)=>w.blocks.find(b=>b.type==='image'&&b.drawingId===String(id));
const shape=p=>p&&({id:p.drawingId,name:p.name,alt:p.alt,w:p.width,h:p.height,rotation:p.rotation??0,flipH:!!p.flipH,flipV:!!p.flipV,
  placement:p.placement,lock:!!p.lockAspect,anchor:p.anchor,style:p.pictureStyle,crop:p.crop,resource:p.resourceId,geometry:p.cropShape});
const snapshot=w=>w.blocks.map(b=>b.type==='image'?shape(b):[b.type,b.text]);
const signature=w=>sha(JSON.stringify(snapshot(w)));
const cm=n=>Number((n*2.54/72).toFixed(2));
const close=(a,b,t=.1)=>assert.ok(Math.abs(a-b)<t,'expected '+a+' ≈ '+b+' ± '+t);
const size=axis=>ribbon+'input[aria-label="图片'+axis+'度（厘米）"]';
const crop=(id=1)=>frame(id)+' .word-picture-crop-box';
const grip=(side,id=1)=>crop(id)+' [data-word-crop-handle="'+side+'"]';
const pan=(id=1)=>crop(id)+' .word-picture-crop-pan';
const resize=(x=1,y=1,id=1)=>frame(id)+' [data-word-resize="'+x+','+y+'"]';
const action=name=>ribbon+buttons(name);
const readNode=(c,s,fn,...args)=>c.evaluate('('+fn+')('+q(s)+(args.length?','+args.map(arg=>JSON.stringify(arg)).join(','):'')+')');
const rect=(c,s)=>readNode(c,s,n=>{const b=n.getBoundingClientRect();return {x:b.x,y:b.y,w:b.width,h:b.height}});
async function open(context,id){
  // Hidden Electron can stall animation frames when the host display sleeps.
  // Bound only the idle delays. Explicit visibility, geometry and AST checks
  // still determine whether each operation passes.
  const evaluateIdle=expr=>context.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ? 'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])' : expr);
  const d=pictures({...context,evaluate:evaluateIdle}),[name,digest]=files[id];
  const {project,shot,call,mousePoint,evaluate,until,saveDocument,reopenSavedOffice,savedChecklistSamples:out}=context;
  const path=join(project,name),source=readFileSync(path),initialHash=sha(source),zip=unzipSync(source);
  assert.ok(initialHash.startsWith(digest));
  const clip=await installMemoryClipboard(context);
  await context.resize(1760,980);await d.scenario(name);
  const original=await d.word(),records=[];
  const note=(step,extra={})=>{records.push({step,...extra});d.record('picture-paper',null,{name,id,initialHash,records})};
  const key=async(k,modifiers=0)=>{await d.press(k,k,{Escape:27,Enter:13,ArrowUp:38,ArrowDown:40,ArrowLeft:37,ArrowRight:39,Delete:46}[k],modifiers);await d.idle()};
  const show=async s=>{await d.observe(s);await d.node(s,'n.scrollIntoView({block:"center",inline:"center",behavior:"instant"})');await d.idle()};
  const has=s=>evaluate('!!'+q(s));
  const gone=s=>until(async()=>!await has(s),'no stale '+s);
  const pointer=async(type,p,button='left',buttons=0)=>call('Input.dispatchMouseEvent',{type,...p,button,buttons,clickCount:1});
  const right=async(id=1)=>{
    await show(frame(id));const pt=await mousePoint(frame(id));
    await pointer('mousePressed',pt,'right',2);await pointer('mouseReleased',pt,'right');await d.observe(item('裁剪图片'));await d.idle();
  };
  const picture=async(id=1)=>get(await d.word(),id);
  const read=async(label,id=1)=>{
    const p=await picture(id),box=await rect(context,frame(id));
    const values=await evaluate('['+q(size('宽'))+'?.valueAsNumber,'+q(size('高'))+'?.valueAsNumber,'+q(action('锁定纵横比'))+'?.ariaPressed]');
    const a={box,values,picture:shape(p)};note(label,a);await shot(label);return a;
  };
  const pass=async(label,change,check,id=1)=>{
    const old=await d.word(),before=signature(old),index=(await d.status()).cursor;
    await change();await until(async()=>(await d.status()).cursor===index+1,label+' one command');
    await d.idle();const w=await d.word(),after=signature(w),p=get(w,id);
    note(label,{before,after,cursor:index+1,picture:shape(p)});assert.notEqual(after,before);
    if(check)await check(p,w,old);
    await d.roundtrip(w=>signature(w)===before,w=>signature(w)===after);
    note(label+'-history',{undo:index,redo:index+1});return p;
  };
  const reset=async w=>{await d.history('撤销');await until(async()=>signature(await d.word())===signature(w),'restored');await d.idle()};
  const save=async(label,id=1)=>{
    const before=await d.word();await saveDocument();
    const bytes=readFileSync(path),saved=unzipSync(bytes);
    for(const file of ['word/styles.xml','word/numbering.xml'])assert.deepEqual(saved[file],zip[file]);
    if(out)writeFileSync(join(out,'saved-'+label+'.docx'),bytes);
    await reopenSavedOffice(name,'.document-body .office-page');await d.idle();
    const after=await d.word();assert.deepEqual(snapshot(after),snapshot(before));
    note(label+'-reopen',{sha:sha(bytes),before:signature(before),after:signature(after),picture:shape(get(after,id))});
    if(get(after,id))await show(frame(id));
    await shot(label+'-reopen');return saved;
  };
  const edit=async()=>{const edit='button.document-mode[aria-label="编辑"]';if(await has(edit))await d.click(edit);await d.observe('.document-body[data-word-paper-editor]')};
  const lock=async(enabled,id=1)=>{
    await d.selected(String(id));const sel=action('锁定纵横比');
    if(await d.node(sel,'n.ariaPressed')!==String(enabled)){
      await pass('lock-'+id+'-'+enabled,()=>d.tool('锁定纵横比'),p=>assert.equal(!!p.lockAspect,enabled),id);
      await d.selected(String(id));
    }
    await d.observe(sel+'[aria-pressed="'+enabled+'"]');
  };
  const dragStart=async(selector,x,y)=>{
    const from=await mousePoint(selector),to={x:from.x+x,y:from.y+y};
    await pointer('mousePressed',from,'left',1);await pointer('mouseMoved',to,'left',1);await d.idle();
    const end=async()=>{await pointer('mouseReleased',to);await d.idle()};
    return {from,to,end};
  };
  note('open',{images:original.blocks.filter(b=>b.type==='image').map(shape),projection:signature(original)});
  return {...d,pointer,show,has,gone,key,picture,original,clip,note,pass,save,edit,right,lock,dragStart,read,reset,zip};
}
export async function checkSelect(context){
  const d=await open(context,8),pic=frame();
  const cap=d.original.blocks.find(b=>b.text?.includes('图 1')&&b.type==='paragraph');
  const cell='.document-body [data-word-cell] p[data-paragraph]';
  d.note('t362-caption',{caption:cap?.text});
  const pick=async tag=>{
    await d.show(pic);await d.click(pic);await d.observe(tab('picture')+'[aria-selected=true]');
    const tools=await readNode(context,pic,n=>({page:n.closest('[data-document-page]').dataset.documentPage,
      round:[...n.querySelectorAll('.word-picture-resize')].filter(x=>x.getClientRects().length).map(x=>getComputedStyle(x,'::after').borderRadius),
      quick:[...n.querySelectorAll('.word-picture-layout-handle')].filter(x=>x.getClientRects().length).map(x=>x.ariaLabel)}));
    d.note(tag+'-tools',tools);const {values,picture}=await d.read(tag);
    assert.equal(tools.round.length,8);assert.deepEqual(tools.quick,['布局选项','裁剪图片','图片预览','向右旋转 90°','图片转文字']);
    assert.deepEqual(values.slice(0,2),[cm(picture.w),cm(picture.h)]);
  };
  const leave=async(selector,tag)=>{
    await d.show(selector);await d.clickGlyph(selector,1);await d.idle();
    await d.gone(tab('picture'));assert.equal(await d.node(pic,'n.hasAttribute("data-selected")||Array.from(n.querySelectorAll("button")).some(b=>b.getClientRects().length)'),false);
    await context.shot(tag);
  };
  await pick('t362-selected');await leave(para(d.original.blocks[1]),'t362-body');context.passed('UI-T362');
  await pick('o056-chart');assert.ok(cap);await leave(para(cap),'o056-caption');
  await pick('o056-again');await leave(cell,'o056-table');await pick('o056-return');context.passed('UI-O056');
}
function cropTools(context,d){
  const data=()=>context.evaluate('Array.from(document.querySelectorAll(".word-crop-dimensions input"),n=>n.valueAsNumber)');
  const see=async(label,id=1)=>{
    const box=await rect(context,crop(id)),dims=await data();
    const detail=await readNode(context,frame(id),e=>({stage:!!e.querySelector('.word-picture-crop-stage'),handles:e.querySelectorAll('[data-word-crop-handle]').length,
      masked:getComputedStyle(e.querySelector('.word-picture-surface')).visibility}));
    d.note(label,{box,dims,detail});await context.shot(label);
    assert.ok(detail.stage&&detail.handles===8&&detail.masked==='hidden');assert.equal(dims.length,4);
    return {box,dims};
  };
  const enter=async(name,method='side',id=1)=>{
    await d.selected(String(id));
    if(method==='top')await d.tool('裁剪图片');
    else if(method==='context'){await d.right(id);await d.click(item('裁剪图片'))}
    else await d.click(frame(id)+' '+buttons('裁剪图片'));
    await d.observe(crop(id));await d.observe(action('应用裁剪'));await d.observe(action('取消裁剪'));
    return see(name,id);
  };
  return {data,see,enter};
}
export async function checkCrop(context){
  const d=await open(context,8),p=get(d.original),c=cropTools(context,d);
  const first=await c.enter('o061-side');
  await d.key('Escape');await d.gone(crop());await d.observe(frame()+'[data-selected]');
  await d.read('o061-return');context.passed('UI-O061');
  const before=await c.enter('t364-top','top');assert.deepEqual(first.dims,before.dims);
  await d.drag(grip('top'),0,42);
  const trim=await c.see('t366-release');
  close(before.box.h-trim.box.h,42,.5);assert.equal(trim.dims[0],cm(p.width));assert.ok(trim.dims[1]<cm(p.height));
  const gesture=await d.dragStart(grip('bottom'),0,-26);
  const during=await c.see('t365-moving');assert.ok(during.box.h<trim.box.h);
  await d.key('Escape');await gesture.end();const kept=await c.see('t365-retained');assert.deepEqual(trim.dims,kept.dims);
  assert.equal(signature(await d.word()),signature(d.original));context.passed('UI-T365');
  const p1=await d.pass('t366-escape',()=>d.key('Escape'),async p=>{
    await d.gone(crop());assert.equal(cm(p.height),trim.dims[1]);assert.ok(p.crop.top>0);await context.shot('t366-applied');
  });
  await d.reset(d.original);await d.selected();await d.read('t366-restored');
  await d.history('重做');await context.until(async()=>cm((await d.picture()).height)===cm(p1.height),'trim redo');await d.idle();
  await d.save('t366');context.passed('UI-T364','UI-T366');await d.edit();
  const start=await c.enter('o067-menu','context');await d.drag(pan(),0,12);
  const moved=await c.see('o067-pan');assert.notDeepEqual(moved.dims,start.dims);
  await d.pass('o067-crop',()=>d.tool('应用裁剪'));const again=await c.enter('o067-return','context');
  assert.deepEqual(moved.dims,again.dims);await d.tool('取消裁剪');await d.save('o067');context.passed('UI-O067');
}

export async function checkCropPair(context){
  const d=await open(context,34),c=cropTools(context,d);
  const field=name=>'.word-crop-dimensions input[aria-label="'+name+'"]';
  const first=await c.enter('t364-pair-side');
  const trial=await d.dragStart(grip('right'),-32,0);await c.see('j043-drag');
  await d.key('Escape');await trial.end();assert.deepEqual(await c.data(),first.dims);
  const demo=async label=>{
    const w=await c.data();await d.drag(grip('right'),-32,0);
    const a=await c.see(label+'-trim');await d.drag(pan(),-12,0);const b=await c.see(label+'-pan');
    assert.ok(a.dims[0]<w[0]);close(a.dims[0],w[0]-32*2.54/96,.03);assert.equal(a.dims[0],b.dims[0]);
    assert.ok(b.dims[2]>a.dims[2]);return b;
  };
  const trial2=await demo('t368');await d.tool('取消裁剪');await d.gone(crop());
  assert.equal(signature(await d.word()),signature(d.original));await d.read('t368-original');context.passed('UI-T368');
  await c.enter('t369-box','top');const min=await d.node(field('裁剪宽度'),'Number(n.min)');
  assert.ok(min>0);await d.change(field('裁剪宽度'),0);assert.equal((await c.data())[0],min);
  await d.change(field('裁剪宽度'),first.dims[0]-.4);await d.change(field('裁剪高度'),first.dims[1]-.6);
  await d.change(field('上偏移'),.3);assert.equal((await c.data())[3],.3);
  const dims=await c.see('t369-offset');close(dims.box.w*2.54/96,dims.dims[0],.025);
  await d.change('.word-crop-dimensions select','source');await d.observe(field('原图宽度')+'[readonly]');
  assert.equal((await c.data())[3],-.3);await c.see('t369-source');await d.tool('取消裁剪');context.passed('UI-T369');
  await c.enter('t364-pair-top','top');let result=await demo('j043');assert.deepEqual(result.dims,trial2.dims);
  const save=async(name,action)=>{
    const after=await d.pass(name,action,async(p,w)=>{await d.gone(crop());assert.ok(p.crop.left>0&&p.crop.right>0);
      assert.deepEqual(shape(get(w,2)),shape(get(d.original,2)))});
    assert.equal(cm(after.width),result.dims[0]);await d.save(name);await d.edit();
    const view=await c.enter(name+'-again','top');assert.deepEqual(view.dims,result.dims);await d.tool('取消裁剪');
  };
  await save('t367-enter',()=>d.key('Enter'));context.passed('UI-T364','UI-J043');
  const re=await c.enter('t367-restore');const h=await rect(context,grip('right'));
  await d.drag(grip('left'),-100,0);await d.drag(grip('right'),100,0);const restored=await c.see('t367-full');
  d.note('t367-source-check',{re,h});assert.ok(restored.dims[0]>first.dims[0]);
  await d.pass('t367-reset',()=>d.tool('应用裁剪'));await c.enter('t367-start');result=await demo('t367-button');await save('t367-apply',()=>d.tool('应用裁剪'));context.passed('UI-T367');
}

async function typeDim(context,d,axis,value,tag){
  await d.selected();const s=size(axis),before=await d.picture();
  const expected=value==='up'?cm(axis==='宽'?before.width:before.height)+.01:value;
  const changed=await d.pass(tag,async()=>{
    await d.click(s);
    if(value==='up')await d.key('ArrowUp');
    else{await d.node(s,'n.select()');await d.typing(String(value));await d.idle()}
    await d.key('Enter');
  });
  await d.selected();const actual=await d.read(tag+'-after');
  d.note(tag+'-geometry',{actual,expected});
  close(cm(axis==='宽'?changed.width:changed.height),expected,.005);
  assert.deepEqual(actual.values.slice(0,2),[cm(changed.width),cm(changed.height)]);
  close(actual.box.w,changed.width/.75,.8);close(actual.box.h,changed.height/.75,.8);
  return changed;
}
async function resizePic(context,d,tag,x,y,dx,dy,locked){
  const previous=await d.picture();await d.lock(locked);
  await d.selected();const before=await rect(context,frame());
  const drag=await d.dragStart(resize(x,y),dx,dy);const preview=await rect(context,frame());
  d.note(tag+'-geometry',{locked,before,preview,from:drag.from,to:drag.to});await context.shot(tag+'-preview');
  const result=await d.pass(tag,drag.end);
  if(locked)close(result.width/result.height,previous.width/previous.height,.001);
  else if(!y)assert.equal(result.height,previous.height);else if(!x)assert.equal(result.width,previous.width);
  await d.selected();const {box,values}=await d.read(tag+'-commit');close(box.w,preview.w,1);close(box.h,preview.h,1);
  assert.deepEqual(values.slice(0,2),[cm(result.width),cm(result.height)]);
  return result;
}
export async function checkWidth(context){
  const d=await open(context,34),p=get(d.original);
  await d.lock(true);const status=await d.status();
  await d.selected('2');await d.read('t372-other',2);const other=await d.node(action('锁定纵横比'),'n.ariaPressed');
  await d.selected();const origin=await d.read('t372-return');assert.equal(origin.values[2],'true');
  assert.equal((await d.status()).cursor,status.cursor);d.note('t372-state',{other,status});
  const min=await d.node(size('宽'),'Number(n.min)');assert.ok(min>0);
  const low=await typeDim(context,d,'宽',min,'t370-min');
  assert.ok(low.width>0&&low.height>0);await d.reset(d.original);
  const scale=await typeDim(context,d,'宽',5.4,'t370-width');
  close(scale.width/scale.height,p.width/p.height,.001);
  const edited=await resizePic(context,d,'t370-side',1,0,25,0,true);
  await d.lock(false);const independent=await typeDim(context,d,'宽',5.78,'t370-free');assert.equal(independent.height,edited.height);
  const step=await typeDim(context,d,'宽','up','t370-step');
  await d.selected('2');await d.selected();const back=await d.read('t370-stable');assert.equal(back.values[0],5.79);
  assert.equal(step.height,independent.height);await d.save('t370');context.passed('UI-T370');
}
export async function checkHeight(context){
  const d=await open(context,34),orig=get(d.original);
  assert.equal(orig.lockAspect,true);assert.equal(get(d.original,2).lockAspect,true);
  await d.lock(false);const n=(await d.status()).cursor;
  const tall=await typeDim(context,d,'高',3.22,'t371-height');assert.equal(tall.width,orig.width);
  await d.lock(true);await d.selected('2');const other=await d.read('t372-second',2);
  await d.selected();const back=await d.read('t372-first');assert.equal(back.values[2],'true');assert.equal(other.values[2],'true');
  assert.equal((await d.status()).cursor,n+2);
  const corner=await resizePic(context,d,'j040-corner',1,1,22,13,true);
  const side=await resizePic(context,d,'j040-free',1,0,-21,0,false);
  assert.equal(side.height,corner.height);assert.equal(side.placement,'inline');
  assert.deepEqual(shape(get(await d.word(),2)),shape(get(d.original,2)));
  await d.selected('2');await d.selected();assert.equal(await d.node(action('锁定纵横比'),'n.ariaPressed'),'false');
  const z=await d.save('t371'),locks=zip=>Buffer.from(zip['word/document.xml']).toString().match(/<a:(?:picLocks|graphicFrameLocks)\b[^>]*>/g);
  d.note('t372-xml',{locks:locks(z),source:locks(d.zip)});assert.equal(locks(z).filter(lock=>lock.includes('noChangeAspect="1"')).length,1);
  await d.edit();await d.selected();assert.equal((await d.read('t372-unlocked')).values[2],'false');
  await d.selected('2');assert.equal((await d.read('t372-locked',2)).values[2],'true');
  context.passed('UI-T371','UI-T372','UI-J040');
}

export async function checkPreview(context){
  const d=await open(context,8),dialog='dialog.word-picture-preview[open]';
  await d.selected();
  const page=()=>d.node(frame(),'[n.closest("[data-document-page]").dataset.documentPage,n.closest(".document-body").scrollTop]');
  for(const [label,route] of [['o062','side'],['o068','context']]){
    const start=await page();
    if(route==='context'){await d.right();await d.click(item('预览'))}
    else await d.click(frame()+' '+buttons('图片预览'));
    await d.observe(dialog);const content=dialog+' .word-picture-surface';
    const initial=await rect(context,content);await d.click(dialog+' '+buttons('放大预览'));const larger=await rect(context,content);
    close(larger.w,initial.w*1.25,.6);await context.shot(label+'-large');
    await d.click(dialog+' '+buttons('缩小预览'));close((await rect(context,content)).w,initial.w,.5);
    if(route==='context')await d.click(dialog+' '+buttons('关闭预览'));else await d.key('Escape');
    await d.gone('dialog.word-picture-preview');assert.deepEqual(await page(),start);
    assert.equal(await d.node(frame(),'n.hasAttribute("data-selected")'),true);
    d.note(label+'-scale',{start,initial,larger,end:await page()});await d.read(label+'-return');
    assert.deepEqual(shape(await d.picture()),shape(get(d.original)));
  }
  context.passed('UI-O062','UI-O068');
}
export async function checkRotate(context){
  const d=await open(context,8),p=get(d.original);
  const left='向左旋转 90°',right='向右旋转 90°';
  const menu=async via=>{
    await d.selected();
    if(via==='context'){await d.right();await context.shot('o069-menu');await d.click(item('旋转'))}
    else await d.tool('旋转');
    await d.observe(item(left));await d.observe(item(right));await context.shot('o069-'+via);
  };
  await menu('context');await d.key('Escape');await d.key('Escape');assert.equal(signature(await d.word()),signature(d.original));
  await menu('ribbon');await d.key('Escape');context.passed('UI-O069');
  const quarter=async(via,angle,expected,tag)=>{
    await d.selected();
    const start=await rect(context,frame());
    if(via!=='side')await menu(via);
    const result=await d.pass(tag,()=>d.click(via==='side'?frame()+' '+buttons(right):item(angle)));
    assert.equal(result.rotation??0,expected);
    assert.deepEqual([result.crop,result.width,result.height,result.alt],[p.crop,p.width,p.height,p.alt]);
    assert.deepEqual((await d.word()).blocks.filter(b=>b.type==='paragraph').map(b=>b.text),d.original.blocks.filter(b=>b.type==='paragraph').map(b=>b.text));
    await d.selected();const now=await d.read(tag+'-paper');
    const xform=await d.node(frame()+' .word-picture-surface','n.style.transform');
    d.note(tag+'-transform',{xform,start,frame:now.box});
    close(start.w,now.box.w,.5);close(start.h,now.box.h,.5);
  };
  for(const [i,angle] of [270,180,90,0].entries())await quarter('ribbon',left,angle,'o138-'+i);
  await quarter('ribbon',right,90,'o139-right');await quarter('ribbon',left,0,'o139-left');
  await quarter('side',right,90,'o063-side');
  await d.save('o063');context.passed('UI-O138','UI-O139','UI-O063');
}

function prepareLocalPicture(context,id) {
  const other=unzipSync(readFileSync(join(context.project,files[id===8?34:8][0])));
  const png=other['word/media/image1.png'],file='alternate-picture.png';
  writeFileSync(join(context.project,file),png,{flag:'wx'});
  return {file,png};
}
async function replacement(context,id){
  const d=await open(context,id),{file,png}=prepareLocalPicture(context,id);
  const p=get(d.original),omitted=p=>({...shape(p),resource:undefined});
  const info=b=>[Buffer.from(b).readUInt32BE(16),Buffer.from(b).readUInt32BE(20)];
  const [w,h]=info(png),[a,b]=info(d.zip['word/media/image1.png']);assert.notEqual(w*b,h*a);
  d.note('assets',{before:[a,b],after:[w,h],mediaHash:sha(png)});
  const route=async right=>{
    await d.selected();
    if(right){await d.right();await d.click(item('更改图片'));await d.click(item('本地图片'))}
    else await d.tool('替换图片');
    await d.observe(d.picker);
  };
  for(const label of (id===8?['o076','o087']:['t363'])){
    const old=await d.word(),status=(await d.status()).cursor;
    await route(label==='o076');await d.key('Escape');await d.gone(d.picker);
    await d.observe(frame()+'[data-selected]');
    assert.equal(signature(await d.word()),signature(old));assert.equal((await d.status()).cursor,status);
    await d.read(label+'-cancel');await route(label==='o076');
    const next=await d.pass(label,()=>d.pick(file),(p,word,old)=>{
      assert.deepEqual(omitted(p),omitted(get(old)));
      assert.deepEqual(snapshot(word).filter(v=>v.id!=='1'),snapshot(old).filter(v=>v.id!=='1'));
    });
    assert.notEqual(next.resourceId,p.resourceId);
    await d.selected();await d.read(label+'-replaced');
    if(label==='o076')await d.reset(d.original);
  }
  const zip=await d.save(id===8?'o087':'j044');
  const media=Object.keys(zip).filter(path=>path.startsWith('word/media/')&&zip[path].length);
  assert.ok(media.some(path=>sha(zip[path])===sha(png)));
  if(id===34){
    assert.deepEqual(zip['word/media/image1.png'],d.zip['word/media/image1.png']);await d.show(frame(2));await context.shot('j044-second');
    context.passed('UI-J044','UI-T363');
  }else context.passed('UI-O076','UI-O087');
}
export const checkReplace=context=>replacement(context,34);
export const checkChange=context=>replacement(context,8);

const parentOf=(w,id=1)=>w.blocks.find(p=>p.runs?.some(r=>r.image?.drawingId===String(id)))?.id;
const paneOption=(id=1)=>'[data-word-object="'+id+'"] .word-object-name';
async function pane(context,d){
  await d.click(tab('view'));await d.tool('选择窗格');
  return async(id=1)=>{
    await d.click(paneOption(id));await d.observe(tab('picture')+'[aria-selected=true]');
    await d.observe(frame(id)+'[data-selected]');await d.show(frame(id));
  };
}
async function wrapStep(context,d,choose,label,name,value,behind=false,points=0,route='ribbon'){
  await choose();
  const button=frame()+' '+buttons('布局选项');
  if(route==='ribbon')await d.tool('文字环绕');
  else if(route==='side')await d.click(button);
  else{await d.right();await d.click(item('文字环绕'))}
  await d.observe(item(name));await context.shot(label+'-menu');
  const current=parentOf(await d.word());
  const p=await d.pass(label,async()=>{
    if(route==='ribbon'&&!await d.has(item(name)))await d.tool('文字环绕');
    await d.click(item(name));
  },(p,w)=>{
    assert.deepEqual([p.placement,p.anchor?.wrap,!!p.anchor?.behindText,p.anchor?.polygon?.points?.length??0,parentOf(w)],
      [value?'floating':'inline',value,behind,points,current]);assert.ok(current);
  });
  await choose();await d.read(label+'-paper');
  const layout=await readNode(context,frame(),n=>{
    const wrap=n.closest('[data-document-page]'),box=n.getBoundingClientRect(),rows=[];
    for(const e of wrap.querySelectorAll('p[data-paragraph]')){
      const b=e.getBoundingClientRect();
      if(b.top>box.bottom+60||b.bottom<box.top-60)continue;
      const r=document.createRange();r.selectNodeContents(e);
      rows.push({p:e.dataset.paragraph,lines:[...r.getClientRects()].filter(l=>l.width>6).map(v=>[v.left,v.top,v.right,v.bottom].map(Math.round))});
    }
    return {plane:n.closest('[data-word-float-plane]')?.dataset.wordFloatPlane,rows};
  });
  d.note(label+'-text',{parent:current,...layout});return p;
}
export async function checkWrap(context){
  const d=await open(context,35),choose=await pane(context,d);
  for(const [i,args] of [
    ['穿越型','through',false,9],['紧密型','tight',false,9],['四周型','square'],['上下型','top-bottom'],
    ['衬于文字下方','none',true],['浮于文字上方','none'],['嵌入型',undefined],['四周型','square'],
    ['紧密型','tight',false,9],
  ].entries())await wrapStep(context,d,choose,'t376-'+i,...args);
  await d.save('t376');context.passed('UI-T376');
}
export async function checkSide(context){
  const d=await open(context,35),choose=await pane(context,d),p=get(d.original);
  const angle=async(label,command,deg)=>{
    await choose();
    const current=await d.pass(label,command,p=>assert.equal(p.rotation??0,deg));
    assert.deepEqual({...shape(current),rotation:0},{...shape(p),rotation:0});await choose();await d.read(label+'-result');
    assert.equal(await d.node(frame(),'n.querySelectorAll(".word-picture-resize").length'),8);
  };
  await angle('t374-quarter',()=>d.click(frame()+' '+buttons('向右旋转 90°')),90);
  await angle('t374-custom',async()=>{
    await d.tool('旋转图片');const n='.form-popover form input[type=number]';await d.observe(n);
    await d.node(n,'(n.value="32.5",n.form.requestSubmit())');
  },32.5);
  await angle('t375-restore',()=>d.tool('还原初始旋转'),0);
  const check=async name=>{
    await choose();await d.click(frame()+' '+buttons('布局选项'));
    await d.observe(item(name)+'[aria-checked=true]');await context.shot('j045-checked-'+name);await d.key('Escape');
  };
  await wrapStep(context,d,choose,'j045-square','四周型','square',false,0,'side');await check('四周型');
  const other=await d.word();
  await wrapStep(context,d,choose,'j045-tight','紧密型','tight',false,9,'side');await check('紧密型');
  await d.reset(other);await check('四周型');
  const s=para({id:parentOf(other)});await d.clickGlyph(s,3);await d.gone(frame()+'[data-selected]');await context.shot('j045-return');
  await d.save('t375');context.passed('UI-T374','UI-T375','UI-J045');
}

export async function checkDrop(context){
  const d=await open(context,34),c=cropTools(context,d),old=get(d.original,2);
  await d.selected();await d.read('j039-first');
  await d.right(2);await d.click(item('裁剪图片'));await d.observe(crop(2));await d.gone(frame()+'[data-selected]');
  const next=await c.see('j039-second',2);assert.deepEqual(next.dims.slice(0,2),[cm(old.width),cm(old.height)]);
  assert.equal(await d.node(frame(),'Array.from(n.querySelectorAll(".word-picture-resize,.word-picture-layout-handle")).some(b=>b.getClientRects().length>0)'),false);
  await d.tool('取消裁剪');await d.gone(crop(2));await d.selected('2');const pt=await context.mousePoint(frame(2)+' '+buttons('裁剪图片'));
  const text=d.original.blocks.find(b=>b.type==='paragraph'&&b.text?.length>6);
  await d.clickGlyph(para(text),2);await d.gone(frame(2)+'[data-selected]');await d.pointer('mousePressed',pt,'left',1);await d.pointer('mouseReleased',pt);await d.idle();
  await d.gone('.word-picture-crop-box');assert.equal(signature(await d.word()),signature(d.original));await context.shot('j039-click-old');context.passed('UI-J039');
}
export async function checkContext(context){
  const d=await open(context,8),p=get(d.original),caption=d.original.blocks.find(b=>b.text?.includes('图 1')&&b.type==='paragraph');
  await d.selected();await d.right();await d.click(item('设置对象格式…'));
  const s='.word-inspector-fields .word-inspector-number input[aria-label="宽度"]';
  await d.observe(s);close(await d.node(s,'n.valueAsNumber'),p.width);
  close(await d.node(s.replace('宽度','高度'),'n.valueAsNumber'),p.height);
  await d.observe('.word-picture-property-tools '+buttons('图片样式'));await d.read('o084-properties');
  await d.clickGlyph(para(caption),1);await d.gone('.word-picture-property-tools');await context.shot('o084-text');
  context.passed('UI-O084');
  await d.selected();const original=await rect(context,para(caption));
  await d.right();await context.shot('o074-delete');
  await d.pass('o074',()=>d.click(item('删除')),async(p,w)=>{
    assert.ok(!p);await d.gone(frame());assert.deepEqual(snapshot(w),snapshot(d.original).filter(v=>!v.id));
    const after=await rect(context,para(caption));d.note('o074-caption',{original,after});await context.shot('o074-removed');
  });
  await d.save('o074');context.passed('UI-O074');
}

const presets='.word-picture-presets';
async function gallery(context,d,label,ratio=false) {
  await d.selected();await d.tool('裁剪选项');await d.observe(presets);
  if(ratio)await d.click(presets+' [role=tab]:nth-child(2)');
  await d.observe(presets+' [role=tab]:nth-child('+(ratio?2:1)+')[aria-selected=true]');
  await context.shot(label+'-presets');
}
export async function checkRatio(context){
  const d=await open(context,8),c=cropTools(context,d);
  await gallery(context,d,'o102',true);
  const ratios=await d.node('.word-picture-ratios','[...n.querySelectorAll("button")].map(b=>b.textContent)');
  const select=ratio=>d.click('.word-picture-ratios button:nth-child('+(ratios.indexOf(ratio)+1)+')');
  d.note('o102-ratios',{ratios});assert.ok(ratios.includes('1:1')&&ratios.includes('16:9'));
  await select('1:1');await d.observe(crop());
  const first=await c.see('o102-initial');close(first.box.w,first.box.h,.1);
  await d.drag(grip('left'),28,0);const second=await c.see('o102-trim');close(second.box.w,second.box.h,.1);assert.ok(second.box.w<first.box.w);
  await d.key('Escape');await d.gone(crop());assert.equal(signature(d.original),signature(await d.word()));await d.read('o102-cancelled');
  await gallery(context,d,'o102-wide',true);await select('16:9');await d.observe(crop());
  await d.drag(grip('bottom-right'),-25,-9);const third=await c.see('o102-wide');close(third.box.w/third.box.h,16/9,.002);
  const saved=await d.pass('o102',()=>d.tool('应用裁剪'));close(saved.width/saved.height,16/9,.002);
  await d.save('o102');context.passed('UI-O102');
}
async function mask(context,d,label,preset){
  await gallery(context,d,label);
  const button=presets+' [data-word-picture-preset="'+preset+'"]';
  await d.show(button);await context.shot(label+'-target');
  const p=await d.pass(label,()=>d.click(button));
  assert.equal(p.cropShape,preset==='rect'?undefined:preset);
  if(preset!=='rect'){
    const s=frame()+' [data-word-picture-mask="'+preset+'"]';
    await d.observe(s);assert.ok(await d.node(s,'getComputedStyle(n).maskImage.startsWith("url(")'));
  }
  await d.selected();await d.read(label+'-masked');return p;
}
export async function checkQuick(context){
  const d=await open(context,8),c=cropTools(context,d);
  await c.enter('o095-main','top');await d.drag(grip('left'),40,0);
  const first=await d.pass('o095-main',()=>d.tool('应用裁剪'));assert.ok(first.crop.left>1);await d.gone(crop());
  await gallery(context,d,'o095');await d.key('Escape');await d.gone(presets);await d.reset(d.original);
  await mask(context,d,'o101','ellipse');
  await c.enter('o101-reframe','top');await d.drag(grip('right'),-38,0);
  const changed=await d.pass('o101-trim',()=>d.tool('应用裁剪'));assert.equal(changed.cropShape,'ellipse');
  const zip=await d.save('o101');assert.deepEqual(zip['word/media/image1.png'],d.zip['word/media/image1.png']);
  await d.edit();await d.selected();await c.enter('o101-recover');
  await d.drag(grip('right'),70,0);await d.pass('o101-full',()=>d.tool('应用裁剪'));
  const p=await mask(context,d,'o101-restore','rect');
  close(p.width,get(d.original).width);assert.equal(p.resourceId,get(d.original).resourceId);
  await d.save('o101-restore');context.passed('UI-O095','UI-O101');
}

export async function checkCorner(context){
  const d=await open(context,8),p=get(d.original),caption=d.original.blocks.find(b=>b.text?.includes('图 1')&&b.type==='paragraph');
  await d.selected();const original=await d.read('o098-open');
  assert.deepEqual(original.values,[15.37,6.35,'true']);
  const gap=async()=>{const b=await rect(context,frame());return (await rect(context,para(caption))).y-b.y-b.h};
  const before=await gap();await d.drag(resize(),32,12,true);close(await gap(),before,.5);
  assert.equal(signature(d.original),signature(await d.word()));await d.read('o057-cancel');
  const locked=await resizePic(context,d,'o057-corner',1,1,-25,-16,true);
  await d.lock(false);const side=await resizePic(context,d,'o057-side',1,0,-28,0,false);
  assert.equal(locked.height,side.height);
  const rotate=frame()+' .word-picture-rotate';
  await d.selected();const box=await rect(context,frame());await d.drag(rotate,90,28,true);
  assert.equal((await d.picture()).rotation,p.rotation);await d.observe(frame()+' .word-picture-angle-value[hidden]');
  const gesture=await d.dragStart(rotate,115,41),angle=parseFloat(await d.node(frame()+' .word-picture-angle-value','n.textContent'));
  const theta=pt=>Math.atan2(pt.y-box.y-box.h/2,pt.x-box.x-box.w/2)*180/Math.PI;
  close(angle,theta(gesture.to)-theta(gesture.from),.7);await context.shot('o058-moving');
  const turn=await d.pass('o058',gesture.end);close(turn.rotation,angle,.2);
  await d.selected();await d.read('o058-turned');await d.observe(frame()+' .word-picture-angle-value[hidden]');
  await d.save('o058');context.passed('UI-O057','UI-O058');
}
export async function checkColor(context){
  const d=await open(context,8),p=get(d.original);
  const check=async name=>{
    await d.selected();await d.tool('图片颜色');await d.observe(item(name)+'[aria-checked=true]');
    await context.shot(name==='自动'?'o121-auto':'o122-gray');
  };
  await check('自动');await d.pass('o122-gray',()=>d.click(item('灰度')),p=>assert.equal(p.pictureStyle.grayscale,true));
  await check('灰度');await d.key('Escape');
  const filter=()=>d.node(frame()+' img','getComputedStyle(n).filter');
  assert.match(await filter(),/grayscale/);
  await typeDim(context,d,'宽',9,'o099-shrink');await d.selected();
  const restored=await d.pass('o099',()=>d.tool('还原初始尺寸'));
  assert.equal(restored.pictureStyle.grayscale,true);close(restored.width,p.width);close(restored.height,p.height);
  await d.selected();await d.read('o099-restored');await d.save('o099');await d.edit();
  await check('灰度');if(!await d.has(item('自动')))await d.tool('图片颜色');await d.pass('o121-auto',()=>d.click(item('自动')),p=>assert.ok(!p.pictureStyle?.grayscale));
  await check('自动');await d.key('Escape');assert.doesNotMatch(await filter(),/grayscale/);await d.save('o121');
  context.passed('UI-O099','UI-O121','UI-O122');
}

export async function checkDims(context){
  const d=await open(context,8),p=get(d.original);
  await d.selected();const first=await d.read('o098-lock');assert.deepEqual(first.values,[15.37,6.35,'true']);
  const width=await typeDim(context,d,'宽',12.34,'o097-width');
  close(width.width/width.height,p.width/p.height,.001);
  const step=await typeDim(context,d,'宽','up','o097-step');
  const height=await typeDim(context,d,'高',4.66,'o096-height');
  close(height.width/height.height,step.width/step.height,.001);
  const next=await typeDim(context,d,'高','up','o096-step');
  await d.lock(false);const free=await typeDim(context,d,'宽',11.22,'o098-free-width');assert.equal(free.height,next.height);
  const other=await typeDim(context,d,'高',4.23,'o098-free-height');assert.equal(other.width,free.width);
  await d.selected();const h=size('高');await d.click(h);await d.node(h,'n.select()');await d.typing('400');
  assert.equal(await d.node(h,'n.validity.rangeOverflow'),true);await context.shot('o096-invalid');await d.key('Enter');
  await context.until(async()=>await d.node(h,'n.valueAsNumber')===4.23,'invalid input restored');assert.deepEqual(shape(await d.picture()),shape(other));
  await d.save('o098');await d.edit();await d.selected();assert.deepEqual((await d.read('o098-reselected')).values,[11.22,4.23,'false']);
  context.passed('UI-O096','UI-O097','UI-O098');
}
export async function checkFlip(context){
  const d=await open(context,8);
  for(const [title,key,tag,scale] of [['水平翻转','flipH','o140','scale(-1, 1)'],['垂直翻转','flipV','o141','scale(1, -1)']]){
    for(const apply of [true,false]){
      await d.selected();await d.tool('旋转');
      const changed=await d.pass(tag+apply,()=>d.click(item(title)));
      assert.deepEqual(shape(changed),{...shape(get(d.original)),[key]:apply});
      await d.selected();const transform=await d.node(frame()+' .word-picture-surface','n.style.transform');
      d.note(tag+'-transform',{apply,transform});assert.equal(transform.includes(scale),apply);
      await d.read(tag+'-'+apply);
      if(apply){await d.save(tag);await d.edit()}
    }
  }
  await d.save('o141-restore');context.passed('UI-O140','UI-O141');
}

export async function checkInline(context){
  const d=await open(context,34),p=get(d.original);
  const parts=()=>readNode(context,frame(),n=>{
    const p=n.closest('p[data-paragraph]'),l=new Range(),r=new Range();
    l.selectNodeContents(p);l.setEndBefore(n);r.selectNodeContents(p);r.setStartAfter(n);
    return {id:p.dataset.paragraph,left:l.toString(),right:r.toString()};
  });
  const original=await parts();let expected={...original};
  for(const [tag,key,char] of [['left','ArrowLeft','左'],['right','ArrowRight','右']]){
    await d.selected();await d.read('j038-'+tag);
    assert.equal(await d.node(frame(),'n.querySelectorAll(".word-picture-resize").length'),8);
    await d.key(key);await d.gone(frame()+'[data-selected]');
    assert.equal((await d.cursor()).id,original.id);
    if(tag==='left')expected.left+=char;else expected.right=char+expected.right;
    const current=await d.pass('j038-'+tag,()=>d.typing(char));assert.deepEqual(shape(current),shape(p));
    const now=await parts();assert.deepEqual(now,expected);d.note('j038-'+tag+'-parts',now);
  }
  const zip=await d.save('j038');assert.deepEqual(zip['word/_rels/document.xml.rels'],d.zip['word/_rels/document.xml.rels']);
  assert.match(Buffer.from(zip['word/document.xml']).toString(),/左<\/w:t>[\s\S]*?<wp:inline\b[\s\S]*?<wp:docPr id="1"[\s\S]*?<\/wp:inline>[\s\S]*?<w:t[^>]*>右/u);
  assert.deepEqual(await parts(),expected);context.passed('UI-J038');
}
export async function checkLocked(context){
  const d=await open(context,151),id=2,handle=frame(id)+' button[aria-label="图片锚点已锁定"][disabled]';
  await d.show(frame(id));await d.click(frame(id)+' img');await d.observe(handle);
  const before=(await d.status()).cursor,source=await d.node(frame(id),'n.dataset.wordFloatingAnchor');
  const pt=await context.mousePoint(handle);
  const other=d.original.blocks.find(b=>b.type==='paragraph'&&b.text?.trim()&&b.id!==source);
  const to=await context.mousePoint(para(other));await d.pointer('mousePressed',pt,'left',1);await d.pointer('mouseMoved',to,'left',1);
  await d.idle();await context.shot('j049-attempt');await d.pointer('mouseReleased',to);await d.idle();
  assert.equal((await d.status()).cursor,before);assert.equal(await d.node(frame(id),'n.dataset.wordFloatingAnchor'),source);
  assert.equal(signature(await d.word()),signature(d.original));
  const select=await pane(context,d);await select(2);await d.observe('[data-word-object="2"] [aria-label="锚点已锁定"]');
  d.note('j049-lock',{source,pt,to,before,after:(await d.status()).cursor});await d.read('j049-locked',2);
  const move=await d.dragStart(frame(id)+' img',17,14);
  const changed=await d.pass('j049-move',move.end,(p,w)=>assert.equal(parentOf(w,id),parentOf(d.original,id)),id);
  assert.notDeepEqual(changed.anchor,get(d.original,id).anchor);await d.save('j049',2);
  context.passed('UI-J049');
}
export async function checkInsert(context){
  const d=await open(context,8),{file,png}=prepareLocalPicture(context,8);
  const original=get(d.original),caption=d.original.blocks.find(b=>b.text?.includes('图 1')&&b.type==='paragraph');
  await d.selected();await d.clickGlyph(para(caption),1);
  const key=process.env.MOKREW_DOCX_SCENARIO,native=key==='nativeInsertPicture';
  const previous=await d.cursor(),depth=(await d.status()).cursor;
  assert.equal(previous.id,caption.id);assert.equal(previous.offset,1);
  const route=async()=>{
    if(native)await runNativeMenu(context,key,invoke=>invoke('图片','本地图片…'));
    else{await d.click(tab('insert'));await d.tool('图片')}
    await d.observe(d.picker);
  };
  await route();await d.key('Escape');await d.gone(d.picker);assert.equal(signature(await d.word()),signature(d.original));
  assert.equal((await d.status()).cursor,depth);
  await context.shot('o089-cancel');await route();
  let id;await d.pass('o089-insert',()=>d.pick(file),(p,w)=>{
    assert.deepEqual(shape(p),shape(original));
    const images=w.blocks.filter(b=>b.type==='image');assert.equal(images.length,2);
    id=images.find(i=>i.drawingId!=='1').drawingId;assert.notEqual(get(w,id).resourceId,p.resourceId);
  });
  const inserted=await d.word(),bytes=Buffer.from(png),w=bytes.readUInt32BE(16),h=bytes.readUInt32BE(20);
  const src=probe(context,files[8][0]),read=async()=>(await src.read({scope:'drawings',id:String(id)})).item;
  const ast=await read();assert.equal(parentOf(inserted,id),previous.id);
  close(ast.width/ast.height,w/h,.001);
  const runs=inserted.blocks.find(p=>p.id===previous.id).runs;
  const position=runs.findIndex(r=>r.image?.drawingId===String(id));assert.ok(position>=0);
  const prefix=runs.slice(0,position).map(r=>r.text??'').join('');
  assert.equal(prefix,caption.text.slice(0,previous.offset));
  await d.selected(String(id));await d.observe(resize(1,1,id));
  d.note('o089-placement',{w,h,previous,prefix,ast});
  await d.read('o089-new',id);await d.selected();await d.read('o089-original');
  const zip=await d.save('o089',id);assert.deepEqual(zip[get(await d.word(),id).resourceId],png);
  assert.deepEqual(await read(),ast);context.passed(native?'UI-N196':'UI-O089');
}

export async function checkTransfer(context){
  const d=await open(context,8);
  await context.evaluate('('+function(){
    if(!window.__docxMemoryClipboard)throw new Error('This test requires its isolated clipboard');
    const system=navigator.permissions.query.bind(navigator.permissions);
    Object.defineProperty(navigator.permissions,'query',{configurable:true,value:p=>p.name==='clipboard-read'?Promise.resolve({state:'granted'}):system(p)});
    return true;
  }+')()');
  const a=get(d.original);
  const paste=async(label,paraBlock)=>{
    const target=para(paraBlock);await d.show(target);await d.clickGlyph(target,1);
    const pos=await readNode(context,target,n=>{const r=getSelection().getRangeAt(0).getBoundingClientRect();return {x:r.left+1,y:r.top+r.height/2}});
    await d.pointer('mousePressed',pos,'right',2);await d.pointer('mouseReleased',pos,'right');
    await d.idle();await context.shot(label+'-destination');await d.observe(item('粘贴')+':enabled');
    let id;
    await d.pass(label+'-paste',()=>d.click(item('粘贴')),(p,w,old)=>{
      const added=w.blocks.find(b=>b.type==='image'&&!get(old,b.drawingId));
      id=added.drawingId;assert.equal(parentOf(w,id),paraBlock.id);
      const info=p=>[p.width,p.height,p.pictureStyle,p.crop,!!p.lockAspect,p.rotation??0];
      assert.deepEqual(info(added),info(a));
    });
    await d.selected(id);await d.read(label+'-pasted',id);return id;
  };
  await d.selected();await d.right();await d.observe(item('粘贴')+':disabled');await context.shot('o073-empty');
  await d.click(item('复制'));await context.until(async()=>!!(await d.clip.read())['image/png'],'image clipboard available');
  const bytes=Buffer.from((await d.clip.read())['image/png'].base64,'base64');
  assert.equal(sha(bytes),sha(d.zip[a.resourceId]));assert.equal(signature(await d.word()),signature(d.original));
  const id=await paste('o071',d.original.blocks.find(b=>b.type==='paragraph'&&b.text==='设备交接'));
  await d.pass('o071-rotate',()=>d.click(frame(id)+' '+buttons('向右旋转 90°')),(p,w)=>{
    assert.equal(p.rotation,90);assert.deepEqual(shape(get(w)),shape(a));
  },id);
  const png=prepareLocalPicture(context,8).png;
  await d.clip.write({'image/png':{base64:Buffer.from(png).toString('base64')}});
  await d.selected(id);await d.right(id);await d.observe(item('粘贴')+':enabled');await context.shot('o073-enabled');
  await d.pass('o073-replace',()=>d.click(item('粘贴')),(p,w,old)=>{
    assert.notEqual(p.resourceId,get(old,id).resourceId);assert.equal(p.rotation,90);
    assert.equal(w.blocks.filter(b=>b.type==='image').length,2);assert.deepEqual(shape(get(w)),shape(a));
  },id);
  const zip=await d.save('o073',id);assert.equal(sha(zip[get(await d.word(),id).resourceId]),sha(png));
  context.passed('UI-O071','UI-O073');
  await d.edit();await d.selected();await d.right();
  await d.pass('o072-cut',()=>d.click(item('剪切')),async(p,w)=>{
    assert.equal(p,undefined);assert.ok(get(w,id));await d.gone(frame());await context.shot('o072-cut');
  });
  const next=d.original.blocks.find(b=>b.type==='paragraph'&&b.text?.length>12);
  const moved=await paste('o072',next);await d.save('o072',moved);context.passed('UI-O072');
}

export async function checkBack(context){
  const d=await open(context,8),choose=await pane(context,d);
  await choose();const side=frame()+' '+buttons('布局选项');
  await d.click(side);await d.observe(item('嵌入型')+'[aria-checked=true]');
  const names=()=>context.evaluate('Array.from(document.querySelectorAll(".menu[role=menu] button[role^=menuitem]")).map(b=>b.ariaLabel)');
  const modes=await names();assert.equal(modes.length,7);
  await context.shot('o060-current');await d.key('Escape');
  await d.right();await d.click(item('文字环绕'));await d.observe(item('四周型'));
  assert.deepEqual((await names()).slice(-7),modes);await context.shot('o083-current');await d.key('Escape');await d.key('Escape');
  await d.tool('文字环绕');assert.deepEqual(await names(),modes);await d.key('Escape');d.note('o083-three-menus',{modes});
  await wrapStep(context,d,choose,'o132','四周型','square',false,0,'context');
  await d.click(side);await d.observe(item('四周型')+'[aria-checked=true]');await context.shot('o060-square');await d.key('Escape');
  const caption=d.original.blocks.find(b=>b.type==='paragraph'&&b.text?.includes('图 1'));
  const glyphBox=()=>readNode(context,para(caption),node=>{
    const it=document.createTreeWalker(node,NodeFilter.SHOW_TEXT);let n;
    while(n=it.nextNode())if(n.textContent.includes('图')){
      const r=new Range();r.setStart(n,n.textContent.indexOf('图'));r.setEnd(n,n.textContent.indexOf('图')+1);
      const b=r.getBoundingClientRect(),p=node.closest('.office-page').getBoundingClientRect();return {x:b.x-p.x,y:b.y-p.y,end:b.bottom-p.y};
    }
  });
  const bounds=()=>readNode(context,frame(),n=>{const b=n.getBoundingClientRect(),p=n.closest('.office-page').getBoundingClientRect();return {right:b.right-p.x,top:b.top-p.y,bottom:b.bottom-p.y}});
  const full=await glyphBox(),outline=await bounds();assert.ok(full.x>=outline.right-.6);
  await typeDim(context,d,'宽',9.25,'o132-resize');const resized=await glyphBox(),narrow=await bounds();
  assert.ok(resized.x<full.x&&resized.x>=narrow.right-.6);d.note('o132-exclusion',{full,outline,resized,narrow});
  await wrapStep(context,d,choose,'o136','上下型','top-bottom',false,0,'side');
  await d.click(side);await d.observe(item('上下型')+'[aria-checked=true]');await d.key('Escape');
  const bottom=await glyphBox(),b0=await bounds();assert.ok(bottom.y>b0.bottom);
  const beforeMove=await d.word();await d.pass('o136-move',()=>d.drag(frame()+' img',0,48));
  await choose();const moved=await glyphBox(),b1=await bounds();
  d.note('o136-exclusion',{bottom,b0,moved,b1});assert.ok(moved.end<=b1.top && moved.y<bottom.y);await d.read('o136-moved');await d.reset(beforeMove);await d.idle();await d.idle();
  await wrapStep(context,d,choose,'o134','衬于文字下方','none',true);
  const plane=()=>d.node(frame(),'n.closest("[data-word-float-plane]")?.dataset.wordFloatPlane');
  assert.equal(await plane(),'behind');
  const text=d.original.blocks.find(b=>b.type==='paragraph'&&b.text?.includes('图 1'));
  const glyph=para(text);await d.clickGlyph(glyph,1);await d.gone(frame()+'[data-selected]');await d.observe(paneOption()+'[aria-pressed=false]');assert.equal((await d.cursor()).id,caption.id);
  await choose();await d.observe(paneOption()+'[aria-pressed=true]');const pic=await d.read('o146-behind');
  assert.deepEqual(pic.values.slice(0,2),[cm(pic.picture.w),cm(pic.picture.h)]);
  await wrapStep(context,d,choose,'o135','浮于文字上方','none');
  const hit=await readNode(context,frame(),n=>{const r=n.getBoundingClientRect();return n.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2))});
  assert.equal(hit,true);
  await wrapStep(context,d,choose,'o131','嵌入型',undefined);
  for(const label of ['上移一层','下移一层','框选对象'])await d.observe(action(label)+':disabled');
  await d.clickGlyph(glyph,1);await d.gone(frame()+'[data-selected]');assert.equal((await d.cursor()).id,caption.id);await context.shot('o131-inline-again');
  await d.save('o131');context.passed('UI-O060','UI-O083','UI-O131','UI-O132','UI-O134','UI-O135','UI-O136','UI-O146');
}

export async function checkStyle(context){
  const d=await open(context,34),p=get(d.original),alt='.form-popover form textarea',description='阀位 & <A> 12° “入口”';
  await d.selected();await d.tool('替代文本');await d.observe(alt);
  await d.pass('t383',()=>d.node(alt,'(n.value='+JSON.stringify(description)+',n.dispatchEvent(new Event("input",{bubbles:true})),n.form.requestSubmit())'),
    p=>assert.equal(p.alt,description));
  await d.selected();await d.tool('替代文本');await d.observe(alt);assert.equal(await d.node(alt,'n.value'),description);await context.shot('t383-alt');await d.key('Escape');
  const apply=async()=>{
    await d.selected();await d.tool('图片样式');await d.observe(d.modal);
    assert.deepEqual(await d.node(d.modal,'Array.from(n.querySelectorAll("[role=tab]"),t=>t.textContent)'),['填充与线条','效果','图片']);
    await d.fill('borderWidth',2);await d.fill('borderColor','#ae3210');
    await d.click(d.modal+' [role=tab]:nth-child(2)');await d.fill('effect','shadow');
    await d.click(d.modal+' [role=tab]:nth-child(3)');await d.fill('transparency',37.5);
    await context.until(()=>d.node(frame()+' img','n.style.opacity==="0.625"'),'live opacity');
  };
  await apply();await context.shot('t381-preview');await d.key('Escape');await d.gone(d.modal);
  assert.equal(await d.node(frame()+' img','n.style.opacity'),'');assert.ok(!(await d.picture()).pictureStyle);
  await apply();const styled=await d.pass('t381',d.submit);
  assert.equal(styled.pictureStyle.transparency,37.5);assert.equal(styled.pictureStyle.effect,'shadow');assert.equal(styled.pictureStyle.borderColor,'AE3210');
  await typeDim(context,d,'宽',5.1,'t373-scale');await d.selected();
  const restored=await d.pass('t373-reset',()=>d.tool('还原初始尺寸'));assert.deepEqual(shape(restored),shape(styled));await d.selected();
  await d.observe(action('还原初始尺寸')+':disabled');await d.read('t373-reset');await d.save('t381');
  assert.equal(await d.node(frame()+' img','n.style.opacity'),'0.625');assert.equal(await d.node(frame()+' img','n.alt'),description);
  await d.edit();await d.selected();const scaled=await typeDim(context,d,'宽',5.6,'t382-scale');
  await d.selected();const reset=await d.pass('t382-reset',()=>d.tool('重设图片样式'));
  assert.deepEqual(shape(reset),{...shape(scaled),style:undefined});assert.deepEqual(reset.crop,p.crop);
  await d.save('t382');context.passed('UI-T373','UI-T381','UI-T382','UI-T383');
}

export const checkMasks=context=>maskCases(context,false);
export const checkCallout=context=>maskCases(context,true);
async function maskCases(context,callout){
  const d=await open(context,8),p=get(d.original);
  const inspect=async(label,name)=>{
    const data=await readNode(context,frame()+' .word-picture-surface',async node=>{
      const src=new Image();src.src=node.style.maskImage.slice(5,-2);await src.decode();
      const canvas=document.createElement('canvas');canvas.width=220;canvas.height=121;
      const pen=canvas.getContext('2d');pen.drawImage(src,0,0,220,121);
      const pixels=pen.getImageData(0,0,220,121).data;
      const opaque=(x,y)=>pixels[(y*220+x)*4+3]>128;
      let count=0,runs=0,inside=false;
      for(let y=0;y<121;y++){
        for(let x=0;x<220;x++)if(opaque(x,y))count++;
        if(opaque(110,y)!==inside){inside=!inside;if(inside)runs++}
      }
      return {name:node.dataset.wordPictureMask,count,runs,transform:node.style.transform,
        middle:[opaque(3,60),opaque(110,60),opaque(216,60)],corners:[opaque(1,1),opaque(218,1),opaque(1,119),opaque(218,119)]};
    });
    d.note(label+'-alpha',data);
    assert.equal(data.name,name);assert.ok(data.count>100&&data.count<220*121);assert.equal(data.transform,'rotate(0deg)');
    if(name==='mathDivide')assert.equal(data.runs,3);
    if(name==='ellipse')assert.deepEqual(data.corners,[false,false,false,false]);
    if(name==='snip1Rect')assert.deepEqual(data.corners,[true,false,true,true]);
    return data;
  };
  for(const [id,list] of [['o103',['roundRect','snip1Rect','rect']],['o104',['ellipse','heart']],['o105',['leftArrow','rightArrow']],
    ['o106',['mathDivide']],['o107',['flowChartDocument']],['o108',['star5','star8']],['o109',['wedgeRectCallout']]]){
    if((id==='o109')!==callout)continue;
    for(const name of list){
      const label=id+'-'+name,current=await mask(context,d,label,name);
      assert.equal(current.resourceId,p.resourceId);assert.equal(current.rotation,p.rotation);assert.deepEqual(current.crop,p.crop);
      if(name!=='rect')await inspect(label,name);
      if(id==='o107'){await typeDim(context,d,'宽',11.34,'o107-scale');await inspect(label+'-scaled',name)}
      assert.equal((await d.word()).blocks.filter(b=>b.type==='image').length,1);
    }
  }
  const saved=await d.save(callout?'o109':'o108');assert.deepEqual(saved[p.resourceId],d.zip[p.resourceId]);
  if(callout)context.passed('UI-O109');
  else context.passed('UI-O103','UI-O104','UI-O105','UI-O106','UI-O107','UI-O108');
}

export async function checkAnchor(context){
  const d=await open(context,35),choose=await pane(context,d),id=2,s=frame(id);
  const target=d.original.blocks.find(p=>p.text?.startsWith('Transfer the survey marker'));
  const position=()=>readNode(context,s,n=>{
    const box=n.getBoundingClientRect(),page=n.closest('.office-page').getBoundingClientRect();
    return {anchor:n.dataset.wordFloatingAnchor,x:box.left-page.left,y:box.top-page.top};
  });
  const point=()=>readNode(context,s,n=>{
    const bounds=n.getBoundingClientRect();
    for(let x=bounds.left+6;x<bounds.right-4;x+=3)for(let y=bounds.top+6;y<bounds.bottom-4;y+=3){
      const hit=document.elementFromPoint(x,y);
      if(hit&&n.contains(hit)&&!hit.closest('button'))return {x,y};
    }
  });
  await choose(id);const base=await position(),from=await point();assert.ok(from);
  const to={x:from.x-35,y:from.y+32};await d.pointer('mousePressed',from,'left',1);await d.pointer('mouseMoved',to,'left',1);
  await d.observe('.word-floating-drag-ghost');await context.shot('j046-move');
  await d.pass('j046-move',()=>d.pointer('mouseReleased',to),undefined,id);await choose(id);
  const moved=await position();assert.equal(moved.anchor,base.anchor);assert.notEqual(moved.y,base.y);
  const handle=await context.mousePoint(s+' .word-picture-anchor-handle'),box=await rect(context,para(target));
  const landing={x:box.x+20,y:box.y+8};
  await d.pointer('mousePressed',handle,'left',1);await d.pointer('mouseMoved',landing,'left',1);
  await d.observe(para(target)+'[data-word-anchor-target]');await context.shot('j046-target');
  await d.pass('j046-rebind',()=>d.pointer('mouseReleased',landing),undefined,id);await choose(id);
  const bound=await position();assert.equal(bound.anchor,target.id);d.note('j046-bound',{base,moved,bound});
  const prior=d.original.blocks.find(b=>b.id===base.anchor);
  await d.clickGlyph(para(prior),4);await d.pass('j046-paragraph',()=>d.key('Enter'),undefined,id);
  await choose(id);const later=await position();assert.equal(later.anchor,target.id);assert.ok(later.y>bound.y);d.note('j046-follow',{later});
  await d.save('j046',id);context.passed('UI-J046');
}

export async function checkMotion(context){
  const d=await open(context,35),s=frame(2),owner=parentOf(d.original,2);
  await context.resize(1250,700);
  const point=async()=>{await d.show(s);return readNode(context,s,n=>{
    const b=n.getBoundingClientRect();
    for(let x=b.left+8;x<b.right-5;x+=4)for(let y=b.top+8;y<b.bottom-5;y+=4){
      const hit=document.elementFromPoint(x,y);
      if(hit&&n.contains(hit)&&!hit.closest('button'))return {x,y};
    }
  })};
  const start=await point(),root='.document-body',b=await rect(context,root);
  const scroll=()=>d.node(root,'n.scrollTop'),offset=await scroll();
  const end={x:start.x,y:b.y+3};
  await d.pointer('mousePressed',start,'left',1);await d.pointer('mouseMoved',end,'left',1);
  await d.observe('.word-floating-drag-ghost');await context.until(async()=>await scroll()<offset,'upward autoscroll');
  await context.shot('j047-edge');await d.key('Escape');await d.pointer('mouseReleased',end);await d.idle();
  await d.gone('.word-floating-drag,.word-floating-wrap-preview,[data-word-wrap-preview-source],[data-word-floating-moving]');
  const stopped=await scroll();await d.idle();assert.equal(await scroll(),stopped);assert.equal(signature(await d.word()),signature(d.original));
  const text=para({id:owner});await d.show(text);await d.clickGlyph(text,2);assert.equal((await d.cursor()).id,owner);
  d.note('j047-edge',{start,end,offset,stopped});await context.shot('j047-cancel');context.passed('UI-J047');
  const select=async()=>{const p=await point();await d.pointer('mousePressed',p,'left',1);await d.pointer('mouseReleased',p);
    await context.until(()=>d.node(s,'document.activeElement===n'),'keyboard focus on selected marker')};
  for(const [key,dx,dy] of [['ArrowRight',4/3,0],['ArrowDown',0,4/3]]){
    await select();const pos=await rect(context,s),initial=await scroll();await d.pass('j048-'+key,()=>d.key(key),undefined,2);
    const moved=await rect(context,s);d.note('j048-position',{key,pos,moved,initial,scroll:await scroll()});
    close(moved.x-pos.x,dx,.3);close(moved.y-pos.y,dy,.3);assert.equal(await scroll(),initial);
    await context.shot('j048-'+key);
  }
  await select();
  await d.key('Escape');await d.gone(s+'[data-selected]');
  await context.until(async()=>(await d.cursor())?.id===owner,'caret returns to the anchor');
  d.note('j048-return',{owner,cursor:await d.cursor()});await context.shot('j048-return');
  const signature0=signature(await d.word());await d.key('ArrowRight');
  assert.equal((await d.cursor()).offset,1);assert.equal(signature(await d.word()),signature0);
  await d.save('j048',2);context.passed('UI-J048');
}

const diamond='docx-19-operating-procedures-numbering.docx';
export const outlineFiles=[files[8][0],diamond];
export async function checkOutline(context){
  const d=await open(context,8),source=readFileSync(join(context.project,diamond));
  assert.ok(sha(source).startsWith('0b1dc1172e55'));
  const media='word/media/commissioning-alert.png',file='survey-alert.png',png=unzipSync(source)[media];
  writeFileSync(join(context.project,file),png,{flag:'wx'});
  d.note('o133-source',{sample:'D030',source:sha(source),media,sha:sha(png)});
  const original=get(d.original),caption=d.original.blocks.find(b=>b.type==='paragraph'&&b.text?.includes('图 1'));
  const read=async label=>{
    const pic=await d.read(label),right=pic.box.x+pic.box.w;
    const glyph=await readNode(context,para(caption),n=>{
      const it=document.createTreeWalker(n,NodeFilter.SHOW_TEXT);let t;
      while(t=it.nextNode())if(t.textContent.includes('图')){
        const r=new Range();r.setStart(t,t.textContent.indexOf('图'));r.setEnd(t,t.textContent.indexOf('图')+1);
        const b=r.getBoundingClientRect();return {x:b.x,y:b.y,width:b.width,height:b.height};
      }
    });
    const gap=right-glyph.x;
    d.note(label+'-exclusion',{glyph,right,gap});return gap;
  };
  await d.selected();await d.read('o133-original');await d.tool('文字环绕');await d.observe(item('紧密型（矩形轮廓）'));await d.key('Escape');
  await d.tool('替换图片');await d.observe(d.picker);
  const next=await d.pass('o133-replace',()=>d.pick(file));
  assert.equal(next.width,original.width);assert.equal(next.height,original.height);assert.notEqual(next.resourceId,original.resourceId);
  await d.selected();await d.read('o133-diamond');
  const choose=await pane(context,d);
  await wrapStep(context,d,choose,'o133-square','四周型','square');
  const full=await read('o133-before');assert.ok(full<1);
  const img=frame()+' .word-picture-surface img';
  await context.until(()=>d.node(img,'n.complete&&n.naturalWidth===24&&n.naturalHeight===24'),'loaded D030 transparent picture');
  await d.click(frame()+' '+buttons('布局选项'));await context.shot('o133-modes');
  const result=await d.pass('o133-tight',()=>d.click(item('紧密型')));
  assert.equal(result.anchor.wrap,'tight');
  const points=result.anchor.polygon.points;assert.ok(points.length>5);assert.deepEqual(points.at(-1),points[0]);
  await choose();
  const gap=await read('o133-after');assert.ok(gap>full+15);
  const zip=await d.save('o133');
  assert.equal(sha(zip[result.resourceId]),sha(png));assert.match(Buffer.from(zip['word/document.xml']).toString(),/<wp:wrapTight\b[^>]*>\s*<wp:wrapPolygon\b/);
  assert.deepEqual((await d.picture()).anchor.polygon.points,points);
  close(await read('o133-persistent'),gap,1);context.passed('UI-O133');
}

async function toolScenario(c,id){
  const d=await open(c,id),t=probe(c,files[id][0]);
  const read=async()=>(await t.read({scope:'drawings',id:'1'})).item;
  const zoom=async percent=>{
    const selector='.word-zoom-controls input[data-zoom]';
    await c.valueOf(selector,percent+'%');
    await d.idle();await d.show(frame());await d.selected();
    await c.until(()=>d.node(frame(),`(()=>{
      const page=n.closest('.office-page');
      return Math.abs(page.getBoundingClientRect().width/page.offsetWidth-${percent/100})<.01;
    })()`),'paper at '+percent+'%');
    await d.idle();
  };
  const pointer=async(type,point,modifiers=0)=>c.call('Input.dispatchMouseEvent',
    {type,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1,modifiers,...point});
  const state=async label=>{
    const drawing=await read(),paper=await d.node(frame(),`(()=>{
      const p=n.closest('.office-page'),r=n.getBoundingClientRect(),q=p.getBoundingClientRect(),scale=q.width/p.offsetWidth;
      return {scale,x:(r.x-q.x)/scale,y:(r.y-q.y)/scale,w:r.width/scale,h:r.height/scale,anchor:n.dataset.wordFloatingAnchor};
    })()`);
    d.note(label,{drawing,paper});
    return {drawing,paper};
  };
  return {d,t,read,zoom,pointer,state};
}

export async function checkCenterResize(c){
  const {d,read,zoom,pointer,state}=await toolScenario(c,35);
  const selector=resize(-1,0),initial=await read();
  for(const percent of [100,140]) {
    await zoom(percent);
    const before=await state('j041-'+percent+'-before');
    for(const centered of [false,true]){
      await d.selected();
      const {paper:base,drawing}=await state('j041-start');
      assert.deepEqual(drawing,before.drawing);
      const tag='j041-'+percent+(centered?'-center':'-edge');
      const modifiers=centered?4:0;
      const start=await c.mousePoint(selector),end={x:start.x+17,y:start.y};
      await pointer('mousePressed',start,modifiers);await pointer('mouseMoved',end,modifiers);
      const drag=await c.until(async()=>{
        const point=await c.mousePoint(selector);
        return Math.abs(point.x-end.x)<1.2 && Math.abs(point.y-end.y)<1.2&&point;
      },'left handle meets cursor at '+percent+'%');
      const {paper:preview}=await state(tag+'-preview');
      const edge=box=>box.x+box.w*(centered?.5:1);
      close(edge(preview),edge(base),.7);
      assert.equal(preview.anchor,initial.paragraphId);
      d.note(tag+'-pointer',{start,end,drag});
      await c.shot(tag+'-preview');
      await d.pass(tag,()=>pointer('mouseReleased',end,modifiers));
      const {paper:actual,drawing:changed}=await state(tag+'-redo');
      for(const k of ['x','y','w','h'])close(preview[k],actual[k],.65);
      assert.equal(changed.paragraphId,initial.paragraphId);
      if(centered){
        await d.save(tag);
        assert.deepEqual(await read(),changed);await d.edit();
      }else{
        await d.history('撤销');
        await c.until(async()=>Math.abs((await read()).width-before.drawing.width)<.001,'restore same original before centered resize');
      }
    }
  }
  c.passed('UI-J041');
}

export async function checkRotatedHits(c) {
  const {d,read,pointer,state}=await toolScenario(c,34);
  await d.selected();const original=await read(),r=await rect(c,frame());
  const old={x:r.x+r.w-8,y:r.y+8};
  const hit=p=>d.node(frame(),'n.contains(document.elementFromPoint('+p.x+','+p.y+'))');
  assert.ok(await hit(old));
  const start=await c.mousePoint(frame()+' .word-picture-rotate'),cx=r.x+r.w/2,cy=r.y+r.h/2;
  const turn=n=>{
    const a=n*Math.PI/180;
    return {x:cx+(start.x-cx)*Math.cos(a)-(start.y-cy)*Math.sin(a),y:cy+(start.x-cx)*Math.sin(a)+(start.y-cy)*Math.cos(a)};
  };
  const hint=()=>d.node(frame()+' .word-picture-angle-value','!n.hidden&&parseFloat(n.textContent)');
  await pointer('mousePressed',start);
  for(const [degrees,modifier,expected]of [[-19,0,341],[8,0,8],[43,8,45]]){
    await pointer('mouseMoved',turn(degrees),modifier);
    const angle=await c.until(async()=>{const a=await hint();return Math.abs(a-expected)<1&&a},'rotation crosses '+expected);
    d.note('j042-angle',{angle,degrees,modifier});await c.shot('j042-angle-'+expected);
  }
  await d.pass('j042-rotate',()=>pointer('mouseReleased',turn(43),8),p=>assert.equal(p.rotation,45));
  await d.selected();await state('j042-turned');
  assert.equal(await hit(old),false);
  const edge=resize(1,0),point=await c.mousePoint(edge),end={x:point.x+15,y:point.y+15};
  await pointer('mousePressed',point);await pointer('mouseMoved',end);
  const preview=await c.until(async()=>{
    const p=await c.mousePoint(edge);
    return Math.hypot(p.x-point.x,p.y-point.y)>7&&p;
  },'grip follows rotated local width');
  await c.shot('j042-resize-preview');
  d.note('j042-hit',{old,oldHit:await hit(old),point,end,preview});
  await d.pass('j042-resize',()=>pointer('mouseReleased',end),p=>{
    close(p.width-original.width,Math.hypot(15,15)*.75,.7);assert.equal(p.rotation,45);
  });
  const result=await read();
  await d.save('j042');
  assert.deepEqual(await read(),result);
  c.passed('UI-J042');
}

export async function checkQuickText(c){
  const d=await open(c,8),name=files[8][0];
  const image=frame(),quick=image+' '+buttons('图片转文字');
  const modal='dialog.word-image-text',panel=modal+'[open]';
  const scan=panel+' '+buttons('识别当前图片')+':enabled',result=panel+' textarea[aria-label="识别原文"]';
  const batch='dialog.word-picture-batch[open][data-task=raw]';
  const before=await d.status(),path=join(c.project,name),digest=sha(readFileSync(path));
  const original=signature(d.original),picture=get(d.original);
  const source=sha(d.zip[picture.resourceId]);
  const baseline=await d.clip.read();
  const snapshots=()=>readdirSync(c.project).sort();
  const filesBefore=snapshots();
  const intact=async label=>{
    await d.observe(image+'[data-selected]');
    const state=await d.status(),now=await d.word();
    assert.equal(signature(now),original);
    assert.deepEqual([state.revision,state.cursor,state.dirty],[before.revision,before.cursor,before.dirty]);
    assert.equal(sha(readFileSync(path)),digest);assert.equal(sha(unzipSync(readFileSync(path))[picture.resourceId]),source);
    assert.deepEqual(await d.clip.read(),baseline);assert.deepEqual(snapshots(),filesBefore);
    d.note(label,{source,digest,revision:state.revision,selected:true,unchanged:true});
  };
  try{
    await d.selected();
    const at=await c.mousePoint(quick);
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
    await d.idle();
    const hint=await readNode(c,quick,n=>{
      const box=n.getBoundingClientRect();
      return {caption:n.ariaLabel,title:n.title,hovered:n.matches(':hover'),
        hit:n.contains(document.elementFromPoint(box.x+box.width/2,box.y+box.height/2))};
    });
    d.note('hover',hint);assert.deepEqual(hint,{caption:'图片转文字',title:'图片转文字',hovered:true,hit:true});
    await c.shot('o064-hover');
    await d.click(quick);await d.observe(scan);
    await d.click(scan);
    await c.until(()=>d.node(result,'n?.value.includes("North Bay / Calibration trend")'),'recognize the chart title',60000);
    const recognized=await d.node(result,'n.value');
    d.note('recognized',{recognized,picture:shape(picture)});
    await c.shot('o064-recognized');
    await d.click(panel+' '+buttons('取消'));
    await d.gone(modal);await intact('o064-cancelled');
    const submenu=async()=>{
      await d.right();await d.click(item('提取图片与文字'));
      await d.observe(item('提取原图')+':enabled');await d.observe(item('图片转文字')+':enabled');
    };
    await submenu();await c.shot('o085-actions');
    await d.click(item('提取原图'));await d.observe(batch+' button[type=submit]:enabled');
    await c.shot('o085-source');await d.click(batch+' '+buttons('取消'));await d.gone(batch);
    await intact('o085-cancel-source');
    await submenu();await d.click(item('图片转文字'));await d.observe(scan);
    await d.click(scan);
    await c.until(()=>d.node(result,'n?.value.includes("North Bay / Calibration trend")'),'same local source from context menu',60000);
    assert.equal(await d.node(result,'n.value'),recognized);
    await d.click(panel+' '+buttons('复制校正文字'));
    assert.deepEqual(await d.clip.read(),{'text/plain':recognized});
    await c.shot('o085-copy');await d.click(panel+' '+buttons('取消'));await d.gone(modal);
    await d.clip.clear();await intact('o085-closed');
    c.passed('UI-O064','UI-O085');
  }finally{await d.clip.dispose()}
}

export async function checkQuickStrip(c){
  const {d,read,zoom,state}=await toolScenario(c,8);
  const fold=frame()+' .word-picture-fold',more=frame()+' .word-picture-more';
  const first=await read(),status=await d.status();
  const geometry=async tag=>{
    const info=await d.node(frame(),`(()=>{
      const f=n.querySelector('.word-picture-fold'),b=f.getBoundingClientRect(),r=n.getBoundingClientRect();
      const editor=n.closest('.document-body').getBoundingClientRect();
      const hits=[...n.querySelectorAll('.word-picture-layout-handle,.word-picture-more,.word-picture-fold')].filter(e=>e.getClientRects().length).map(e=>{
        const box=e.getBoundingClientRect();
        return e.contains(document.elementFromPoint(box.x+box.width/2,box.y+box.height/2)) && box.left>=editor.left&&box.right<=editor.right;
      });
      return {hits,active:document.activeElement===n,expanded:f.ariaExpanded,offset:[b.left-r.right,b.top-r.top]};
    })()`);
    assert.ok(info.hits.every(Boolean));d.note(tag,info);await c.shot(tag);return info;
  };
  for(const [percent,width]of [[100,1510],[150,912]]){
    await c.resize(width,932);await zoom(percent);
    const normal=await geometry('o059-'+percent+'-open');assert.equal(normal.hits.length,7);
    await d.click(fold);const hidden=await geometry('o059-'+percent+'-fold');
    assert.equal(hidden.hits.length,1);assert.ok(hidden.active);assert.equal(hidden.expanded,'false');
    await d.click(fold);const shown=await geometry('o059-'+percent+'-back');
    assert.equal(shown.hits.length,7);assert.ok(shown.active);assert.equal(shown.expanded,'true');
    assert.deepEqual(shown.offset,normal.offset);
  }
  await d.click(more);
  for(const label of ['替换图片','图片样式…','旋转','文字环绕'])await d.observe(item(label)+':enabled');
  await c.shot('o066-narrow');
  await d.click(item('图片样式…'));await d.observe(d.modal);await d.key('Escape');await d.gone(d.modal);
  await d.selected();await d.click(more);await d.observe(item('替换图片'));
  await d.key('Escape');
  const cap=d.original.blocks.find(b=>b.text?.includes('图 1')&&b.type==='paragraph');
  await d.show(para(cap));await d.clickGlyph(para(cap),1);await d.gone(frame()+'[data-selected]');
  assert.equal(await d.node(more,'n.getClientRects().length'),0);await d.gone(item('替换图片'));
  assert.deepEqual(await read(),first);assert.equal((await d.status()).revision,status.revision);
  await c.shot('o066-left');
  await d.selected();await d.click(more);await d.click(item('旋转'));
  await d.observe(item('向右旋转 90°'));
  await d.pass('o066-turn',()=>d.click(item('向右旋转 90°')),p=>assert.equal(p.rotation,90));
  const edited=await state('o066-edited');await d.save('o066');assert.deepEqual(await read(),edited.drawing);
  c.passed('UI-O059','UI-O066');
}
