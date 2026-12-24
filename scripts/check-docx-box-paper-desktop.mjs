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
import { installed } from './document-check.mjs';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pictures } from './check-docx-picture-alignment-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { buttons,ribbon,tab,item,para,q } from './check-docx-table-surface-desktop.mjs';

const files={
  11:['docx-04-multilingual-formatting.docx','629a721c6698'],
  146:['docx-98-pumping-station-wordart.docx','7c5f4966f4b8'],
  8:['docx-01-operations-handbook.docx','07aca519153f'],
  110:['docx-71-spillway-textbox-dispatch.docx','bbe7a7fff9b3'],
  133:['docx-86-empty-paper.docx','a4bedf390d7d'],
  136:['docx-90-spillway-separate-stories.docx','fe5ea3fba69c'],
  147:['docx-98-alternate-content-text-box.docx','59effe5793d8'],
};
export const boxPaperFiles=Object.values(files).map(([name])=>name);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const page='.document-body .office-page';
const frame=id=>page+' .word-text-box[data-word-text-box="'+id+'"]';
const line=(id,index=0)=>frame(id)+' [data-word-box-paragraph="'+index+'"]';
const all=w=>w.blocks.flatMap(b=>(b.runs??[]).map(r=>r.image).filter(v=>v?.box));
const get=(w,id)=>all(w).find(p=>p.drawingId===String(id));
const lines=p=>(p?.box?.paragraphs??[]).map(t=>(t.runs??[]).map(r=>r.text??'').join(''));
const shape=p=>p&&({id:p.drawingId,name:p.name,w:p.width,h:p.height,anchor:p.anchor,direction:p.box.direction,insets:p.box.insets,warp:p.box.wordArtPreset,
 story:p.box.story,sequence:p.box.sequence,paragraphs:p.box.paragraphs?.map(t=>t.runs?.map(r=>[r.text,!!r.bold,!!r.italic,r.fontSize??0,r.color??'']))});
const snapshot=w=>[all(w).map(shape),w.blocks.filter(b=>b.type==='paragraph').map(b=>b.text)];
const signature=w=>sha(JSON.stringify(snapshot(w)));
const close=(a,b,t=.1)=>assert.ok(Math.abs(a-b)<t,'expected '+a+' ≈ '+b+' ± '+t);
const xml=saved=>new TextDecoder().decode(saved['word/document.xml']);
const action=name=>ribbon+buttons(name);
const readNode=(c,s,fn,...args)=>c.evaluate('('+fn+')('+q(s)+(args.length?','+args.map(arg=>JSON.stringify(arg)).join(','):'')+')');
const rect=(c,s)=>readNode(c,s,n=>{const b=n.getBoundingClientRect();return {x:b.x,y:b.y,w:b.width,h:b.height}});
async function open(context,id,memoryClipboard,fixture){
  // Hidden Electron can stall animation frames when the host display sleeps.
  // Bound only the idle delays. Explicit visibility, geometry and AST checks
  // still determine whether each operation passes.
  const evaluateIdle=expr=>context.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ? 'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])' : expr);
  const d=pictures({...context,evaluate:evaluateIdle}),[name,digest]=files[id];
  const {project,shot,call,mousePoint,evaluate,until,saveDocument,reopenSavedOffice,savedChecklistSamples:out}=context;
  const path=join(project,name),source=readFileSync(path),initialHash=sha(source);
  assert.ok(initialHash.startsWith(digest));
  const input=fixture?fixture(source):source,zip=unzipSync(input);
  if(fixture){writeFileSync(path,input);if(out)writeFileSync(join(out,'box-input.docx'),input)}
  const clip=memoryClipboard??await installMemoryClipboard(context);
  if(['nativeInsertHorizontal','nativeInsertVertical'].includes(process.env.MOKREW_DOCX_SCENARIO))await context.call('Emulation.clearDeviceMetricsOverride');
  else await context.resize(1760,980);
  await d.scenario(name);
  const original=await d.word(),records=[];
  const note=(step,extra={})=>{records.push({step,...extra});d.record('box-paper',null,{name,id,initialHash,records})};
  const key=async(k,modifiers=0)=>{await d.press(k,k,{Escape:27,Enter:13,ArrowUp:38,ArrowDown:40,ArrowLeft:37,ArrowRight:39,Backspace:8,Delete:46}[k],modifiers);await d.idle()};
  const show=async s=>{await d.observe(s);await d.node(s,'n.scrollIntoView({block:"center",inline:"center",behavior:"instant"})');await d.idle()};
  const has=s=>evaluate('!!'+q(s));
  const gone=s=>until(async()=>!await has(s),'no stale '+s);
  const pointer=async(type,p,button='left',buttons=0)=>call('Input.dispatchMouseEvent',{type,...p,button,buttons,clickCount:1});
  const pass=async(label,change,check,id=1)=>{
    const old=await d.word(),before=signature(old),index=(await d.status()).cursor;
    await change();await until(async()=>(await d.status()).cursor===index+1,label+' one command');
    await d.idle();const w=await d.word(),after=signature(w),p=get(w,id);
    note(label,{before,after,cursor:index+1,box:shape(p)});assert.notEqual(after,before);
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
    note(label+'-reopen',{sha:sha(bytes),before:signature(before),after:signature(after),box:shape(get(after,id))});
    await edit();if(get(after,id))await show(frame(id));
    await shot(label+'-reopen');return saved;
  };
  const edit=async()=>{const edit='button.document-mode[aria-label="编辑"]';if(await has(edit))await d.click(edit);await d.observe('.document-body[data-word-paper-editor]')};
  note('open',{boxes:all(original).map(shape),projection:signature(original)});
  return {...d,pointer,show,has,gone,key,original,clip,note,pass,save,edit,reset,zip,context,shot};
}

const fragments=(d,id)=>readNode(d.context,frame(id),n=>[...n.querySelectorAll('[data-word-box-paragraph]')].map(r=>({
  index:Number(r.dataset.wordBoxParagraph),id:r.dataset.paragraph,start:Number(r.dataset.wordFragmentStart||0),text:r.textContent})));
const caret=async d=>({...await d.cursor(),box:await d.context.evaluate("getSelection()?.focusNode?.parentElement?.closest('[data-word-text-box]')?.dataset.wordTextBox")});
async function order(d,tag,a=71,b=72) {
  const w=await d.word(),expected=lines(get(w,a)),first=await fragments(d,a),next=await fragments(d,b),seen=[];
  for(const f of [...first,...next]){
    assert.equal(f.id,a+'/paragraph/'+f.index);assert.equal(f.start,seen[f.index]?.length??0);
    seen[f.index]=(seen[f.index]??'')+f.text;
  }
  assert.deepEqual(seen,expected);
  assert.deepEqual(lines(get(w,73)),['Watcher']);assert.equal((await fragments(d,73))[0].text,'Watcher');
  const cursor=await caret(d);d.note(tag,{first,next,cursor});return {first,next,cursor};
}
export async function checkNext(c){
  const d=await open(c,110);
  for(const [stage,word] of [['j065','续框'],['j065-again','中']]){
    const before=await order(d,stage+'-before'),part=before.next.find(t=>t.text.length>8);
    const at=stage==='j065'?6:8,loc=line(72,part.index);
    await d.show(loc);await d.clickGlyph(loc,at);
    const cursor=await caret(d);assert.equal(cursor.offset,part.start+at);assert.equal(cursor.box,'72');
    const expected=part.text.slice(0,at)+word+part.text.slice(at);
    await d.pass(stage,()=>d.typing(word),async()=>{
      await d.expect(loc,expected);const after=await order(d,stage+'-changed');
      assert.deepEqual(after.first,before.first);assert.equal(after.cursor.box,'72');assert.equal(after.cursor.offset,part.start+at+word.length);
      await c.shot(stage+'-changed');
    },71);
    const source=xml(await d.save(stage,72));
    assert.match(source,/<[\w.-]+:txbx id="7">[\s\S]*?续框[\s\S]*?<\/[\w.-]+:txbx>/u);
    assert.match(source,/<[\w.-]+:linkedTxbx id="7" seq="1"\s*\/>/u);
    assert.equal(source.split('续框').length,2);
    await order(d,stage+'-cold');await d.expect(loc,expected);
  }
  c.passed('UI-J065');
}

async function overflowCase(c,key,add,prefix=false) {
  const d=await open(c,110),base=await order(d,key+'-initial'),last=base.first.at(-1);
  const row=line(71,last.index),cont=line(72,last.index),at=prefix?0:last.text.length;
  await d.show(row);await d.clickGlyph(row,at);await d.idle();
  assert.equal((await caret(d)).offset,at);
  await d.pass(key+'-insert',()=>d.typing(add),async()=>{
    const moved=await order(d,key+'-spill');
    assert.equal(moved.cursor.box,'72');assert.equal(moved.cursor.offset,at+add.length);
    assert.equal(moved.next[0].index,last.index);assert.ok(moved.next[0].start>0);
    assert.equal(moved.first.at(-1).text+moved.next[0].text,prefix?add+last.text:last.text+add);
    const extent=await geometry(d,71);d.note(key+'-extent',{extent});assert.equal(extent.overflow,false);
    await c.shot(key+'-spill');
  },71);
  const moved=await order(d,key+'-redone'),part=moved.next[0];
  const start=part.start<=at?cont:row;
  await d.select(start,cont,at-(start===cont?part.start:0),at+add.length-part.start,true);
  await c.shot(key+'-select');
  await d.pass(key+'-trim',()=>d.key('Backspace'),async()=>{
    const after=await order(d,key+'-return');
    assert.equal(after.cursor.box,'71');assert.equal(after.cursor.offset,at);
    assert.deepEqual(after.first,base.first);assert.deepEqual(after.next,base.next);
    await c.shot(key+'-return');
  },71);
  await d.save(key,71);const cold=await order(d,key+'-cold');
  assert.deepEqual(cold.first,base.first);assert.deepEqual(cold.next,base.next);c.passed('UI-J064');
}


export const checkFlow=c=>overflowCase(c,'j064',' and monitor the station until clearance is granted.');
export const checkToken=c=>overflowCase(c,'j064-token','Q4507107AC8G24PSU2560R11123456789ABCD600037VAC1100004AABBCC2518XYZ654 ',true);
async function draw(d,tag,{vertical=false,choice='',reverse=false,cancel=false,w=vertical?145:285,h=vertical?242:105,x=.5,y=.31}={}){
  const c=d.context,before=await d.word(),index=(await d.status()).cursor;
  const key=process.env.MOKREW_DOCX_SCENARIO;
  if(key==='nativeInsertHorizontal'||key==='nativeInsertVertical'){
    await runNativeMenu(c,key,invoke=>invoke('文本框',choice));
  }else{
    await d.click(tab('insert'));
    if(choice){
      await d.tool('文本框');
      for(const entry of ['横向','竖向','多行文字'])await d.observe(item(entry));
      await c.shot(tag+'-menu');await d.click(item(choice));
    }else await d.tool(vertical?'竖排文本框':'插入文本框');
  }
  const active='.document-body[data-word-place-text-box]',ghost='.word-text-box-placement';
  await d.observe(active);assert.equal(await d.node(active,'n.dataset.wordPlaceTextBox'),vertical?'vertical':'horizontal');
  await d.node(page,'n.scrollIntoView({block:"start",inline:"center",behavior:"instant"})');await d.idle();
  const b=await rect(c,page),factor=await d.node(page,'.75*n.offsetWidth/n.getBoundingClientRect().width');
  const at={x:b.x+x*b.w,y:b.y+y*b.h},end={x:at.x+w,y:at.y+h};
  const [a,z]=reverse?[end,at]:[at,end];
  await d.pointer('mousePressed',a,'left',1);await d.pointer('mouseMoved',z,'left',1);await d.idle();
  await d.observe(ghost);const box=await rect(c,ghost);close(box.w,w,1);close(box.h,h,1);
  await c.shot(tag+'-drag');if(cancel)await d.key('Escape');
  await d.pointer('mouseReleased',z);await d.idle();await d.gone(active);await d.gone(ghost);
  if(cancel){
    assert.equal((await d.status()).cursor,index);assert.equal(signature(await d.word()),signature(before));
    assert.notEqual(await d.node('.document-body','getComputedStyle(n).cursor'),'crosshair');
    d.note(tag,{index,a,z,box,cancel});return;
  }
  await c.until(async()=>(await d.status()).cursor===index+1,'insert exactly one box');await d.idle();
  const added=all(await d.word()).filter(p=>!get(before,p.drawingId));d.note(tag,{a,z,box,added:added.map(shape),cursor:await caret(d)});
  assert.equal(added.length,1);const p=added[0],id=p.drawingId;
  assert.equal(p.box.direction,vertical?'eaVert':'horz');close(p.width,w*factor,.6);close(p.height,h*factor,.6);
  await d.observe(line(id));await c.until(async()=>(await caret(d)).box===id,'box initial editing caret');
  const cursor=await caret(d);assert.equal(cursor.offset,0);assert.equal(cursor.id,id+'/paragraph/0');
  const landed=await rect(c,frame(id));close(landed.w,w,1.5);close(landed.h,h,1.5);
  d.note(tag+'-placed',{id,cursor,landed});await c.shot(tag+'-placed');return id;
}
async function write(d,id,words){
  for(const [i,text] of words.entries()){
    if(i)await d.key('Enter');
    await d.typing(text);await d.expect(line(id,i),text);await d.idle();
    const cursor=await caret(d);d.note('type',{id,i,text,cursor});
    assert.equal(cursor.box,id);assert.equal(cursor.id,id+'/paragraph/'+i);assert.equal(cursor.offset,text.length);
  }
  const w=await d.word();assert.deepEqual(lines(get(w,id)),words);
  const body=w=>w.blocks.flatMap(b=>b.runs??[]).filter(r=>!r.image).map(r=>r.text??'').join('');
  assert.equal(body(w),body(d.original));
}
async function cycle(d,tag,before=d.original,first=0){
  const upto=(await d.status()).cursor,last=signature(await d.word());
  for(let i=upto;i>first;i--){await d.history('撤销');await d.context.until(async()=>(await d.status()).cursor===i-1,'undo '+i)}
  assert.equal(signature(await d.word()),signature(before));
  for(let i=first;i<upto;i++){await d.history('重做');await d.context.until(async()=>(await d.status()).cursor===i+1,'redo '+i)}
  assert.equal(signature(await d.word()),last);await d.idle();d.note(tag+'-history',{first,upto,before:signature(before),after:last});
}
export async function checkCreate(c){
  const d=await open(c,133),words=['站点 A1','设备交接'];
  await draw(d,'j062-cancel',{cancel:true});
  const id=await draw(d,'j062',{reverse:true});await write(d,id,words);await c.shot('j062-text');
  await cycle(d,'j062');const saved=xml(await d.save('j062',id));
  assert.match(saved,/<w:txbxContent>.*?站点 A1.*?<\/w:p>.*?设备交接.*?<\/w:txbxContent>/su);
  assert.deepEqual((await fragments(d,id)).map(f=>f.text),words);c.passed('UI-J062');
}

const geometry=(d,id)=>readNode(d.context,frame(id),n=>{
  const b=n.getBoundingClientRect(),page=n.closest('.office-page'),r=page.getBoundingClientRect();
  const story=n.querySelector('.word-text-box-story'),s=getComputedStyle(story);
  return {x:b.left-r.left,y:b.top-r.top,w:b.width,h:b.height,mode:s.writingMode,orientation:s.textOrientation,transform:s.transform,
    overflow:story.scrollWidth>story.clientWidth+1||story.scrollHeight>story.clientHeight+1,selected:n.hasAttribute('data-selected'),edit:n.hasAttribute('data-word-text-edit')};
});
const glyph=(d,id,i,at)=>readNode(d.context,line(id,i),(n,k)=>{
  const walk=document.createTreeWalker(n,NodeFilter.SHOW_TEXT);
  while(walk.nextNode()){
    const t=walk.currentNode;
    if(k>=t.length){k-=t.length;continue}
    const range=new Range();range.setStart(t,k);range.setEnd(t,k+1);const b=range.getBoundingClientRect();
    return {x:b.x+b.width/2,y:b.y+b.height/2,w:b.width,h:b.height};
  }
},at);
async function twoRows(c,tag,choice){
  const d=await open(c,8),words=['站点 A1','设备交接'];
  const native=process.env.MOKREW_DOCX_SCENARIO==='nativeInsertHorizontal';
  if(native)await draw(d,tag+'-cancel',{choice,cancel:true});
  const id=await draw(d,tag,{choice});await write(d,id,words);
  const info=await geometry(d,id),first=await glyph(d,id,0,0),last=await glyph(d,id,0,4),next=await glyph(d,id,1,0);
  d.note(tag+'-rows',{info,first,last,next});
  assert.equal(info.mode,'horizontal-tb');assert.ok(last.x>first.x);assert.ok(next.y>last.y+10);close(next.x,first.x,2);
  assert.ok(!info.overflow);await c.shot(tag+'-rows');
  if(native)await back(d,id);
  await cycle(d,tag);await saveBox(d,tag,id,words);assert.deepEqual((await fragments(d,id)).map(f=>f.text),words);
  return {d,id,words};
}
async function saveBox(d,tag,id,words){
  const src=probe(d.context,files[8][0]),read=async()=>(await src.read({scope:'drawings',id:String(id)})).item;
  const ast=await read();assert.deepEqual(ast.box.paragraphs.map(p=>p.text),words);
  const out=await d.save(tag,id);
  assert.deepEqual(await read(),ast);d.note(tag+'-ast',{ast});return out;
}
export async function checkLeft(c){
  await twoRows(c,'i084','横向');
  if(process.env.MOKREW_DOCX_SCENARIO==='nativeInsertHorizontal')c.passed('UI-N074','UI-N201');
  else c.passed('UI-I084');
}


async function edge(d,id){
  await d.show(frame(id));
  const pt=await readNode(d.context,frame(id),n=>{
    const b=n.getBoundingClientRect();return [1,2,4].map(d=>({x:b.left+b.width*.3,y:b.top+d})).find(p=>{
      const hit=document.elementFromPoint(p.x,p.y);return hit?.closest('.word-text-box')===n&&!hit.closest('.word-text-box-story');
    });
  });
  assert.ok(pt,'frame edge target');return pt;
}
async function outline(d,id){
  const pt=await edge(d,id);
  await d.pointer('mousePressed',pt,'left',1);await d.pointer('mouseReleased',pt);await d.idle();
  const state=await geometry(d,id);d.note('border',{id,pt,state});assert.equal(state.selected,true);assert.equal(state.edit,false);
  await d.observe(tab('word-text-box'));
  if(!await d.has(tab('word-text-box')+'[aria-selected=true]'))await d.click(tab('word-text-box'));
}
async function back(d,id){
  const body=d.original.blocks.find(b=>b.type==='paragraph'&&b.text?.length>2);await d.clickGlyph(para(body),1);await d.idle();
  const cursor=await caret(d),state=await geometry(d,id);d.note('back',{cursor,state});
  assert.equal(cursor.id,body.id);assert.equal(state.selected,false);assert.equal(state.edit,false);
}
export async function checkSelect(c) {
  const d=await open(c,147),id='1',base='XML TEXT BOX EXTENSION WITNESS';
  await d.expect(line(id),base);await outline(d,id);await c.shot('j063-border');
  const old=await geometry(d,id),offset=base.indexOf('WITNESS')+3;
  await d.clickGlyph(line(id),offset);await d.observe(frame(id)+'[data-word-text-edit]');
  assert.equal((await caret(d)).offset,offset);
  const changed=base.slice(0,offset)+'字'+base.slice(offset);
  await d.pass('j063-type',()=>d.typing('字'),async()=>{
    await d.expect(line(id),changed);const now=await geometry(d,id);
    d.note('j063-stationary',{old,now});for(const key of ['x','y','w','h'])close(now[key],old[key],.6);
    await c.shot('j063-edit');
  },id);
  const selection=async tag=>d.note(tag,await c.evaluate(`(()=>{const s=getSelection();return {value:s.toString(),anchor:s.anchorNode?.parentElement?.className,focus:s.focusNode?.parentElement?.className}})()`));
  const a=await edge(d,id),z={x:a.x+37,y:a.y+33};await selection('before');
  await d.pass('j063-move',async()=>{
    await d.pointer('mousePressed',a,'left',1);await selection('down');await d.pointer('mouseMoved',z,'left',1);await d.observe('.word-floating-drag-ghost');await selection('drag');
    assert.equal(await c.evaluate('getSelection().toString()'),'');await c.shot('j063-drag');await d.pointer('mouseReleased',z);
  },async()=>{
    const moved=await geometry(d,id);d.note('j063-moved',{a,z,moved});close(moved.x-old.x,37,1.5);close(moved.y-old.y,33,1.5);
    await d.expect(line(id),changed);assert.equal(await c.evaluate('getSelection().toString()'),'');
  },id);
  const source=xml(await d.save('j063',id));assert.match(source,/<[\w.-]+:wsp[\s\S]*?字[\s\S]*?<\/[\w.-]+:wsp>/u);
  assert.equal((await d.text(page)).split('XML TEXT BOX EXTENSION').length,2);
  assert.equal(all(await d.word()).length,1);await d.expect(line(id),changed);c.passed('UI-J063');
}
export async function checkMulti(c){
  const {d,id,words}=await twoRows(c,'i086','多行文字');
  await outline(d,id);await c.shot('i086-border');await d.clickGlyph(line(id,1),2,[1,2]);await d.idle();
  assert.equal((await geometry(d,id)).edit,true);
  assert.equal(await c.evaluate("getSelection().focusNode.parentElement.closest('[data-word-box-paragraph]').dataset.wordBoxParagraph"),'1');
  await d.key('ArrowRight');const pos=await caret(d);d.note('i086-focus',{pos});
  await d.pass('i086-edit',()=>d.typing('二'),async(p)=>{
    assert.deepEqual(lines(p),[words[0],words[1].slice(0,pos.offset)+'二'+words[1].slice(pos.offset)]);
    await c.shot('i086-edit');
  },id);
  await d.save('i086-edit',id);c.passed('UI-I086');
}

export async function checkWide(c){
  const d=await open(c,110),id=await draw(d,'t134',{choice:'横向',x:.56,y:.38});
  const words=['水闸交接登记'];await write(d,id,words);
  assert.equal(await d.select(line(id),line(id),2,4,true),'交接');
  await d.click(tab('home'));await c.shot('t134-selection');await d.tool('加粗');
  await c.until(async()=>get(await d.word(),id).box.paragraphs[0].runs.some(r=>r.bold),'bold inside horizontal native box');
  const runs=get(await d.word(),id).box.paragraphs[0].runs.filter(t=>t.text).map(t=>[t.text,!!t.bold]);
  d.note('t134-formatted',{runs});assert.deepEqual(runs,[['水闸',false],['交接',true],['登记',false]]);
  await d.clickGlyph(line(id),3);await d.observe(frame(id)+'[data-word-text-edit]');await c.shot('t134-edit');
  await outline(d,id);await c.shot('t134-selected');await back(d,id);await c.shot('t134-body');
  await cycle(d,'t134');await d.save('t134',id);c.passed('UI-T134');
}
const size=axis=>ribbon+'input[aria-label="文本框'+axis+'度（厘米）"]';
async function dimension(d,tag,id,axis,cm) {
  await outline(d,id);
  await d.pass(tag,()=>d.change(size(axis),cm),async p=>{
    close(p[axis==='宽'?'width':'height'],cm*72/2.54,.4);
    const info=await geometry(d,id);d.note(tag+'-paper',{info});await d.shot(tag+'-paper');
  },id);
}
async function columns(d,tag,id,words){
  const info=await geometry(d,id),positions=[];
  for(const [i,text] of words.entries()){
    const points=[];
    for(let j=0;j<text.length;j++)points.push(await glyph(d,id,i,j));positions.push(points);
  }
  d.note(tag+'-columns',{info,positions});assert.equal(info.mode,'vertical-rl');assert.equal(info.orientation,'upright');
  for(const [i,row] of positions.entries()){
    if(i)assert.ok(row[0].x<positions[i-1][0].x-8,'new column to the left');
    for(let j=1;j<row.length;j++){close(row[0].x,row[j].x,4);assert.ok(row[j].y>row[j-1].y,'downward progression')}
  }
  await d.shot(tag+'-columns');
}
export async function checkRight(c){
  const d=await open(c,8),id=await draw(d,'i085',{choice:'竖向',vertical:true});
  const words=['设备交接 A1','巡检 B2'];await write(d,id,words);await columns(d,'i085',id,words);
  await cycle(d,'i085');await dimension(d,'i085-height',id,'高',5.5);
  await columns(d,'i085-short',id,words);await d.clickGlyph(line(id),2);await d.idle();
  const current=await caret(d);d.note('i085-click',{current});assert.equal(current.box,id);assert.equal(current.offset,2);
  const saved=xml(await saveBox(d,'i085',id,words));assert.match(saved,/vert="eaVert"/);await columns(d,'i085-cold',id,words);
  c.passed(process.env.MOKREW_DOCX_SCENARIO==='nativeInsertVertical'?'UI-N202':'UI-I085');
}

export const verticalFiles=[files[110][0]];
export async function checkNativeVertical(c){
  const helper=process.env.MOKREW_DOCX_MACOS_IME_HELPER;
  assert.ok(helper && process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1' && process.platform==='darwin');
  const {nativeChinese}=await import('./check-docx-t410-desktop.mjs');
  const d=await open({...c,resize:()=>c.call('Emulation.clearDeviceMetricsOverride')},110);
  try{
    const id=await draw(d,'t135',{vertical:true,x:.61,y:.14,h:218});
    const sel=line(id);
    await d.typing('A1');
    await d.expect(sel,'A1');
    const baseline=(await d.status()).cursor;
    for(const phase of ['cancel','first']){
      await nativeChinese(c,helper,{id:'vertical',sel,offset:2,phase,prior:'A1',read:()=>d.text(sel),record:d.record,
        check:async()=>{
          assert.deepEqual(lines(get(await d.word(),id)),['A1']);
          assert.equal((await d.status()).cursor,baseline);
        }});
    }
    const words=['A1中文','B2交接'];
    await d.expect(sel,words[0]);
    await d.key('Enter');
    await d.observe(line(id,1));
    await d.typing(words[1]);
    await d.expect(line(id,1),words[1]);
    await columns(d,'t135',id,words);
    await d.select(sel,line(id,1),1,3,true);
    const picked=await c.evaluate('({text:getSelection().toString(),direction:getSelection().direction})');
    assert.equal(picked.direction,'backward');
    assert.equal(picked.text.replace(/\s/g,''),'1中文B2交');
    await c.shot('t135-selection');
    d.note('t135-selection',picked);
    await cycle(d,'t135');
    const saved=xml(await d.save('t135',id));
    assert.match(saved,/vert="eaVert"/);
    assert.deepEqual(lines(get(await d.word(),id)),words);
    await columns(d,'t135-cold',id,words);
    c.passed('UI-T135');
  }finally{await d.clip.dispose()}
}
export async function checkVertical(c){
  const d=await open(c,133),id=await draw(d,'j067',{vertical:true}),words=['设备（1）甲','站点（2）乙'];
  await write(d,id,words);await columns(d,'j067',id,words);await cycle(d,'j067');
  for(const [i,dx] of [-58,74].entries()){
    await outline(d,id);const old=await geometry(d,id),handle=frame(id)+' [data-word-resize="1,0"]';
    await d.observe(handle);
    await d.pass('j067-resize-'+i,()=>d.drag(handle,dx,0),async p=>{
      const next=await geometry(d,id);close(next.w,old.w+dx,1.8);close(next.h,old.h,.5);
      assert.deepEqual(lines(p),words);await columns(d,'j067-resize-'+i,id,words);
    },id);
  }
  await d.clickGlyph(line(id),0);await d.idle();
  const start=await d.status();await d.key('Backspace');await d.idle();
  assert.equal((await d.status()).cursor,start.cursor);assert.equal((await caret(d)).offset,0);
  d.note('j067-no-body-join',{history:start.cursor,caret:await caret(d)});
  await d.clickGlyph(line(id,1),0);await d.idle();
  const split=await caret(d);d.note('j067-split',{split});assert.equal(split.id,id+'/paragraph/1');assert.equal(split.offset,0);
  await d.pass('j067-merge',()=>d.key('Backspace'),async p=>{
    assert.deepEqual(lines(p),[words.join('')]);const joined=await caret(d);d.note('j067-joined',{joined});
    assert.equal(joined.id,id+'/paragraph/0');assert.equal(joined.offset,words[0].length);await c.shot('j067-joined');
  },id);
  const saved=xml(await d.save('j067',id));
  assert.match(saved,/vert="eaVert"/);assert.doesNotMatch(saved,/<w:textDirection\b/);
  assert.equal(await d.node(page+' p[data-paragraph]','getComputedStyle(n).writingMode'),'horizontal-tb');
  c.passed('UI-J067');
}

export async function checkMove(c){
  const d=await open(c,110),id='73';
  await dimension(d,'t396-width',id,'宽',1.2);await dimension(d,'t396-height',id,'高',.7);
  await outline(d,id);await d.pass('t396-direction',()=>d.tool('横排文字'),async p=>{
    assert.equal(p.box.direction,'horz');assert.deepEqual(lines(p),['Watcher']);assert.equal((await geometry(d,id)).mode,'horizontal-tb');
  },id);
  await outline(d,id);const overflow=frame(id)+'[data-word-box-overflow]';await d.observe(overflow);
  const message=await d.node(overflow,'n.title');assert.match(message,/溢出/);d.note('t396-overflow',{message});await c.shot('t396-overflow');
  await dimension(d,'t396-widen',id,'宽',5.6);await dimension(d,'t396-taller',id,'高',1.8);
  await d.gone(overflow);await d.clickGlyph(line(id),3);await d.observe(frame(id)+'[data-word-text-edit]');
  assert.equal((await caret(d)).offset,3);
  await d.pass('t396-type',()=>d.typing('中'),async p=>{
    assert.deepEqual(lines(p),['Wat中cher']);await c.shot('t396-type');
  },id);
  await back(d,id);await c.shot('t396-back');const saved=xml(await d.save('t396',id));
  assert.match(saved,/vert="horz"/);await d.expect(line(id),'Wat中cher');c.passed('UI-T396');
}

export async function checkLink(c) {
  const d=await open(c,110),id=await draw(d,'t397-source',{x:.13,y:.46,w:222,h:45});
  await back(d,id);
  const dst=await draw(d,'t397-next',{x:.56,y:.46,w:230,h:168});
  await cycle(d,'t397-create');await outline(d,id);
  const link='链接到空文本框',select='.form-popover [aria-label="目标文本框"]';
  await d.pass('t397-link',async()=>{
    await d.tool(link);await d.observe(select);
    const options=await d.node(select,'[...n.options].map(o=>o.value)');d.note('t397-targets',{id,dst,options});
    assert.deepEqual(options,[dst]);await c.valueOf(select,dst);await c.shot('t397-target');
    await d.click('.form-popover form button[type=submit]');await c.waitForForm();
  },async(p,w)=>{
    const other=get(w,dst);assert.equal(p.box.story,other.box.story);assert.notEqual(other.box.story,7);
    assert.equal(other.box.sequence,1);assert.equal(p.box.sequence,0);
  },id);
  await outline(d,dst);await d.observe(action(link)+':disabled');await c.shot('t397-nocycle');
  await d.click(line(id));await d.observe(frame(id)+'[data-word-text-edit]');
  const passage='Valve opening confirmed. Meter seal accepted. Approval transferred. Keep the clearance notice with the team.';
  await d.pass('t397-flow',()=>d.typing(passage),async p=>{
    assert.deepEqual(lines(p),[passage]);
    const result=await order(d,'t397-chain',id,dst);assert.equal(result.cursor.box,dst);
    assert.equal(result.cursor.offset,passage.length);assert.ok(result.first[0].text.length&&result.next[0].start>0);
    await c.shot('t397-flow');
  },id);
  await dimension(d,'t397-resize',dst,'宽',7.8);
  const changed=await order(d,'t397-modified',id,dst),part=changed.next[0];
  await d.clickGlyph(line(dst),5);const cursor=await caret(d);d.note('t397-hit',{cursor});
  assert.equal(cursor.box,dst);assert.equal(cursor.offset,part.start+5);assert.equal(cursor.id,id+'/paragraph/0');
  const saved=xml(await d.save('t397',dst));assert.equal(saved.split(passage).length,2);
  const cold=await order(d,'t397-cold',id,dst);assert.deepEqual(cold.first,changed.first);assert.deepEqual(cold.next,changed.next);c.passed('UI-T397');
}

// Exercise actual mixed text/selection/OOXML. Synthetic insertion cannot
// certify a native input-method candidate rectangle, so this stays partial.
export async function checkTall(c) {
  const d=await open(c,110),id=await draw(d,'t135',{choice:'竖向',vertical:true,x:.59,y:.33});
  const words=['引水A12','站点B12'];await write(d,id,words);await columns(d,'t135',id,words);await cycle(d,'t135');
  await d.expect(line(id),words[0]);await d.expect(line(id,1),words[1]);await d.idle();
  await d.select(line(id),line(id,1),2,2,true);
  const selected=await c.evaluate('getSelection().toString()');d.note('t135-selection',{selected});
  assert.equal(selected.replaceAll(/\s/gu,''),'A12站点');await c.shot('t135-range');
  await d.pass('t135-modify',()=>d.typing('中'),async p=>{
    assert.deepEqual(lines(p),['引水中B12']);assert.equal((await caret(d)).offset,3);
  },id);
  const saved=xml(await d.save('t135',id));assert.match(saved,/vert="eaVert"/);
  await columns(d,'t135-cold',id,['引水中B12']);d.note('t135-limitation',{nativeCandidatePosition:'not exercised'});
}

export async function checkTurn(c) {
  const d=await open(c,110),id='73';let value='Watcher',scale=0;
  for(const [i,replacement] of ['XYZ','123'].entries()){
    if(i)await d.click('.word-zoom-controls button[aria-label="放大"]');
    await d.show(frame(id));
    const ratio=await d.node(frame(id),'n.getBoundingClientRect().width/n.offsetWidth');
    assert.ok(ratio>scale+.01);scale=ratio;
    const state=await geometry(d,id);assert.equal(state.mode,'vertical-lr');assert.match(state.transform,/matrix\(-1, 0, 0, -1/);
    const pt=async k=>{const b=await glyph(d,id,0,k);return {x:b.x,y:b.y+b.h*.3}};
    const mid=await pt(3),from=await pt(5),to=await pt(2);
    assert.ok(from.y<mid.y&&mid.y<to.y);
    await d.pointer('mousePressed',mid,'left',1);await d.pointer('mouseReleased',mid);await d.idle();
    const cursor=await caret(d);d.note('j066-position-'+i,{ratio,state,mid,from,to,cursor});
    assert.equal(cursor.box,id);assert.equal(cursor.offset,3);
    await d.pointer('mousePressed',from,'left',1);await d.pointer('mouseMoved',to,'left',1);await d.pointer('mouseReleased',to);await d.idle();
    const selected=await c.evaluate("(()=>{const s=getSelection();return {text:s.toString(),anchor:s.anchorOffset,focus:s.focusOffset}})()");
    d.note('j066-selection-'+i,{selected});assert.equal(selected.text,value.slice(2,5));assert.ok(selected.anchor>selected.focus);await c.shot('j066-select-'+i);
    value=value.slice(0,2)+replacement+value.slice(5);
    await d.pass('j066-write-'+i,()=>d.typing(replacement),async p=>{
      assert.deepEqual(lines(p),[value]);const out=await caret(d);assert.equal(out.box,id);assert.equal(out.offset,5);await c.shot('j066-write-'+i);
    },id);
    const b=await rect(c,frame(id)),outside={x:b.x+b.w+10,y:b.y+b.h/2};
    const hit=await c.evaluate('(()=>{const el=document.elementFromPoint('+outside.x+','+outside.y+');return !!el.closest(".office-page")&&!el.closest(".word-text-box")})()');
    assert.equal(hit,true);await d.pointer('mousePressed',outside,'left',1);await d.pointer('mouseReleased',outside);await d.idle();
    assert.equal((await geometry(d,id)).edit,false);
  }
  await d.save('j066',id);await d.expect(line(id),value);c.passed('UI-J066');
}

export async function checkHosts(c) {
  const {parseOoxmlXml,childOoxmlElements}=await installed('document/dist/opc/ooxml/xmlAst.js');
  const w='http://schemas.openxmlformats.org/wordprocessingml/2006/main',v='urn:schemas-microsoft-com:vml';
  const wordShape='http://schemas.microsoft.com/office/word/2010/wordprocessingShape',mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
  const hostList=source=>{
    const out=[];
    const text=n=>n.kind==='text'?n.value:(n.children??[]).map(text).join('');
    const walk=(n,parent,branch='')=>{
      if(n.name?.namespaceUri===mc&&['Choice','Fallback'].includes(n.name.localName))branch=n.name.localName;
      if(n.name?.namespaceUri===w&&n.name.localName==='txbxContent'){
        const blocks=childOoxmlElements(n),modern=parent.name.namespaceUri===wordShape;
        assert.equal(parent.name.namespaceUri,modern?wordShape:v);assert.equal(parent.name.localName,modern?'txbx':'textbox');
        assert.ok(blocks.length>0&&blocks.every(b=>b.name.namespaceUri===w&&b.name.localName==='p'));
        out.push({parent:parent.name,branch,blocks:blocks.map(b=>({element:b.name.localName,text:text(b)}))});
      }
      for(const child of childOoxmlElements(n))walk(child,n,branch);
    };
    walk(parseOoxmlXml(xml(source),'word/document.xml'));return out;
  };
  const data=[],clipboard=await installMemoryClipboard(c);
  for(const id of [110,136,147]){
    if(data.length)await c.toggleMax(false);
    const d=await open(c,id,clipboard),hosts=hostList(d.zip),word=await d.word();
    assert.equal(hosts.length,id===136?1:2);
    if(id===147){
      assert.deepEqual(hosts.map(h=>h.branch),['Choice','Fallback']);
      assert.deepEqual(hosts.map(h=>h.parent.namespaceUri),[wordShape,v]);
      assert.deepEqual(hosts[0].blocks,hosts[1].blocks);
    }
    const active=hosts.filter(h=>h.parent.namespaceUri===wordShape).map(h=>h.blocks.map(b=>b.text));
    const records=all(word).filter(p=>!p.box.continuation);
    assert.deepEqual(records.map(lines),active);
    const visible=await c.evaluate('[...document.querySelectorAll(".document-body .office-page .word-text-box-paragraph")].map(n=>n.textContent)');
    assert.deepEqual(visible,active.flat());
    for(const s of visible)assert.equal((await d.text(page)).split(s).length,2);
    const tag='x013-d'+id;await d.show(frame(records[0].drawingId));await c.shot(tag);
    data.push({sample:'D'+id,sha256:sha(readFileSync(join(c.project,files[id][0]))),hosts,active,visible,projection:snapshot(word)});
  }
  const driver=pictures(c);driver.record('box-hosts',null,{data});
  c.passed('X-013');
}

const popoverField=key=>'.form-popover [aria-label="'+key+'"]';
async function fillBoxForm(d,values){
  const c=d.context;
  for(const [name,value] of Object.entries(values)){
    await d.observe(popoverField(name));await c.valueOf(popoverField(name),String(value));
  }
  await d.click('.form-popover form button[type=submit]');await c.waitForForm();
}
export async function checkBoxThree(c){
  const d=await open(c,110),id=await draw(d,'chain-first',{x:.13,y:.46,w:222,h:45});
  await back(d,id);
  const mid=await draw(d,'chain-mid',{x:.56,y:.46,w:222,h:45});await back(d,mid);
  const last=await draw(d,'chain-last',{x:.28,y:.64,w:330,h:150});
  await cycle(d,'chain-create');
  const link='链接到空文本框',cut='断开文本框链接';
  for(const [i,other] of [mid,last].entries()){
    await outline(d,id);
    await d.pass('chain-link-'+other,async()=>{
      await d.tool(link);await fillBoxForm(d,{'目标文本框':other});
    },async(p,w)=>{
      const box=get(w,other).box;assert.equal(p.box.story,box.story);assert.equal(box.sequence,i+1);
    },id);
  }
  const passage='The spillway crew inspected the gate. Keep access clear for the second shift. Archive the signed record at the control room.';
  const check=async(tag,ids)=>{
    const parts=[];
    for(const target of ids){
      const list=await fragments(d,target);assert.equal(list.length,1);assert.ok(list[0].text.length>0);
      assert.equal(list[0].start,parts.join('').length);assert.equal(list[0].id,id+'/paragraph/0');
      parts.push(list[0].text);
    }
    d.note(tag,{ids,parts});assert.equal(parts.join(''),passage);await d.shot(tag);
    return parts;
  };
  await d.click(line(id));await d.observe(frame(id)+'[data-word-text-edit]');
  await d.pass('chain-fill',()=>d.typing(passage),async p=>assert.deepEqual(lines(p),[passage]),id);
  const sequence=[id,mid,last],frags=await check('chain-before-cut',sequence);
  await d.save('chain-before',last);
  assert.deepEqual(await check('chain-restored',sequence),frags);
  await outline(d,mid);await d.observe(action(link)+':disabled');
  await d.pass('chain-cut',()=>d.tool(cut),async(p,w)=>{
    assert.deepEqual(lines(p),['']);assert.equal(p.box.continuation,false);assert.equal(p.box.story,undefined);
    assert.equal(get(w,last).box.sequence,1);assert.deepEqual(lines(get(w,id)),[passage]);
  },mid);
  const joined=await check('chain-cut',[id,last]);assert.equal(joined[1],frags[1]+frags[2]);
  const saved=xml(await d.save('chain-after',last));assert.equal(saved.split(passage).length,2);
  assert.deepEqual(await check('chain-reopened',[id,last]),joined);
  c.passed('WC-087');
}
export async function checkBoxInsets(c){
  const d=await open(c,11),id='1';
  const words=['甲乙丙丁','一二三四','东南西北','上下左右','春夏秋冬','江河湖海','梅兰竹菊','金木水火','高低远近','出入平安'];
  await d.click(tab('insert'));
  await d.pass('insets-add',async()=>{
    await d.tool('自定义文本框');
    await fillBoxForm(d,{'名称':'边距验证','文本':words.join('\n'),'宽（pt）':113,'高（pt）':108,
      '左内边距（pt）':15,'右内边距（pt）':6,'上内边距（pt）':5,'下内边距（pt）':3});
  },async p=>{
    assert.deepEqual(p.box.insets,{left:15,right:6,top:5,bottom:3});assert.deepEqual(lines(p),words);
  },id);
  await d.show(frame(id));
  const padding=await d.node(frame(id),'["Left","Right","Top","Bottom"].map(k=>parseFloat(getComputedStyle(n)["padding"+k]))');
  for(const [i,v] of [15,6,5,3].entries())close(padding[i],v*4/3,.05);
  d.note('insets-layout',{padding});await d.shot('insets-horizontal');await d.save('insets-horizontal',id);
  await outline(d,id);
  await d.pass('insets-direction',()=>d.tool('竖排文字'),async p=>{
    assert.equal(p.box.direction,'eaVert');assert.deepEqual(lines(p),words);
  },id);
  for(const tag of ['insets-vertical','insets-cold']){
    if(tag==='insets-cold')await d.save('insets-vertical',id);
    await columns(d,tag,id,words);
    const bounds=await rect(c,frame(id)),first=await glyph(d,id,0,0),last=await glyph(d,id,words.length-1,0);
    const info=await geometry(d,id);
    const mask=await d.node(frame(id),'getComputedStyle(n).overflow');
    d.note(tag+'-bounds',{bounds,first,last,info,mask});
    assert.ok(first.x>bounds.x&&first.x<bounds.x+bounds.w&&last.x<bounds.x);
    assert.ok(info.overflow);assert.match(mask,/hidden|clip/u);
  }
  c.passed('WC-083','WC-086');
}
export async function checkBoxArt(c){
  const d=await open(c,146),id='1',text='MARKER TITLE',initial='textArchUp',next='textWave1';
  const edit=async(label,preset)=>{
    await d.tool(label);await fillBoxForm(d,{'艺术字正文':text,'形态':preset});
  };
  await d.click(tab('insert'));
  await d.pass('title-arch',()=>edit('插入艺术字',initial),async p=>{
    assert.equal(p.box.wordArtPreset,initial);assert.deepEqual(lines(p),[text]);
  },id);
  await d.show(frame(id));await d.click(frame(id));
  const art='.document-ribbon [role=tab][aria-label="艺术字格式"]';
  await d.observe(art);if(!await d.has(art+'[aria-selected=true]'))await d.click(art);
  await d.pass('title-wave',()=>edit('编辑艺术字',next),async p=>{
    assert.equal(p.box.wordArtPreset,next);assert.deepEqual(lines(p),[text]);
  },id);
  const check=async tag=>{
    const out=await d.node(frame(id),'[n.dataset.wordArt,n.querySelector("svg text")?.textContent,n.querySelector("svg text")?.getNumberOfChars()]');
    d.note(tag,{out});assert.deepEqual(out,[next,text,text.length]);await d.shot(tag);
  };
  await check('title-wave');await d.save('title-wave',id);await check('title-wave-cold');c.passed('WC-077');
}
export async function checkBoxNumbered(c){
  const {makeNumbered}=await import('./docx-box-contract-cases.mjs');
  const d=await open(c,11,undefined,makeNumbered),id='1';
  const outside=w=>w.blocks.filter(b=>b.type==='paragraph').map(b=>[b.id,b.text,b.listMarker?.text]);
  const verify=async(tag,text)=>{
    const w=await d.word(),box=get(w,id),values=lines(box);
    await d.show(frame(id));
    const markers=await d.node(frame(id),'[...n.querySelectorAll("[data-word-box-paragraph]")].map(node=>[node.dataset.wordBoxMarker,getComputedStyle(node,"::before").content])');
    d.note(tag,{values,markers});assert.deepEqual(values,['Alpha',text,'Gamma']);
    assert.deepEqual(markers.map(a=>a[0]),['1.','2.','3.']);
    for(const [marker,paint] of markers)assert.ok(paint.includes(marker));
    assert.deepEqual(outside(w),outside(d.original));await d.shot(tag);
  };
  await verify('list-before','Bravo');await d.clickGlyph(line(id,1),1);
  await d.pass('list-type',()=>d.typing('中'),async()=>verify('list-after','B中ravo'),id);
  await d.save('list-numbered',id);await verify('list-cold','B中ravo');c.passed('WC-084');
}

export async function checkBoxMetrics(c) {
  const d = await open(c,136), id = '900', box = get(d.original,id);
  assert.deepEqual(lines(box),['Independent radio dispatch.']);
  const inspectFrame = async (selector,stage,text,focus = 0) => {
    await d.show(selector);
    const state = await readNode(c,selector,n => {
      const story = n.querySelector('.word-text-box-story');
      const ctx = document.createElement('canvas').getContext('2d');
      const rows = [...story.querySelectorAll('.word-text-box-paragraph')].map(p => {
        const style = getComputedStyle(p);
        const font = getComputedStyle(p.querySelector('span'));
        ctx.font = [font.fontStyle,font.fontWeight,font.fontSize,font.fontFamily].join(' ');
        const m = ctx.measureText(p.textContent);
        const range = document.createRange();
        range.selectNodeContents(p);
        const b = range.getBoundingClientRect();
        const hit = document.elementsFromPoint(b.left + 2,b.top + b.height / 2).some(t => p.contains(t));
        return {text:p.textContent,hit,size:parseFloat(font.fontSize),family:font.fontFamily,
          height:m.fontBoundingBoxAscent + m.fontBoundingBoxDescent,line:parseFloat(style.lineHeight),gap:parseFloat(style.marginBottom)};
      });
      const frame = getComputedStyle(n);
      return {width:parseFloat(frame.width),height:parseFloat(frame.height),top:story.scrollTop,
        inner:story.clientHeight,content:story.scrollHeight,rows};
    });
    d.note(stage,state);
    close(state.width,box.width * 4/3);
    close(state.height,box.height * 4/3);
    assert.deepEqual(state.rows.map(r => r.text),text);
    for (const r of state.rows) {
      close(r.size,13 * 4/3);
      assert.match(r.family,/Arial/u);
      close(r.gap,r === state.rows.at(-1) ? 0 : 10 * 4/3);
      close(r.line,r.height * 1.15);
    }
    if (text.length === 2) {
      close(state.inner,(box.height - box.box.insets.top - box.box.insets.bottom) * 4/3,1);
      assert.ok(state.content > state.inner);
      assert.equal(state.top > 0,focus === 1);
      assert.deepEqual(state.rows.map(r => r.hit),[focus === 0,focus === 1]);
    }
    await c.shot('box-metrics-' + stage);
  };
  await inspectFrame(frame(id),'initial',lines(box));
  await d.clickGlyph(line(id),12);
  const split = ['Independent ','radio dispatch.'];
  await d.pass('box-split',() => d.key('Enter'),async p => assert.deepEqual(lines(p),split),id);
  await d.clickGlyph(line(id),1);
  await d.key('ArrowDown');
  assert.equal((await caret(d)).id,id + '/paragraph/1');
  await inspectFrame(frame(id),'scroll',split,1);
  await d.clickGlyph(line(id,1),1);
  await d.idle();
  const cursor = await caret(d);
  d.note('hit-second',{cursor});
  assert.equal(cursor.id,id + '/paragraph/1');
  assert.equal(cursor.offset,1);
  await d.select(line(id,1),line(id,1),0,5,true);
  assert.equal(await c.evaluate('getSelection().toString()'),'radio');
  const changed = ['Independent ','Radio dispatch.'];
  await d.pass('box-change',() => d.typing('Radio'),async p => assert.deepEqual(lines(p),changed),id);
  await d.save('box-metrics',id);
  await d.click('button.document-mode[aria-label="只读"]');
  const preview = '.document-reading-controls button[aria-label="打印预览"]';
  await d.observe(preview);
  await inspectFrame(page + ' .word-text-box','reading',changed);
  await d.click(preview);
  await inspectFrame('.word-print-preview[open] .word-print-paper .word-text-box','preview',changed);
  const {collectDownloads} = await import('./check-docx-theme-print-desktop.mjs');
  await c.evaluate('(' + collectDownloads + ')()');
  try {
    await d.click('dialog.word-print-preview[open] [data-word-print-export-pdf]:enabled');
    const bytes = Buffer.from(await c.until(() => c.evaluate('window.docxThemePdf'),'box PDF'),'base64');
    if (c.savedChecklistSamples) writeFileSync(join(c.savedChecklistSamples,'box-metrics.pdf'),bytes);
    const {getDocument} = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const task = getDocument({data:new Uint8Array(bytes),verbosity:0});
    try {
      const pdf = await task.promise, items = [];
      for (let i = 1; i <= pdf.numPages; i++) {
        const page = await pdf.getPage(i);
        const text = await page.getTextContent();
        for (const item of text.items) if (item.str) items.push({i,s:item.str,x:item.transform[4],y:item.transform[5],h:item.height});
      }
      d.note('pdf',{sha:sha(bytes),items});
      const first = items.filter(item => item.s.trim() === changed[0].trim());
      assert.equal(first.length,1);
      close(first[0].h,13);
      assert.doesNotMatch(items.map(item => item.s).join(''),/Radio dispatch/u);
      assert.ok(items.some(item => item.s === 'Note anchor counter.'));
    } finally { await task.destroy(); }
  } finally { await c.evaluate('window.docxFinishTheme()'); }
  await d.key('Escape');
  await d.gone('.word-print-preview[open]');
  c.passed('DOCX independent frame metrics');
}
