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
import {readFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8} from 'fflate';
import {book,openTitleSelection} from './check-docx-mini-ribbon-desktop.mjs';
import {q,sha,values} from './check-docx-story-paper-desktop.mjs';

export {book};
const menu='.overlay-layer [role=menu][data-word-menu]';
const item=label=>menu+' [role=menuitem][aria-label='+q(label)+']';
const parent=item('更换背景'),child=item('本地图片');
const form='dialog.word-settings[open][aria-label="图片背景…"]';
const paper='.document-body .office-page[data-document-page]';
const print='dialog.word-print-preview[open]';
const printed=print+' .word-print-sheets .word-print-paper > .office-page';

function point(selector,arrow){
  const n=document.querySelector(selector);
  const r=new Range();
  r.selectNodeContents(document.createTreeWalker(n,NodeFilter.SHOW_TEXT).nextNode());
  const box=(arrow?n.querySelector('.icon:last-child'):r).getBoundingClientRect();
  const x=box.left+box.width/2,y=box.top+box.height/2;
  if(!box.width||!box.height||!n.contains(document.elementFromPoint(x,y)))throw Error('obscured context entry');
  return {x,y};
}
function painted(scope){
  return [...document.querySelectorAll(scope)].map(page=>{
    const photo=page.querySelector(':scope > .word-page-background-image');
    return {width:page.clientWidth,height:page.clientHeight,
      photo:photo&&{visible:photo.tagName==='IMG'&&photo.complete&&photo.naturalWidth>0,
        size:[photo.offsetWidth,photo.offsetHeight],pixels:[photo.naturalWidth,photo.naturalHeight]}};
  });
}

export async function contextBackground(c){
  const s=await openTitleSelection(c,'context-background',{context:true});
  try{await verify(c,s)}finally{await s.clip.dispose()}
}
async function verify(c,t){
  const {d,shotAt,log,click,idle}=t;
  const file=join(c.project,book[0]),baseline=await d.status();
  const name='docx-72-berth-route.png',dir=join(c.project,'files'),target=join(dir,name);
  const source=join(c.mediaFixture,'__echoink_document_fixtures__','docx',name);
  const png=readFileSync(source);
  copyFileSync(source,target);assert.deepEqual(readFileSync(target),png);
  const size=[png.readUInt32BE(16),png.readUInt32BE(20)];
  log('image',{name,sha256:sha(png),size});
  const look=(fn,...args)=>c.evaluate('('+fn+')('+args.map(q).join(',')+')');
  const untouched=async label=>{
    const w=await d.word(),now=await d.status(),rows=await look(painted,paper);
    log(label,{revision:now.revision,dirty:now.dirty,cursor:now.cursor,rows,selection:await t.selected()});
    assert.equal(rows.length,6);assert.ok(rows.every(row=>!row.photo));
    assert.equal(sha(readFileSync(file)),t.report.initial);
    for(const key of ['id','cursor','revision','dirty'])assert.equal(now[key],baseline[key]);
    assert.deepEqual(w,t.word);
  };
  const hover=async(label,arrow,initial=false)=>{
    if(!initial){
      await t.right(await t.select());
      assert.equal(await t.selected(),'观测站');
    }
    await d.observe(parent+':enabled');
    await c.evaluate('document.querySelector('+q(parent)+').scrollIntoView({block:"nearest"})');await idle();
    const pos=await look(point,parent,arrow);
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...pos});
    await d.observe(child+':enabled');
    const state=await look((menu,parent,child)=>{
      const a=document.querySelector(parent),b=document.querySelector(child);
      return {levels:document.querySelectorAll(menu).length,expanded:a.ariaExpanded,scope:b.querySelector('small')?.textContent,
        distinct:a.closest('[role=menu]')!==b.closest('[role=menu]'),
        entries:[...b.closest('[role=menu]').querySelectorAll('button')].map(n=>n.ariaLabel)};
    },menu,parent,child);
    log(label,{state,pos});await shotAt(label);
    assert.deepEqual(state,{levels:2,expanded:'true',scope:'整篇文稿',distinct:true,entries:['本地图片']});
    await untouched(label+' draft');
  };
  for(const [label,arrow] of [['label',false],['arrow',true]]){
    await hover(label,arrow,!arrow);
    await t.esc();await d.observe(parent+'[aria-expanded=false]');
    assert.equal(await t.visible(child),false);
    await t.esc();assert.equal(await t.visible(parent),false);
    await untouched(label+' dismissed');assert.equal(await t.selected(),'观测站');
  }
  c.passed('UI-F089');

  const choose=async(label,cancel=false)=>{
    await hover(label,true);await click(child);
    await c.until(()=>c.evaluate('Boolean('+c.pickerAddress+')'),'local picture picker');
    await c.evaluate('(()=>{const t='+c.pickerAddress+';t.value='+q(dir)+';t.form.requestSubmit()})()');
    await c.waitForFolder(dir);
    if(cancel)await t.esc();
    else await c.evaluate(c.pickerRow(target)+'.click();'+c.pathPicker+'.querySelector(".path-picker-accept").click()');
    await c.until(()=>c.evaluate('!'+c.pathPicker),'picker dismissed');
    if(cancel){await untouched('cancelled picker');return}
    await d.observe(form+' .word-background-sample');
  };
  const sample=async (mode,stage)=>{
    const details=await look(async form=>{
      const n=document.querySelector(form);
      const box=n.querySelector('.word-background-sample'),image=new Image();
      image.src=getComputedStyle(box).backgroundImage.slice(5,-2);
      await image.decode();
      return {pixels:[image.naturalWidth,image.naturalHeight],size:box.style.backgroundSize,
        mode:n.querySelector('[name=backgroundMode]').value,caption:n.querySelector('.word-background-caption').innerText};
    },form);
    log('sample '+mode,{details});await shotAt('sample-'+stage+'-'+mode);
    assert.equal(details.mode,mode);assert.deepEqual(details.pixels,size);
    if(mode==='frame')assert.equal(details.size,'100% 100%');
    else assert.match(details.size,/^40%(?: auto)?$/u);
    assert.ok(details.caption.includes(name));
    assert.match(details.caption,/整篇文稿.*打印背景/u);
    await untouched('sample '+mode+' unchanged');
  };
  await choose('picker',true);
  await choose('preview');
  await sample('frame','preview');await d.fill('backgroundMode','tile');await sample('tile','preview');
  await click(form+' button[aria-label="取消"]');
  await c.until(()=>c.evaluate('!document.querySelector('+q(form)+')'),'picture draft cancelled');
  await untouched('cancelled preview');
  assert.equal(await t.selected(),'观测站');
  await choose('apply');await sample('frame','apply');
  await t.edit(d.submit);
  const mounted=async(label,on,scope=paper)=>{
    let rows;
    try{
      await c.until(async()=>{
        rows=await look(painted,scope);
        return rows.length===6 && rows.every(r=>on?r.photo?.visible:!r.photo);
      },label+' all six document surfaces');
    }finally{log(label,{rows})}
    if(on)for(const row of rows){
      assert.deepEqual(row.photo.pixels,size);
      assert.ok(Math.abs(row.photo.size[0]-row.width)<2 && Math.abs(row.photo.size[1]-row.height)<2);
    }
    await shotAt(label);
  };
  const applied=await d.word(),image=applied.pageBackgroundImage;
  assert.equal(image.tile,false);assert.deepEqual(values(applied),values(t.word));
  await mounted('applied',true);
  await t.round(async stage=>{
    const now=await d.word();
    assert.deepEqual(now.pageBackgroundImage,stage==='undo'?t.word.pageBackgroundImage:image);
    assert.deepEqual(values(now),values(t.word));await mounted(stage,stage==='redo');
  });
  await click('.office-file-menu');await click('[role=menuitem][aria-label="打印预览"]');
  const check=print+' [data-word-print-option=background]';
  await d.observe(printed);
  for(const [index,on] of [false,true,false].entries()){
    if(await t.value(check,'checked')!==on)await click(check);
    await mounted('printed-'+index+'-'+on,on,printed);
  }
  await t.esc();await mounted('after-print',true);
  assert.equal(sha(readFileSync(file)),t.report.initial);
  const {b,changed}=await t.save();
  assert.match(strFromU8(b['word/document.xml']),/<w:background\b/u);
  assert.ok(changed.includes(image.resourceId));
  assert.deepEqual(Buffer.from(b[image.resourceId]),png);
  const reopened=await d.word();
  assert.deepEqual(reopened.pageBackgroundImage,image);assert.deepEqual(values(reopened),values(t.word));
  await mounted('reopened',true);
  assert.deepEqual(readFileSync(source),png);
  c.passed('UI-F090');
}
