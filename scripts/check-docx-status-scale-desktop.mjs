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
import {book,values} from './check-docx-story-paper-desktop.mjs';
import {controlDriver} from './check-docx-oc-controls-desktop.mjs';
export {book};

const root='.word-status-tools ',entry=root+'input[data-zoom]',slider=root+'input.word-zoom-slider';
const button=label=>root+'button[aria-label="'+label+'"]';
const arrow=button('显示比例菜单'),best=button('最佳显示比例');
const panel='.word-zoom-menu',input=panel+' input[type=number]';
const q=s=>'document.querySelector('+JSON.stringify(s)+')';

async function start(c,name,prepare) {
  const t=await controlDriver(c,book[0],name,prepare),{d}=t;
  const title=await t.focus();
  const para='.document-body .office-page p[data-paragraph="'+title.id+'"]';
  const view=()=>c.evaluate(`(()=>{
    const doc=document.querySelector('.document-body'),body=doc.getBoundingClientRect(),style=getComputedStyle(doc);
    const page=document.querySelector('.document-body .office-page[data-document-page="1"]'),box=page.getBoundingClientRect();
    const area=getComputedStyle(page),scale=+page.style.getPropertyValue('--word-page-zoom');
    const left=parseFloat(style.paddingLeft),right=parseFloat(style.paddingRight);
    const track=${q(slider)},rail=track.parentElement;
    const pages=Array.from(doc.querySelectorAll('.office-page[data-document-page]')).map(p=>p.getBoundingClientRect());
    return {percent:${q(entry)}.value,slider:track.valueAsNumber,fraction:Number(rail.style.getPropertyValue('--word-zoom-fraction')),
      scale,visible:pages.filter(p=>p.top<body.bottom&&p.bottom>body.top&&p.left<body.right&&p.right>body.left).length,
      width:box.width,height:box.height,base:page.offsetWidth,top:box.top-body.top,bottom:body.bottom-box.bottom,
      marginLeft:box.left-body.left,marginRight:body.left+doc.clientWidth-box.right,
      textLeft:box.left-body.left+parseFloat(area.paddingLeft)*scale,textRight:body.left+doc.clientWidth-box.right+parseFloat(area.paddingRight)*scale,
      size:doc.clientWidth-left-right,areaHeight:doc.clientHeight,content:page.offsetWidth-parseFloat(area.paddingLeft)-parseFloat(area.paddingRight),
      x:doc.scrollLeft,y:doc.scrollTop,horizontal:doc.scrollWidth>doc.clientWidth+1,vertical:doc.scrollHeight>doc.clientHeight,
      first:${q(para)}?.textContent,page:document.querySelector('.word-page-status')?.textContent,
      font:getComputedStyle(${q(para)}).fontSize,mode:document.querySelector('.word-zoom-menu [aria-checked=true]')?.ariaLabel};
  })()`);
  const record=async(label,n)=>{
    await t.idle();
    const state=await view();
    t.log(label,{state});
    assert.equal(state.percent,Math.round(state.scale*100)+'%');
    if(n!==undefined)assert.equal(state.percent,n+'%',label);
    assert.equal(state.slider,Math.min(500,Math.max(10,Math.round(state.scale*100))));
    assert.ok(Math.abs(state.width-state.base*state.scale)<2.6,label+' paper');
    return state;
  };
  const open=async(which=entry)=>{
    await t.click(which);await d.observe(input);
    const menu=await c.evaluate(`({
      choices:Array.from(document.querySelectorAll('.word-zoom-menu [role=radio]'),e=>e.ariaLabel),
      on:Array.from(document.querySelectorAll('.word-zoom-menu [aria-checked=true]'),e=>e.ariaLabel),
      value:${q(input)}.valueAsNumber,locked:${q(input)}.disabled
    })`);
    t.log('menu',{menu,which});
    assert.deepEqual(menu.choices,['200%','100%','75%','页宽','文字宽度','整页']);
    assert.ok(menu.on.length<=1);
    assert.equal(menu.value+'%',(await view()).percent);
    return menu;
  };
  const close=async()=>{
    await d.press('Escape','Escape',27);await t.idle();
    assert.ok(!await c.evaluate('Boolean('+q(input)+')'));
  };
  const choose=async(label,n)=>{
    await t.click(panel+' [role=radio][aria-label="'+label+'"]');
    const selected=await record('picked '+label,n);
    assert.equal(selected.mode,label);
    assert.equal(await t.read(input,'disabled'),!label.endsWith('%'));
    assert.equal(await t.read(input,'value')+'%',selected.percent);
    return selected;
  };
  const pick=async(label,n)=>{await open();const state=await choose(label,n);await close();return state};
  const finish=async()=>{
    assert.deepEqual(values(await d.word()),values(t.word));assert.equal((await d.status()).cursor,0);assert.equal((await d.status()).dirty,false);
    await t.shot('done');
  };
  const probe=async(label,selector)=>{
    const b=await c.evaluate(`(()=>{const r=${q(selector)}.getBoundingClientRect();return {x:r.x+r.width/2,y:r.y+r.height/2}})()`);
    await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...b});
    await c.until(()=>c.evaluate(q('[role=tooltip]')+'?.textContent==='+JSON.stringify(label)),label);
    await t.shot('tooltip');
  };
  return {...t,title,para,view,record,open,close,choose,pick,finish,probe};
}

export async function statusZoom(c){
  const t=await start(c,'status-menu'),{d}=t;
  const original=await t.record('original',100);
  const before=await d.cursor();
  for(const owner of [entry,arrow]){
    const start=await t.open(owner);assert.deepEqual(start.on,['100%']);
    await t.shot(owner===arrow?'arrow':'percent');
    await t.close();
    const cursor=await d.cursor();t.log('cancelled',{before,cursor});
    assert.equal(cursor?.id,before.id);assert.equal(cursor.offset,before.offset);
    const after=await t.record('unchanged',100);assert.equal(after.y,original.y);
  }
  const enlarged=await t.pick('200%',200);assert.ok(enlarged.vertical);
  assert.ok(Math.abs(enlarged.width-2*original.width)<1);
  await d.clickGlyph(t.para,3);assert.equal((await d.cursor()).offset,3);
  const back=await t.open();assert.deepEqual(back.on,['200%']);assert.equal(back.value,200);
  await t.shot('200');
  const edit=async value=>{
    await t.click(input);
    await c.evaluate(q(input)+'.select()');
    await c.call('Input.insertText',{text:String(value)});
    await d.press('Enter','Enter',13);await t.idle();
  };
  await edit(113);await t.record('percent',113);
  assert.equal(await t.read(input,'value'),'113');
  for(const [key,number,n] of [['ArrowUp',38,114],['ArrowDown',40,113]]){
    await d.press(key,key,number);await t.idle();await t.record(key,n);
  }
  await edit(750);assert.equal(await t.read(input,'ariaInvalid'),'true');
  await t.record('invalid',113);await t.shot('invalid');await t.close();
  await t.record('cancelled input',113);
  const manual=await t.open();assert.equal(manual.value,113);assert.equal(manual.on.length,0);
  const normal=await t.choose('100%',100);await t.close();
  assert.equal(normal.page,original.page);
  assert.equal(normal.fraction,.5);
  await t.press('显示比例','view');await d.observe('dialog.word-zoom-dialog[open]');
  assert.equal(await t.read('dialog.word-zoom-dialog input[type=number]','value'),'100');
  assert.equal(await t.read('dialog.word-zoom-dialog [aria-checked=true]','ariaLabel'),'100%');
  await t.shot('ribbon');await t.click('dialog.word-zoom-dialog button[aria-label=取消]');
  const reduced=await t.pick('75%',75);
  await c.resize(920,760);
  const narrower=await t.record('narrow',75);await t.shot('narrow');
  assert.ok(narrower.size<reduced.size);assert.ok(narrower.visible>=1);
  assert.equal(narrower.page,reduced.page);
  await t.finish();
  c.passed('UI-D065','UI-D070','UI-D071','UI-D072','UI-D076');
}

const rect=async(c,selector)=>c.evaluate(`(()=>{
  const b=${q(selector)}.getBoundingClientRect();
  return {x:b.x+b.width/2,y:b.y+b.height/2,w:b.width};
})()`);
const visible=async(c,s)=>c.evaluate(q(s)+'.getClientRects().length>0');
async function statusOptions(c,t,feature,enabled){
  const {x,y}=await rect(c,'.word-page-status');
  for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,button:'right',buttons:type==='mousePressed'?2:0,x,y,clickCount:1});
  const option='[role=menuitemcheckbox][aria-label="'+feature+'"]';
  await t.d.observe(option);
  const choices=await c.evaluate('Array.from(document.querySelectorAll("[role=menuitemcheckbox]"),e=>[e.ariaLabel,e.ariaChecked,e.textContent])');
  t.log('options '+feature,{choices});
  assert.equal(await t.read(option,'ariaChecked'),String(!enabled));
  await t.shot('state-'+feature+'-'+enabled);
  await t.click(option);
  assert.equal(await visible(c,feature==='显示比例'?entry:slider),enabled);
  await t.shot('changed-'+feature+'-'+enabled);
}
async function scrub(c,t,to,click=false){
  const {x,y,w}=await rect(c,slider);
  const thumb=await rect(c,root+'.word-zoom-thumb');
  const dest=x+(to-.5)*(w-thumb.w);
  const start=click?dest:thumb.x;
  const dispatch=(type,px)=>c.call('Input.dispatchMouseEvent',{type,x:px,y,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  await dispatch('mousePressed',start);
  if(!click)for(let i=1;i<=8;i++)await dispatch('mouseMoved',start+(dest-start)*i/8);
  await dispatch('mouseReleased',dest);
  await t.idle();
}

export async function statusSlider(c){
  const t=await start(c,'status-slider'),{d}=t;
  const original=await t.record('initial',100);
  assert.equal(original.fraction,.5);
  const less=button('缩小'),more=button('放大');
  await t.click(less);await t.record('smaller',90);
  await t.click(less);await t.click(less);const lower=await t.record('repeat',70);
  assert.ok(lower.fraction<.5);
  await scrub(c,t,0);
  const min=await t.record('left',10);assert.equal(min.fraction,0);
  assert.equal(await t.read(less,'disabled'),true);await t.shot('min');
  await scrub(c,t,.5);await t.record('centre',100);
  await t.click(more);
  const larger=await t.record('larger',110);assert.ok(larger.fraction>.5);
  await scrub(c,t,1);
  const max=await t.record('right',500);assert.equal(max.fraction,1);
  assert.ok(max.horizontal&&max.vertical);assert.equal(await t.read(more,'disabled'),true);
  await t.shot('max');
  const second='.document-body .office-page[data-document-page="2"] p[data-paragraph]';
  const id=await c.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(second)+')).find(p=>p.textContent.trim().length>2)?.dataset.paragraph');
  assert.ok(id);await d.clickGlyph(second+'[data-paragraph="'+id+'"]',1);await t.idle();
  assert.equal((await d.cursor()).page,2);
  await d.clickGlyph(t.para,2);await t.idle();
  const back=await d.cursor();assert.equal(back.page,1);assert.equal(back.id,t.title.id);assert.equal(back.offset,2);
  await t.shot('back');
  await scrub(c,t,.5);await t.record('restored',100);
  await scrub(c,t,.74,true);
  const track=await t.record('track');
  assert.ok(track.slider>250&&track.slider<330);
  await statusOptions(c,t,'显示比例',false);
  assert.ok(await visible(c,slider));
  await scrub(c,t,.5);
  await statusOptions(c,t,'显示比例',true);
  await t.record('field restored',100);
  await statusOptions(c,t,'缩放滑块',false);
  for(const s of [less,slider,more])assert.ok(!await visible(c,s));
  assert.ok(await visible(c,entry));
  await t.pick('75%',75);
  await statusOptions(c,t,'缩放滑块',true);
  for(const s of [less,slider,more])assert.ok(await visible(c,s));
  const restored=await t.record('track restored',75);
  assert.equal(restored.font,original.font);
  await d.clickGlyph(t.para,3);
  const edited=await t.step('edit',()=>d.typing('复核'),values);
  assert.equal(edited.blocks.find(x=>x.id===t.title.id).text,t.title.text.slice(0,3)+'复核'+t.title.text.slice(3));
  await t.cold('slider',values);
  c.passed('UI-D048','UI-D049','UI-D066','UI-D067','UI-D068');
}

function fitted(state,kind){
  const textMode=kind==='text';
  const source=textMode?state.content:state.base;
  assert.ok(Math.abs(source*state.scale-state.size)<=3,kind+' must fill viewport');
  const a=textMode?state.textLeft:state.marginLeft,b=textMode?state.textRight:state.marginRight;
  assert.ok(Math.abs(a-b)<4&&a>=0&&a<45,'centred target '+a+' '+b);
}
export async function statusFit(c){
  const t=await start(c,'status-fit',xml=>xml.replace('w:left="1224"','w:left="2040"').replace('w:right="1224"','w:right="2040"'));
  await t.record('original',100);
  await t.pick('200%',200);
  await t.probe('最佳显示比例',best);
  await t.click(best);
  const wide=await t.record('wide');fitted(wide,'width');await t.shot('wide');
  await c.resize(1230,860);await t.idle();
  const narrow=await t.record('narrow');fitted(narrow,'width');assert.ok(narrow.scale<wide.scale);
  await t.pick('页宽');await t.press('导航窗格','view');await t.idle();
  const settled=async()=>{const state=await t.view();return Math.abs(state.width-state.size)<3};
  await c.until(settled,'width after showing navigation');
  const panel=await t.record('navigation');fitted(panel,'width');assert.ok(panel.scale<narrow.scale);
  await t.shot('navigation');
  await t.press('导航窗格','view');await t.idle();
  await c.until(settled,'width after closing navigation');
  const full=await t.record('plain');fitted(full,'width');assert.equal(full.percent,narrow.percent);
  const text=await t.pick('文字宽度');fitted(text,'text');assert.ok(text.scale>full.scale);
  assert.ok(text.content<560);assert.ok(text.marginLeft<0&&text.marginRight<0);
  await t.shot('text');
  await t.press('多页','view');await t.idle();
  await t.pick('200%',200);await t.click(best);
  const spread=await t.record('spread');assert.ok(spread.scale<narrow.scale);
  const widths=await c.evaluate('Array.from(document.querySelectorAll(".document-body .office-page[data-document-page]"),p=>{const r=p.getBoundingClientRect();return [r.left,r.right,r.top]})');
  t.log('spread bounds',{widths});
  assert.ok(widths.some((p,i)=>widths.some((q,j)=>j!==i&&Math.abs(p[2]-q[2])<1&&Math.abs(p[0]-q[0])>100)));
  assert.ok(Math.abs(spread.width*2+12-spread.size)<4);
  await t.shot('spread');
  await t.d.clickGlyph(t.para,1);
  assert.equal((await t.d.cursor()).id,t.title.id);
  await t.finish();
  c.passed('UI-D064','UI-D073','UI-D074');
}

export async function statusOrientation(c){
  const t=await start(c,'status-page');
  const check=async label=>{
    const state=await t.record(label);
    const foot=await c.evaluate(`(()=>{
      const b=document.querySelector('.document-body').getBoundingClientRect(),p=document.querySelector('.document-body .office-page');
      const footer=p.querySelector('footer[data-word-story]');
      return {page:p.getBoundingClientRect().bottom,body:b.bottom,y:footer?.getBoundingClientRect().bottom,text:footer?.textContent};
    })()`);
    t.log('footer '+label,{foot});
    assert.ok(state.top>=-1&&state.bottom>=-1,label+' whole page');
    assert.ok(foot.y&&foot.y<foot.body);await t.shot(label);return state;
  };
  await t.pick('整页');
  const normal=await check('portrait');
  await c.resize(1440,730);await t.idle();
  const small=await check('shorter');assert.ok(small.scale<normal.scale);
  const layouts=w=>w.sections.map(s=>s.pageLayout);
  const changed=await t.step('landscape',async()=>{
    await t.press('纸张方向','layout');await t.click('[role^=menuitem][aria-label=横向]');
  },layouts);
  const page=layouts(changed)[0];assert.ok(page.width>page.height);
  const wide=await check('landscape');assert.ok(wide.width>wide.height&&wide.scale>small.scale);
  await t.cold('orient',layouts);
  c.passed('UI-D075');
}
