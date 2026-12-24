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
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {session,book} from './check-docx-shape-drawing-desktop.mjs';

export {book};
export const station=['docx-98-pumping-station-wordart.docx'];
const panel='.form-popover .word-art-form';
const control=label=>panel+' [aria-label="'+label+'"]';
const art=id=>'.document-body .office-page [data-word-text-box="'+id+'"]';
const first='.document-body .office-page';
const tab='.document-ribbon:not([hidden]) [data-office-tab=insert]';

async function open(c,key,source){
  const {d,note,t,draw,list,wait,history,bounds}=await session(c,key,source);
  const state=async()=>Promise.all((await list()).map(draw));
  const change=async(tag,run)=>{
    const before=await state(),depth=(await d.status()).cursor;
    await run();await wait(depth+1);await d.idle();
    const after=await state();assert.notDeepEqual(after,before);
    note(tag,{after});await c.shot(key+'-'+tag);
    await history('撤销',depth);assert.deepEqual(await state(),before);
    await history('重做',depth+1);assert.deepEqual(await state(),after);
    return after;
  };
  const insert=async(label='艺术字预设')=>{
    if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
    await d.tool(label);await d.observe(panel+' .word-art-swatch');
  };
  const input=async(label,text)=>{
    await d.node(control(label),'(n.focus(),n.select())');await c.call('Input.insertText',{text});
    assert.equal(await d.node(control(label),'n.value'),text);
  };
  const swatch=(effect,color)=>panel+' [data-art-effect="'+effect+'"][data-art-color="'+color+'"]';
  const pick=async(effect,color)=>{
    const button=swatch(effect,color);
    await d.click(button);
    assert.equal(await d.node(button,'n.ariaPressed'),'true');
    assert.equal(await d.node(control('文字颜色'),'n.value'),color);
    assert.equal(await d.node(control('文字效果'),'n.value'),effect);
  };
  const preview=async(selector,text,color,effect,tag)=>{
    await d.observe(selector+' svg textPath');
    const info=await d.node(selector+' svg','(()=>{const text=n.querySelector("text"),p=n.querySelector("path");return {'+
      'text:text.textContent,fill:text.getAttribute("fill"),stroke:text.getAttribute("stroke"),path:p.getAttribute("d"),'+
      'reflection:!!n.querySelector("use[mask][aria-hidden=true]"),shadow:getComputedStyle(text).filter,'+
      'linked:text.querySelector("textPath").getAttribute("href")==="#"+p.id}})()');
    note('paint-'+tag,{info});
    assert.equal(info.text,text);assert.ok(info.linked);
    assert.equal(info.fill.toLowerCase(),effect==='outline'?'none':color);
    if(effect==='outline')assert.equal(info.stroke.toLowerCase(),color);
    assert.equal(info.reflection,effect==='reflection');
    assert.equal(info.shadow.includes('drop-shadow'),effect==='outlineShadow');
    return info;
  };
  const checkReflection=async(id,tag)=>{
    const selector=art(id);
    await d.node(selector,'n.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
    const box=await d.node(selector,'(()=>{const r=n.getBoundingClientRect(),glyph=n.querySelector("svg text").getBoundingClientRect();'+
      'return {left:Math.ceil(glyph.left),right:Math.floor(glyph.right),top:Math.ceil(glyph.top),line:Math.ceil(glyph.bottom),'+
      'bottom:Math.floor(r.bottom)-2}})()');
    const frame=await c.call('Page.captureScreenshot',{format:'png'});
    const image=await loadImage(Buffer.from(frame.data,'base64'));
    const ctx=createCanvas(image.width,image.height).getContext('2d');
    ctx.drawImage(image,0,0);
    const teal=(from,to)=>{
      const {data}=ctx.getImageData(box.left,from,box.right-box.left,to-from);
      let count=0;
      for(let i=0;i<data.length;i+=4)if(data[i+1]-data[i]>=8 && data[i+2]-data[i]>=7)count++;
      return count;
    };
    assert.ok(box.bottom>box.line);
    const main=teal(box.top,box.line),mirror=teal(box.line+1,box.bottom);
    note('pixels-'+tag,{box,main,mirror});await c.shot('art-reflection-pixels-'+tag);
    assert.ok(main>100 && mirror>15 && mirror<main);
  };
  const submit=async()=>{
    await d.click(panel+' button[type=submit]');
    await c.until(()=>d.node(panel,'!n'),'close art form on submit');
  };
  const edit=async(id,prior)=>{
    await d.observe(art(id));await d.node(art(id),'n.scrollIntoView({behavior:"instant",block:"center"})');
    await d.click(art(id));await d.observe(art(id)+'[data-selected]');
    const format='.document-ribbon:not([hidden]) [role=tab][aria-label="艺术字格式"]';
    await d.observe(format);
    if(!await d.node(format,'n.ariaSelected==="true"'))await d.click(format);
    await d.tool('编辑艺术字');await d.observe(control('艺术字正文'));
    assert.equal(await d.node(control('艺术字正文'),'n.value'),prior);
  };
  const confirm=async(model,text,preset,color,effect,tag)=>{
    const {box}=model;
    assert.equal(box.wordArtPreset,preset);assert.equal(box.simple,true);
    const [paragraph]=box.paragraphs;
    assert.equal(paragraph.text,text);
    const [run]=paragraph.runs;
    assert.equal(run.text,text);
    assert.equal(run.color.toLowerCase(),color);
    assert.equal(run.glyphFill==='none',effect==='outline');
    if(effect==='outline')assert.equal(run.glyphOutline.color.toLowerCase(),color);
    assert.equal(!!run.glyphReflection,effect==='reflection');
    assert.equal(!!run.glyphShadow,effect==='outlineShadow');
    if(effect==='outlineShadow')assert.equal(run.glyphOutline.width,.75);
    const info=await preview(art(model.id),text,color,effect,tag);
    if(effect==='reflection')await checkReflection(model.id,tag);
    return info;
  };
  const reopen=async()=>{
    const prior=await state();await t.pages('before-save');
    await t.reopen();
    const cold=await state();assert.deepEqual(cold,prior);
    await t.pages('after-reopen');
    note('reopened',{cold});await c.shot(key+'-reopened');
    const mode='button.document-mode[aria-label="编辑"]';
    if(await d.node(mode,'!!n'))await d.click(mode);
    await d.idle();
    return cold;
  };
  return {d,t,note,state,change,insert,pick,input,preview,submit,edit,confirm,reopen,bounds};
}

export async function artGallery(c){
  const {d,note,state,change,insert,pick,input,preview,submit,edit,confirm,reopen}=await open(c,'art-gallery',book[0]);
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const native=key==='nativeInsertArt';
  const route=async()=>{
    if(native)await runNativeMenu(c,key,invoke=>invoke('图片','艺术字'));
    else await insert();
    await d.observe(panel+' .word-art-swatch');
  };
  const before=await state(),depth=(await d.status()).cursor;
  await route();
  const grid=await d.node(panel+' .word-art-presets','[...n.children].map(b=>[b.title,b.offsetLeft,b.offsetTop])');
  note('preset-grid',{grid});
  assert.equal(grid.length,20);assert.equal(new Set(grid.map(v=>v[2])).size,2);assert.equal(new Set(grid.map(v=>v[1])).size,10);
  await c.shot('art-gallery-all');
  const results=()=>d.node(panel+' .word-art-presets','[...n.querySelectorAll("button:not([hidden])")].map(n=>n.title)');
  await input('搜索艺术字','倒影');assert.equal((await results()).length,5);
  assert.equal(await d.node(control('搜索艺术字'),'document.activeElement===n'),true);
  await c.shot('art-gallery-filtered');
  await input('搜索艺术字','Missing-147');assert.deepEqual(await results(),[]);
  assert.equal(await d.node(panel+' .word-art-empty','n.hidden'),false);await c.shot('art-gallery-empty');
  await d.press('Escape','Escape',27);
  await c.until(()=>d.node(panel,'!n'),'cancel empty search');
  assert.deepEqual(await state(),before);assert.equal((await d.status()).cursor,depth);
  const cases=[
    ['plain','#155982','textArchUp','北湾'],
    ['outline','#b43342','textArchDown','水位'],
    ['reflection','#187168','textWave1','交接'],
  ];
  const wanted=[];
  for(const [effect,color,preset,text] of native?cases.slice(0,1):cases){
    const previous=await state();
    const inserted=await change('insert-'+effect,async()=>{
      await route();await pick(effect,color);await input('艺术字正文',text);
      await d.change(control('形态'),preset);
      await preview(panel+' .word-art-preview',text,color,effect,effect+'-preview');
      await c.shot('art-gallery-preview-'+effect);await submit();
    });
    const added=inserted.filter(item=>!previous.some(prev=>prev.id===item.id));assert.equal(added.length,1);
    const [obj]=added;
    const old=await confirm(obj,text,preset,color,effect,'insert-'+effect);
    const update=text+'记录';
    const changed=await change('edit-'+effect,async()=>{
      await edit(obj.id,text);await input('艺术字正文',update);await submit();
    });
    const edited=changed.find(item=>item.id===obj.id);
    const now=await confirm(edited,update,preset,color,effect,'edit-'+effect);
    assert.equal(now.path,old.path);assert.equal(edited.box.paragraphs[0].nativeId,obj.box.paragraphs[0].nativeId);
    wanted.push([obj.id,update,preset,color,effect]);
  }
  const cold=await reopen();
  for(const [id,text,preset,color,effect] of wanted)await confirm(cold.find(x=>x.id===id),text,preset,color,effect,'reopened-'+effect);
  if(native)c.passed('UI-N198');else c.passed('UI-I100','UI-I101');
}

export async function artPlacement(c){
  const {d,note,change,insert,pick,input,preview,submit,edit,confirm,reopen,bounds}=await open(c,'art-place',station[0]);
  const color='#74479d',effect='outlineShadow',initial='WEST GATE',final='NORTH GATE';
  const initialCursor=(await d.status()).cursor;
  await insert();
  assert.equal(await d.node(panel+' .word-art-presets','n.childElementCount'),20);
  await pick(effect,color);await input('艺术字正文',initial);
  await d.change(control('形态'),'textArchDown');
  const selection=await preview(panel+' .word-art-preview',initial,color,effect,'arrow');
  await c.shot('art-place-arrow');
  await d.press('Escape','Escape',27);
  await c.until(()=>d.node(panel,'!n'),'exit preset without creating an object');
  assert.equal((await d.status()).cursor,initialCursor);
  const firstState=await change('place',async()=>{
    await insert('放置艺术字');
    await pick(effect,color);await input('艺术字正文',initial);
    await d.change(control('形态'),'textArchDown');
    assert.deepEqual(await preview(panel+' .word-art-preview',initial,color,effect,'before'),selection);
    await c.shot('art-place-dialog');await submit();
    await d.observe('.document-body[data-word-place-text-box="word.insertWordArt"]');
    await d.node(first,'n.scrollIntoView({block:"start",behavior:"instant"})');
    const page=await bounds(first),x=Math.round(page.left+124),y=Math.round(page.top+267);
    const send=(type,x,y)=>c.call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    await send('mousePressed',x,y);await send('mouseMoved',x+312,y+108);
    await d.observe('.word-text-box-placement');await c.shot('art-place-bounds');
    await send('mouseReleased',x+312,y+108);
  });
  assert.equal(firstState.length,1);
  const [original]=firstState,id=original.id;
  assert.deepEqual([original.placement,original.width,original.height],['floating',234,81]);
  const parent=await confirm(original,initial,'textArchDown',color,effect,'before');
  const paint='#18416d';
  const updated=await change('replace',async()=>{
    await edit(id,initial);await input('艺术字正文',final);await d.change(control('形态'),'textWave1');
    await d.change(control('文字颜色'),paint);
    await preview(panel+' .word-art-preview',final,paint,effect,'changed');
    await c.shot('art-place-revise');await submit();
  });
  const after=await confirm(updated[0],final,'textWave1',paint,effect,'after');
  assert.notEqual(parent.path,after.path);
  const finalState=await change('move',async()=>{
    await d.node(art(id),'n.scrollIntoView({behavior:"instant",block:"center"})');
    const rect=await bounds(art(id)),x=Math.round(rect.left+rect.width*.25),y=Math.round(rect.top+3);
    const point=(type,x,y)=>c.call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    await point('mousePressed',x,y);await point('mouseMoved',x+38,y-22);
    await d.observe('.word-floating-drag-ghost');await c.shot('art-place-moving');
    await point('mouseReleased',x+38,y-22);
  });
  const [placed]=finalState;
  assert.deepEqual(placed.box,updated[0].box);assert.equal(placed.id,id);
  const motion=[placed.horizontalOffset-original.horizontalOffset,placed.verticalOffset-original.verticalOffset];
  note('movement',{motion});
  assert.ok(Math.abs(motion[0]-28.5)<.15);assert.ok(Math.abs(motion[1]+16.5)<.15);
  await edit(id,final);await c.shot('art-place-reenter');await d.press('Escape','Escape',27);
  const cold=await reopen();
  await confirm(cold[0],final,'textWave1',paint,effect,'reopened');
  c.passed('UI-T136','UI-T398');
}

export async function artTransform(c) {
  const {d,t,note,state,bounds,change,insert,input,submit,preview,confirm,reopen}=await open(c,'art-transform',book[0]);
  const home='.document-ribbon:not([hidden]) [data-office-tab=home]';
  const item=label=>'.menu [role^=menuitem][aria-label="'+label+'"]';
  const rotation=item('三维旋转'),transform=item('转换');
  const status=async()=>{
    const {revision,cursor,dirty}=await d.status();
    return {revision,cursor,dirty};
  };
  const content=async()=>(await d.word()).blocks.map(b=>[b.id,b.text,b.styleId]);
  const original=await content(),start=await status(),before=await state();
  const title=first+' p[data-paragraph="'+original[0][0]+'"]';
  const close=async selector=>{
    await d.press('Escape','Escape',27);await c.until(()=>d.node(selector,'!n'),'dismiss '+selector);await d.idle();
  };
  const effects=async (selected,stage)=>{
    if(!await d.node(home,'n.ariaSelected==="true"'))await d.click(home);
    await d.tool('文字效果');await d.observe(rotation+':disabled');
    const read=selector=>d.node(selector,'({disabled:n.disabled,reason:n.getAttribute("aria-description")})');
    const menu={rotation:await read(rotation),transform:await read(transform)};
    note(selected?'art-actions':'title-actions',menu);
    assert.ok(menu.rotation.disabled);assert.match(menu.rotation.reason,/三维旋转/u);
    assert.equal(menu.transform.disabled,!selected);
    if(!selected)assert.match(menu.transform.reason,/艺术字/u);
    await c.shot(selected?'art-transform-actions-'+stage:'art-transform-title');
    for(const selector of selected?[rotation]:[rotation,transform]){
      await d.click(selector);
      assert.ok(await d.node(selector,'n?.disabled'));assert.ok(await d.node(panel,'!n'));
    }
  };
  assert.equal(await d.select(title,title,2,5,true),'观测站');await d.idle();
  await effects(false);await close(rotation);
  assert.deepEqual(await status(),start);assert.deepEqual(await content(),original);assert.deepEqual(await state(),before);
  const name='北湾观测',color='#155982';
  const after=await change('insert',async()=>{
    await insert();await input('艺术字正文',name);await submit();
  });
  const added=after.filter(a=>!before.some(b=>b.id===a.id));
  assert.equal(added.length,1);
  const [shape]=added,{id}=shape;
  const old=await confirm(shape,name,'textArchUp',color,'plain','inserted');
  const focus=async()=>{
    await d.observe(art(id));await d.node(art(id),'n.scrollIntoView({behavior:"instant",block:"center"})');await d.idle();
    if(!await d.node(art(id),'n.hasAttribute("data-selected")'))await d.click(art(id));
    await d.observe(art(id)+'[data-selected]');await d.observe('.document-ribbon [role=tab][aria-label="艺术字格式"]');
  };
  const geometry=async()=>{
    const a=await bounds(art(id)),b=await bounds(first);
    return {left:a.left-b.left,top:a.top-b.top,width:a.width,height:a.height};
  };
  const draft=async stage=>{
    await effects(true,stage);await d.click(transform);await d.observe(control('形态'));
    assert.equal(await d.node(control('形态'),'n.value'),'textArchUp');
    assert.equal(await d.node(control('艺术字正文'),'n.value'),name);
    const sample=label=>preview(panel+' .word-art-preview',name,color,'plain',label);
    const arch=await sample('arch');assert.match(arch.path,/ Q /u);
    await d.change(control('形态'),'textWave1');
    const wave=await sample('wave');assert.match(wave.path,/ C /u);assert.notEqual(wave.path,arch.path);
    await c.shot('art-transform-wave-preview-'+stage);
  };
  await focus();
  const inserted=await content(),depth=await status(),rect=await geometry();
  await draft('cancel');
  assert.deepEqual(await state(),after);assert.deepEqual(await status(),depth);
  await close(panel);
  assert.deepEqual(await content(),inserted);assert.deepEqual(await state(),after);assert.deepEqual(await status(),depth);
  const same=await geometry();assert.deepEqual(same,rect);
  const cancelled=await confirm(shape,name,'textArchUp',color,'plain','cancelled');
  assert.equal(cancelled.path,old.path);
  note('cancel',{rect,same,depth});await c.shot('art-transform-cancel');
  const updated=await change('apply',async()=>{await focus();await draft('apply');await submit()});
  const changed=updated.find(a=>a.id===id);
  const actual=await confirm(changed,name,'textWave1',color,'plain','applied');
  assert.notEqual(actual.path,old.path);assert.equal(changed.rotation,shape.rotation);
  assert.deepEqual(await content(),inserted);assert.deepEqual(await geometry(),rect);
  const cold=await reopen();
  await confirm(cold.find(a=>a.id===id),name,'textWave1',color,'plain','cold');
  assert.deepEqual(await content(),inserted);
  c.passed('UI-H021','UI-H022');
}
