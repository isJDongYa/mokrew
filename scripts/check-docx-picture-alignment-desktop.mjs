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
import {localDocxDriver, localCropFixtures, paperFloatingFixtures, paperPictureFixtures} from './check-docx-visual-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export const pictureCropAlignmentFixtures = localCropFixtures;
export const pictureStyleAlignmentFixtures = paperPictureFixtures;
export const pictureWrapAlignmentFixtures = paperFloatingFixtures;

const paper = '.document-body .office-page';
const frame = id => paper+' [data-word-picture="'+id+'"]';
const get = (w, id='1') => w.blocks.find(b=>b.type==='image' && b.drawingId===id);
const ribbon = '.document-ribbon:not([hidden]) ';
const button = label => 'button[aria-label='+JSON.stringify(label)+']';
const buttonFor = label => ribbon+button(label);
const crop = frame('1')+' .word-picture-crop-box';
const dimensions = '.word-crop-dimensions ';
const cm = points => Number((points*2.54/72).toFixed(2));

export function pictures(context) {
  const {evaluate,mouseClick,mousePoint,until,call}=context;
  const driver=localDocxDriver(context);
  const {observe,press}=driver;
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async selector=>{
    await observe(selector);
    await idle();
    await mouseClick(selector);
    await idle();
  };
  const tool=async name=>{
    await clickWordRibbon(context,button(name)+':enabled');
    await idle();
  };
  const node=(selector,expr)=>evaluate('(()=>{const n=document.querySelector('+JSON.stringify(selector)+');return '+expr+'})()');
  const selected=async (id='1')=>{
    const selector=frame(id);
    await observe(selector);
    await node(selector,'n.scrollIntoView({block:"center",inline:"center"})');
    await idle();
    if(!await node(selector,'n.hasAttribute("data-selected")'))await click(selector);
    await observe(selector+'[data-selected]');
    if(!await node(ribbon+'[data-office-tab=picture]','n?.ariaSelected==="true"'))await click(ribbon+'[data-office-tab=picture]');
    await observe(ribbon+'[data-office-tab=picture][aria-selected=true]');
  };
  const drag=async(selector,dx,dy,cancel=false)=>{
    const at=await mousePoint(selector);
    const end={x:at.x+dx,y:at.y+dy};
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
    await idle();
    if(cancel)await press('Escape','Escape',27);
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
    await idle();
  };
  const change=async(selector,value)=>{
    await observe(selector+':enabled');
    await node(selector,'(n.value='+JSON.stringify(String(value))+', n.dispatchEvent(new Event("change",{bubbles:true})))');
    await idle();
  };
  return {...driver,click,tool,selected,drag,node,change,idle};
}

export async function pictureCropAlignment(context) {
  const {resize,toggleMax,shot,saveDocument,reopenSavedOffice,passed,until}=context;
  const {scenario,status,word,observe,click,tool,selected,drag,node,change,press,roundtrip,record,clickGlyph}=pictures(context);
  const read=()=>node(dimensions.trim(),'Array.from(n.querySelectorAll("input"),el=>el.valueAsNumber)');
  const field=label=>dimensions+'input[aria-label="'+label+'"]';
  const handle=side=>crop+' [data-word-crop-handle="'+side+'"]';
  await resize(1760,980);
  for(const [i,name] of pictureCropAlignmentFixtures.entries()) {
    if(i)await toggleMax(false);
    await scenario(name);
    const source=await word(), picture=get(source);
    const initial=(await status()).cursor;
    await selected();
    assert.equal(await node(frame('1'),'n.querySelectorAll(".word-picture-resize").length'),8);
    assert.deepEqual(await node(frame('1'),'Array.from(n.querySelectorAll(".word-picture-layout-handle")).filter(b=>b.getClientRects().length).map(b=>b.ariaLabel)'),
      ['布局选项','裁剪图片','图片预览','向右旋转 90°','图片转文字']);
    await shot('picture-362-selected-'+i);
    await click(frame('1')+' '+button('裁剪图片'));
    await observe(crop);
    assert.equal(await node(crop,'n.querySelectorAll("[data-word-crop-handle]").length'),8);
    const before=await read();
    assert.deepEqual(before.slice(0,2),[cm(picture.width),cm(picture.height)]);
    if(!i) {
      await observe(field('上偏移')+':disabled');
      await observe(field('左偏移')+':disabled');
    }
    const min=await node(field('裁剪宽度'),'Number(n.min)');
    assert.ok(min>0);
    await change(field('裁剪宽度'),0);
    assert.equal((await read())[0],min);
    await change(field('裁剪高度'),before[1]-.8);
    await change(field('上偏移'),.3);
    assert.equal((await read())[3],.3);
    await change(dimensions+'select','source');
    await observe(field('原图宽度')+'[readonly]');
    assert.equal((await read())[3],-.3);
    await tool('取消裁剪');
    await until(()=>node(crop,'!n'),'remove crop overlay after numeric cancel');
    assert.deepEqual(get(await word()),picture);
    assert.equal((await status()).cursor,initial);
    await selected();
    await tool('裁剪图片');
    await observe(crop);
    const height=await node(crop,'n.getBoundingClientRect().height');
    if(!i)await drag(handle('top'),0,Math.round(1.1*height/before[1]));
    else {
      await drag(handle('right'),-32,0);
      const trimmed=await read();
      await drag(crop+' .word-picture-crop-pan',-12,0);
      const panned=await read();
      assert.equal(panned[0],trimmed[0]);
      assert.ok(panned[2]>trimmed[2]);
    }
    const trimmed=await read();
    if(!i)assert.ok(Math.abs(trimmed[1]-5.25)<.04,JSON.stringify(trimmed));
    // Cancel the next gesture only, even with the toolbar field focused.
    await click(field('裁剪高度'));
    await drag(handle('bottom'),0,-16,true);
    assert.deepEqual(await read(),trimmed);
    assert.equal((await status()).cursor,initial);
    await shot('picture-365-kept-trim-'+i);
    if(i)await press('Enter','Enter',13);
    else await press('Escape','Escape',27);
    const applied=w=>!!get(w)?.crop && cm(get(w).width)===trimmed[0] && cm(get(w).height)===trimmed[1];
    await until(async()=>applied(await word()),'commit exactly the retained crop');
    assert.equal((await status()).cursor,initial+1);
    const changed=get(await word());
    await roundtrip(w=>cm(get(w).height)===before[1]&&cm(get(w).width)===before[0],applied);
    await selected();
    await tool('裁剪图片');
    await observe(crop);
    assert.deepEqual(await read(),trimmed);
    await tool('应用裁剪');
    await until(()=>node(crop,'!n'),'unchanged crop exits without history');
    assert.equal((await status()).cursor,initial+1);
    await clickGlyph(paper+' p[data-paragraph="'+source.blocks[1].id+'"]',1);
    await until(()=>node(frame('1'),'!n.hasAttribute("data-selected")&&!Array.from(n.querySelectorAll("button")).some(b=>b.getClientRects().length)'),'remove picture selection and handles');
    await saveDocument();
    await reopenSavedOffice(name,frame('1'));
    const reopened=get(await word());
    assert.deepEqual([reopened.width,reopened.height,reopened.crop,reopened.alt],[changed.width,changed.height,changed.crop,picture.alt]);
    await shot('picture-367-reopen-'+i);
    record('picture-crop-'+i,name,{before,trimmed,min,original:picture.crop,saved:reopened.crop});
  }
  passed('DOCX-T-362,364–369 crop gestures, numeric constraints, focus, cancellation and reopen');
}

// Keep direct formatting, transparency and alt text attached to a single drawing.
export async function pictureStyleAlignment(context) {
  const {resize,shot,saveDocument,reopenSavedOffice,passed,until}=context;
  const {scenario,status,word,observe,click,tool,selected,change,node,press,roundtrip,record,fill,submit,modal}=pictures(context);
  const name=pictureStyleAlignmentFixtures[0];
  const width=ribbon+'input[aria-label="图片宽度（厘米）"]';
  const height=ribbon+'input[aria-label="图片高度（厘米）"]';
  const raster=frame('1')+' .word-picture-surface > img';
  const description='北湾 <A&B> “阀门” / 参数 = 23%';
  const tab=index=>modal+' [role=tab]:nth-child('+index+')';
  await resize(1760,980);
  await scenario(name);
  const source=await word(),original=get(source);
  await selected();
  const cursor=(await status()).cursor;
  await observe(buttonFor('锁定纵横比')+'[aria-pressed=true]');
  await selected('2');
  await observe(buttonFor('锁定纵横比')+'[aria-pressed=true]');
  await tool('锁定纵横比');
  await observe(buttonFor('锁定纵横比')+'[aria-pressed=false]');
  await roundtrip(w=>!!get(w,'2').lockAspect,w=>!get(w,'2').lockAspect);
  await selected();
  await observe(buttonFor('锁定纵横比')+'[aria-pressed=true]');
  assert.equal((await status()).cursor,cursor+1);
  await change(width,5.4);
  const scaled=w=>cm(get(w).width)===5.4 && Math.abs(get(w).width/get(w).height-original.width/original.height)<.001;
  await until(async()=>scaled(await word()),'locked width rescales height');
  await roundtrip(w=>get(w).width===original.width,scaled);
  await selected();
  await tool('锁定纵横比');
  await observe(buttonFor('锁定纵横比')+'[aria-pressed=false]');
  await change(height,3.1);
  const reshaped=w=>cm(get(w).width)===5.4 && cm(get(w).height)===3.1;
  await until(async()=>reshaped(await word()),'unlocked height changes one dimension');
  await roundtrip(scaled,reshaped);
  await selected();
  await tool('替代文本');
  const alt='.form-popover form textarea';
  await observe(alt);
  await node(alt,'(n.value='+JSON.stringify(description)+',n.dispatchEvent(new Event("input",{bubbles:true})),n.form.requestSubmit())');
  const described=w=>get(w).alt===description;
  await until(async()=>described(await word()),'write accessible description');
  await roundtrip(w=>get(w).alt===original.alt,described);
  await selected();
  await tool('替代文本');
  await observe(alt);
  assert.equal(await node(alt,'n.value'),description);
  await press('Escape','Escape',27);
  await until(()=>node(alt,'!n'),'dismiss alternative text');
  const applyStyle=async()=>{
    await selected();
    await tool('图片样式');
    await observe(modal);
    assert.deepEqual(await node(modal,'Array.from(n.querySelectorAll("[role=tab]"),t=>t.textContent)'),['填充与线条','效果','图片']);
    await fill('borderWidth',2);
    await fill('borderColor','#ae3210');
    await click(tab(2));
    await fill('effect','shadow');
    await click(tab(3));
    await fill('transparency',37.5);
    await fill('brightness',15);
    await until(()=>node(raster,'n.style.opacity==="0.625"'),'preview image opacity');
  };
  const prev=(await status()).cursor;
  await applyStyle();
  await shot('picture-381-preview');
  await press('Escape','Escape',27);
  await until(()=>node(modal,'!n'),'close style preview');
  assert.equal(await node(raster,'n.style.opacity'),'');
  assert.equal((await status()).cursor,prev);
  assert.equal(get(await word()).pictureStyle,undefined);
  await applyStyle();
  await submit();
  const styled=w=>get(w).pictureStyle?.transparency===37.5 && get(w).pictureStyle.effect==='shadow' && get(w).pictureStyle.borderColor==='AE3210';
  await roundtrip(w=>!get(w).pictureStyle,styled);
  const metadata=b=>[b.width,b.height,b.crop,b.alt,b.placement,b.anchor,b.rotation,b.resourceId];
  const property=metadata(get(await word()));
  await selected();
  await tool('重设图片样式');
  const reset=w=>!get(w).pictureStyle && described(w) && reshaped(w);
  await until(async()=>reset(await word()),'reset only style');
  assert.deepEqual(metadata(get(await word())),property);
  await roundtrip(styled,reset);
  await saveDocument();
  await reopenSavedOffice(name,frame('1'));
  assert.ok(reset(await word()));
  assert.equal(await node(raster,'n.alt'),description);
  assert.equal(await node(raster,'n.style.opacity'),'');
  await shot('picture-382-reset');
  const edit='button.document-mode[aria-label="编辑"]';
  if(await node(edit,'!!n'))await click(edit);
  await applyStyle();
  await submit();
  await saveDocument();
  await reopenSavedOffice(name,frame('1'));
  const final=await word();
  assert.ok(styled(final) && described(final) && reshaped(final));
  assert.deepEqual(metadata(get(final,'2')).slice(0,-1),metadata(get(source,'2')).slice(0,-1));
  assert.equal(await node(raster,'n.style.opacity'),'0.625');
  assert.equal(await node(raster,'n.alt'),description);
  await shot('picture-383-reopen');
  record('picture-style',name,{description,property,saved:get(final).pictureStyle});
  passed('DOCX-T-370–372,381–383 dimensions, per-picture lock, style and alt text');
}

export async function pictureWrapAlignment(context) {
  const {resize,shot,saveDocument,reopenSavedOffice,passed,until}=context;
  const {scenario,word,observe,click,tool,node,roundtrip,status,record}=pictures(context);
  const name=pictureWrapAlignmentFixtures[0];
  const paragraph=w=>w.blocks.find(p=>p.runs?.some(r=>r.image?.drawingId==='1'))?.id;
  const signature=w=>{
    const b=get(w);
    return [b.placement,b.anchor?.wrap,!!b.anchor?.behindText,b.anchor?.polygon?.points?.length??0,paragraph(w)];
  };
  const select=async id=>{
    await click('[data-word-object="'+id+'"] .word-object-name');
    await observe(ribbon+'[data-office-tab=picture][aria-selected=true]');
  };
  const disabled=async()=>{for(const label of ['上移一层','下移一层'])await observe(buttonFor(label)+':disabled[aria-description]')};
  await resize(1760,980);
  await scenario(name);
  await click(ribbon+'[data-office-tab=view]');
  await tool('选择窗格');
  await select('5');
  await disabled();
  await select('3');
  const higher=w=>get(w,'3').anchor.relativeHeight>get(w,'4').anchor.relativeHeight;
  await tool('上移一层');
  await until(async()=>higher(await word()),'move above green marker');
  await roundtrip(w=>!higher(w),higher);
  await select('3');
  await observe(buttonFor('上移一层')+':disabled');
  await tool('下移一层');
  await until(async()=>!higher(await word()),'restore overlapping pictures');
  await roundtrip(higher,w=>!higher(w));
  await select('1');
  const initial=get(await word());
  const original=paragraph(await word());
  assert.ok(original);
  const angle=w=>get(w).rotation??0;
  await click(frame('1')+' '+button('向右旋转 90°'));
  await until(async()=>angle(await word())===90,'rotate from side button');
  await roundtrip(w=>angle(w)===0,w=>angle(w)===90);
  await select('1');
  await tool('旋转图片');
  const input='.form-popover form input[type=number]';
  await observe(input);
  await node(input,'(n.value="32.5",n.dispatchEvent(new Event("input",{bubbles:true})),n.form.requestSubmit())');
  await until(async()=>angle(await word())===32.5,'set custom angle');
  await roundtrip(w=>angle(w)===90,w=>angle(w)===32.5);
  await select('1');
  await tool('还原初始旋转');
  await until(async()=>angle(await word())===0,'restore initial rotation');
  await roundtrip(w=>angle(w)===32.5,w=>angle(w)===0);
  const geometry=b=>[b.width,b.height,b.anchor,b.alt,b.crop,b.pictureStyle];
  assert.deepEqual(geometry(get(await word())),geometry(initial));
  const steps=[];
  for(const [label,wrap,behind=false,points=0] of [
    ['穿越型','through',false,9],['紧密型','tight',false,9],['四周型','square'],['上下型','top-bottom'],
    ['衬于文字下方','none',true],['浮于文字上方','none'],['嵌入型',undefined],['四周型','square'],
    ['紧密型','tight',false,9],
  ]) {
    await select('1');
    const before=signature(await word()),cursor=(await status()).cursor;
    const expected=[wrap?'floating':'inline',wrap,behind,points,original];
    const matches=(w,expected)=>signature(w).every((v,i)=>v===expected[i]);
    await tool('文字环绕');
    await click('[role^=menuitem][aria-label="'+label+'"]');
    await until(async()=>matches(await word(),expected),'verify '+label+' with original anchor paragraph');
    assert.equal((await status()).cursor,cursor+1);
    await roundtrip(w=>matches(w,before),w=>matches(w,expected));
    if(!wrap){
      await select('1');
      await disabled();
      await observe(buttonFor('框选对象')+':disabled');
    }
    await shot('picture-376-wrap-'+steps.length);
    steps.push({label,observed:signature(await word())});
  }
  await saveDocument();
  await reopenSavedOffice(name,frame('1'));
  assert.deepEqual(signature(await word()),steps.at(-1).observed);
  record('picture-wrap',name,{steps});
  passed('DOCX-T-374–379 rotation, wrap modes, anchor paragraph and layers');
}
