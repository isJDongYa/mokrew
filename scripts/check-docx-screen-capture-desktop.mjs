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
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {unzipSync} from 'fflate';
import {fixtures,layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
import {startDisplay} from './check-pptx-native-displays-desktop.mjs';

export const book=[fixtures[0]];
const q=JSON.stringify,hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const dialog='dialog.office-capture-dialog[open]',surface=dialog+' canvas';
const entry=text=>'.menu[role=menu] button[aria-label='+q(text)+']';
const button=text=>dialog+' button[aria-label='+q(text)+']';
const raw=dialog+' textarea[aria-label="可校对的识别文字"]';
const photos=w=>w.blocks.filter(b=>b.type==='image');
const model=w=>({blocks:w.blocks.map(b=>b.type==='image'?[b.type,b.resourceId,b.width,b.height]:[b.type,b.text]),
  sections:w.sections.map(s=>s.pageLayout)});
const variants=[['rect','矩形区域截图'],['ellipse','椭圆区域截图'],['rounded','圆角矩形区域截图'],['free','自定义区域截图']];
const hidden='截屏时隐藏当前窗口',direct='直接截图取字';

async function scenario(c,key,run){
  assert.equal(process.platform,'darwin');
  assert.equal(process.env.MOKREW_TEST_DESKTOP_VISIBLE,'1');
  const {call,evaluate,until,desktopPid,project}=c;
  const tool=file=>fileURLToPath(new URL(file,import.meta.url));
  const helper=join(project,'capture-picker'),display=join(project,'isolated-test-display');
  execFileSync('clang',['-fobjc-arc','-framework','AppKit','-framework','CoreGraphics','-framework','QuartzCore',
    tool('./check-pptx-native-display-macos.m'),'-o',display]);
  execFileSync('swiftc',[tool('./check-pptx-capture-cancel.swift'),'-o',helper]);
  const native=action=>execFileSync(helper,[String(desktopPid),action],{encoding:'utf8',timeout:12000}).trim();
  const d=await layoutRibbonScenario(c,key,book[0],model);
  const screen=await startDisplay(display,'labels');
  let clip;
  try{
    const qa=screen.state.screens.filter(s=>s.name==='Mokrew QA display');
    assert.equal(qa.length,1);assert.equal(qa[0].id,screen.state.display);
    assert.deepEqual([qa[0].width,qa[0].height,qa[0].scale],[1600,1000,1]);
    d.note('private-display',qa[0]);
    clip=await installMemoryClipboard(c);
    const check=(fn,...args)=>evaluate('('+fn+')('+args.map(q).join(',')+')');
    const has=s=>check(s=>!!document.querySelector(s),s);
    const shot=tag=>c.shot(key+'-'+tag);
    const focus=async()=>{
      native('focus');
      await until(()=>evaluate('document.hasFocus()&&document.visibilityState==="visible"'),'focused test document');
    };
    await focus();
    await evaluate('window.captureVisibility=[];document.addEventListener("visibilitychange",()=>window.captureVisibility.push(document.visibilityState));true');
    const body=async()=>{
      await d.choose(1,2);
      const head=await d.focused();
      return {id:head.point.id,offset:head.point.offset,page:head.paper.page,
        width:await evaluate('document.querySelector(".document-body .office-page").getBoundingClientRect().width'),
        revision:(await d.status()).revision};
    };
    const intact=async(before,tag)=>{
      await until(async()=>!await has('dialog.office-capture-dialog')&&await evaluate('document.hasFocus()'),'return to workbench');
      await d.idle();
      const head=await d.focused();
      const after={id:head.point?.id,offset:head.point?.offset,page:head.paper?.page,
        width:await evaluate('document.querySelector(".document-body .office-page").getBoundingClientRect().width'),
        revision:(await d.status()).revision};
      d.note(tag+'-cancelled',{before,after});assert.deepEqual(after,before);
    };
    const menu=async(tag,hiddenState,text=false)=>{
      const open=text?'图片转文字':'截屏',visible=text?direct:'屏幕截图';
      const entries=await d.open(text?'tools':'insert',open,tag);
      const names=entries.map(e=>e[0]);
      for(const n of text?['提取文字','转为文档',direct,hidden]:[...variants.map(r=>r[1]),'截图取字','屏幕截图',hidden,'截取当前文档区域'])
        assert.ok(names.includes(n),n);
      const toggles=await check((...selectors)=>selectors.map(s=>{
        const b=document.querySelector(s);
        return [b.role??b.getAttribute('role'),b.getAttribute('aria-checked'),!b.disabled];
      }),entry(visible),entry(hidden));
      d.note(tag+'-checks',{toggles});
      assert.deepEqual(toggles,[['menuitemradio',String(!hiddenState),true],['menuitemradio',String(hiddenState),true]]);
    };
    const take=async(tag,command,shape,hide,choice='cards')=>{
      await evaluate('window.captureVisibility.length=0;true');
      await c.mouseClick(entry(command)+':enabled');
      assert.equal(native(choice),hide?'hidden':'visible');
      if(choice!=='cards'){
        await until(()=>evaluate('document.hasFocus()'),'cancel picker');
        await d.idle();
        assert.ok(!await has(dialog));d.note(tag+'-picker',{choice,hide});return;
      }
      await d.observe(surface);await d.idle();
      const frame=await check(s=>{
        const canvas=document.querySelector(s);
        const pixel=x=>Array.from(canvas.getContext('2d').getImageData(x,500,1,1).data);
        return {width:canvas.width,height:canvas.height,shape:canvas.closest('dialog').querySelector('select').value,
          left:pixel(400),right:pixel(1200),states:window.captureVisibility.slice(),focused:document.hasFocus()};
      },surface);
      d.note(tag+'-ready',frame);
      assert.deepEqual([frame.width,frame.height,frame.shape],[1600,1000,shape]);
      assert.ok(frame.left[1]>frame.left[2]+16&&frame.right[2]>frame.right[1]+28);
      assert.equal(frame.states.includes('hidden'),hide);
      if(hide)assert.equal(frame.states.at(-1),'visible');
      assert.ok(frame.focused);
      assert.ok(await has(button('插入当前文稿')+':disabled'));
      assert.ok(await has(button('识别截图文字')+':disabled'));
      const bounds=await check(s=>{const {x,y,width,height}=document.querySelector(s).getBoundingClientRect();return {x,y,width,height}},surface);
      const points=shape==='free'?[[20,3],[685,3],[685,122],[192,122],[20,56]]:[[20,3],[685,122]];
      const mouse=async(type,[x,y])=>call('Input.dispatchMouseEvent',{type,button:'left',buttons:type==='mouseReleased'?0:1,
        x:bounds.x+x*bounds.width/1600,y:bounds.y+y*bounds.height/1000,clickCount:1});
      await mouse('mousePressed',points[0]);
      for(const p of points.slice(1))await mouse('mouseMoved',p);
      await mouse('mouseReleased',points.at(-1));
      await d.idle();
      await d.observe(button('插入当前文稿')+':enabled');
      await shot(tag+'-preview');
    };
    const cancel=async(before,tag)=>{
      await d.press('Escape','Escape',27);
      await intact(before,tag);
    };
    await run({d,menu,body,intact,cancel,take,clip,shot,check,has});
  }finally{
    await screen.close();
    if(clip)await clip.dispose();
  }
}

export async function screenShapes(c){
  await scenario(c,'screenShapes',async({d,menu,body,intact,cancel,take})=>{
    const project=join(c.project,book[0]);
    let hide=false;
    const toggle=async(tag,newState)=>{
      await menu(tag,hide);
      await d.click(entry(newState?hidden:'屏幕截图'));
      hide=newState;
    };
    const at=await body();
    await menu('decline',false);
    await take('decline','矩形区域截图','rect',false,'cancel');
    await intact(at,'decline');
    for(const [shape,command] of variants){
      const wanted=shape==='ellipse'||shape==='rounded';
      if(hide!==wanted)await toggle('toggle-'+shape,wanted);
      const before=await body();
      await menu(shape+'-trial',hide);await take(shape+'-trial',command,shape,hide);await cancel(before,shape);
      const inputs=unzipSync(readFileSync(project));
      if(hide)await toggle('restore-'+shape,false);
      await menu(shape+'-apply',hide);await take(shape+'-apply',command,shape,hide);
      const {before:w,after}=await d.edit(shape,()=>d.click(button('插入当前文稿')+':enabled'));
      assert.equal(photos(after).length,photos(w).length+1);
      assert.equal(after.blocks.filter(b=>b.type==='paragraph').map(b=>b.text).join(''),w.blocks.filter(b=>b.type==='paragraph').map(b=>b.text).join(''));
      await d.cold(shape,shape!=='free');
      const files=unzipSync(readFileSync(project));
      const added=Object.keys(files).filter(p=>p.startsWith('word/media/')&&!inputs[p]);
      assert.equal(added.length,1);
      const bytes=files[added[0]],image=await loadImage(bytes);
      const {width,height}=image;
      assert.ok(Math.abs(width-665)<=3&&Math.abs(height-119)<=3,q({width,height}));
      const draw=createCanvas(width,height).getContext('2d');draw.drawImage(image,0,0);
      const pixel=(x,y)=>Array.from(draw.getImageData(x,y,1,1).data);
      const corners=[[1,1],[width-2,1],[width-2,height-2],[1,height-2]].map(p=>pixel(...p)[3]);
      const shoulders=pixel(32,3)[3];
      const center=pixel(width>>1,height-10);
      const pixels=draw.getImageData(0,0,width,height).data;
      let blue=0,white=0;
      for(let i=0;i<pixels.length;i+=4)if(pixels[i+3]>220){
        if(pixels[i+2]>pixels[i+1]+70)blue++;
        if(Math.min(pixels[i],pixels[i+1],pixels[i+2])>220)white++;
      }
      d.note(shape+'-png',{width,height,corners,shoulders,center,blue,white,sha256:hash(bytes)});
      assert.deepEqual(corners,shape==='rect'?[255,255,255,255]:shape==='free'?[255,255,255,0]:[0,0,0,0]);
      assert.equal(shoulders,shape==='ellipse'?0:255);
      assert.ok(center[1]>center[2]+60);assert.equal(blue,0);assert.ok(white>1500);
      writeFileSync(join(c.savedChecklistSamples,shape+'-crop.png'),bytes);
    }
    d.finish('T131','I058','I059','I060','I061','I063','I064');
  });
}

export async function screenWords(c){
  await scenario(c,'screenWords',async({d,menu,body,intact,cancel,take,clip,check,shot})=>{
    const p=await body();
    await menu('decline-ocr',false);
    await take('decline-ocr','截图取字','rect',false,'cancel');
    await intact(p,'decline-ocr');
    for(const [tag,command,current] of [['insert','截图取字',false],['hidden',hidden,false],['direct',direct,true]]){
      const before=await body();
      await menu(tag,current,tag!=='insert');
      await take(tag,command,'rect',command===hidden);
      const value=await c.until(()=>check(s=>document.querySelector(s)?.value,raw),'local recognition of one line');
      d.note(tag+'-recognized',{value});
      assert.match(value,/GREEN\s*CHANNEL/iu);assert.doesNotMatch(value,/BLUE/iu);
      await shot(tag+'-ocr');
      if(tag!=='direct'){
        await cancel(before,tag);continue;
      }
      const reviewed='GREEN CHANNEL 北岸 309';
      await check(s=>{const n=document.querySelector(s);n.focus();n.select()},raw);
      await d.typing(reviewed);await d.click(button('复制结果'));
      assert.deepEqual(await clip.read(),{'text/plain':reviewed});
      const {before:w,after}=await d.edit(tag,()=>d.click(button('插入可编辑文字')+':enabled'));
      const paragraphs=t=>t.blocks.filter(b=>b.type==='paragraph').map(b=>b.text);
      const expected=paragraphs(w);
      expected[1]=expected[1].slice(0,2)+reviewed+expected[1].slice(2);
      assert.deepEqual(paragraphs(after),expected);assert.deepEqual(photos(after),photos(w));
      const {w:cold}=await d.cold(tag);
      assert.deepEqual(paragraphs(cold),expected);
    }
    d.finish('I062','V030','V031');
  });
}

export async function screenDenied(c){
  assert.equal(process.env.MOKREW_TEST_LAUNCH_SERVICES,'1','Run the separate bundle with no screen recording grant');
  const helper=join(c.project,'capture-permission');
  execFileSync('swiftc',[fileURLToPath(new URL('./check-pptx-capture-cancel.swift',import.meta.url)),'-o',helper]);
  const native=action=>execFileSync(helper,[String(c.desktopPid),action],{encoding:'utf8',timeout:12000}).trim();
  const d=await layoutRibbonScenario(c,'screenDenied',book[0],model);
  native('focus');
  await c.until(()=>c.evaluate('document.hasFocus()'),'this test bundle is focused');
  const p=await d.choose(1,2);
  const prior=await d.status();
  for(const [name,group,source,command,mode] of [['ocr','insert','截屏','截图取字','visible'],['hide','tools','图片转文字',hidden,'hidden']]){
    await d.open(group,source,name);
    await c.mouseClick(entry(command)+':enabled');
    // The helper accepts only the cancel button of the permission warning.
    assert.equal(native('denied'),mode);
    await c.until(()=>c.evaluate('document.hasFocus()&&document.visibilityState==="visible"'),'return after permission denial');
    await d.idle();const head=await d.focused(),status=await d.status();
    assert.deepEqual([head.point.id,head.point.offset,head.paper.page],[p.id,2,1]);
    assert.deepEqual([status.revision,status.cursor,status.dirty],[prior.revision,prior.cursor,prior.dirty]);
    assert.deepEqual(model(await d.word()),model(d.original));
    assert.equal(await c.evaluate('Boolean(document.querySelector('+q(dialog)+'))'),false);
    d.note(name+'-permission',{mode,head,requested:false,denied:true,unchanged:true});
    await c.shot('screenDenied-'+name+'-return');
  }
  d.finish('DOCX-screen-permission');
}
