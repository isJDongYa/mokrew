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
import {readFileSync} from 'node:fs';
import {unzipSync} from 'fflate';
import {join} from 'node:path';
import {setTimeout as wait} from 'node:timers/promises';
import {commitSlideText} from './check-pptx-text-input.mjs';

const ribbon='.document-ribbon:not([hidden])';
const tab=label=>ribbon+' [role=tab][aria-label="'+label+'"]';
const tool=label=>ribbon+' button[aria-label="'+label+'"]:not(:disabled)';
const form='.form-popover form';
const show='.office-slideshow[open]';
const stage=show+' .office-slideshow-stage';

async function rehearse(b){
  const {click,initial,measure,now,run,until,evaluate,ui,frames,present,ast,status,save,enter,type,select,verifyDisk,reopen,keypress}=b;
  const at=n=>until(()=>evaluate(ui(stage)+'?.dataset.slideId==='+JSON.stringify(initial.slides[n-1].id)),'show slide '+n,6000);
  await click(tab('放映'));
  await measure('launchShow',async()=>{await click(tool('从头放映'));await at(1);await frames()});
  await measure('returnFromShow',async()=>{
    await click(show+' button[aria-label="关闭"]');await until(async()=>!await present(show),'leave presentation');await frames();
  });
  await measure('rehearse',async()=>{await click(tool('排练计时'));await at(1);await frames()});
  await measure('playback',()=>wait(350),{exclude:true});
  await measure('nextSlide',async step=>{
    for(let i=0;i<15;i++){
      await click(show+' button[aria-label="下一页"]');
      await frames();
      if(await evaluate(ui(stage)+'?.dataset.slideId==='+JSON.stringify(initial.slides[1].id))){step.actions=i+1;return}
    }
    throw new Error('could not advance to second slide');
  });
  await measure('playback',()=>wait(440),{exclude:true});
  await measure('keepTimings',async step=>{
    await click(show+' button[aria-label="应用排练计时"]');step.clicked=now();
    await until(async()=>!await present(show),'return to editing');step.returned=now();
    await until(async()=> (await status()).dirty,'timing command accepted');await frames();
  });
  const timings=d=>d.slides.slice(0,2).map(s=>s.transition?.advanceAfterMs);
  const actual=run.rehearsed=timings(await ast());
  actual.forEach((time,i)=>assert.ok(time>0&&time!==timings(initial)[i]));
  run.heapAfterShow=await b.call('Runtime.getHeapUsage');
  run.liveShowElements=await evaluate('document.querySelectorAll(".office-slideshow[open] audio,.office-slideshow[open] video").length');
  assert.equal(run.liveShowElements,0);
  await save('button');
  if(!await present(b.canvas(1)))await b.go(1);
  await enter('f2');await select(0);await type('x');await keypress('Escape',27);
  for(const deck of [await verifyDisk(),await reopen()])assert.deepEqual(timings(deck),actual);
  run.checks.push('two timings, return to typing, no open show media');
}

async function nativeGrid(b){
  const {initial,measure,run,now,canvas,shape,editor,evaluate,ui,select,readInput,inputText,call,
    ast,click,shown,until,frames,go,save,verifyDisk,reopen,edit,readOnly,keypress}=b;
  const table=deck=>deck.slides[0].elements.find(s=>s.id==='5').rows[0].cells[0].text;
  const chart=deck=>deck.slides[1].elements.find(s=>s.id==='5').series[0].values[0];
  const cell=canvas(1)+' [data-slide-cell="5:cell:0:0"]';
  const plot=canvas(2)+' [data-slide-text-object="slide:5"] canvas.office-chart';
  const raster=async()=>b.sha(await evaluate(ui(plot)+'.toDataURL()'));
  const focus=async()=>{
    await shown(cell);
    await evaluate(ui(cell)+'.focus()');
    await keypress('F2',113);
    await shown(cell+editor);
    assert.ok(await evaluate('document.activeElement==='+ui(cell+editor)));
    await frames();
  };
  await measure('focusCell',focus);
  const expected=table(initial)+'临';
  await measure('updateCell',async step=>{
    await select(table(initial).length);
    await inputText('临');assert.equal(await readInput(),expected);step.typed=now();
    await commitSlideText({call});step.commit=now();
    await until(async()=>table(await ast())===expected,'cell changed',5000);await frames();
  });
  await go(2);await shown(plot);
  run.beforeRaster=await raster();
  const field=form+' input[aria-label="系列 1 · 数值 · 1"]';
  await measure('chartGrid',async step=>{
    await evaluate(ui(shape(2,'5'))+'.click()');await click(tab('图表工具'));step.chartTools=now();
    await click(tool('编辑图表数据'));await shown(field);await click(field);await frames();
    assert.ok(await evaluate('document.activeElement==='+ui(field)));
  });
  await measure('chartUpdate',async step=>{
    await evaluate(ui(field)+'.select()');await inputText('71');
    await click(form+' button[type=submit]');step.click=now();
    await until(async()=>chart(await ast())===71,'chart accepted',5000);step.commit=now();
    await until(async()=>await b.present(plot)&&await raster()!==run.beforeRaster,'chart replotted',5000);
    await frames();run.afterRaster=await raster();
  });
  if(process.env.MOKREW_UI_TABLE_HISTORY==='1'){
    const history=run.tableHistory=[];
    let revision=(await b.status()).revision;
    for(const [action,text,number] of [
      ['撤销',expected,chart(initial)],['撤销',table(initial),chart(initial)],
      ['重做',expected,chart(initial)],['重做',expected,71],
    ]){
      await shown(b.quick(action));await click(b.quick(action));
      const updated=await until(async()=>{
        const state=await b.status();
        return state.revision>revision&&state;
      },action+' expected a new presentation revision');
      assert.equal(updated.revision,revision+1);
      revision=updated.revision;
      const snapshot=await ast();
      assert.equal(table(snapshot),text);
      assert.equal(chart(snapshot),number);
      await frames();
      history.push({action,revision,cell:text,firstValue:number});
    }
    if(!await b.present(plot))await go(2);
    await until(async()=>await b.present(plot)&&await raster()===run.afterRaster,'replotted chart after redo');
  }
  await save('button');
  for(const deck of [await verifyDisk(),await reopen()]){
    assert.equal(table(deck),expected);assert.equal(chart(deck),71);
    assert.deepEqual(deck.slides[2].elements.find(s=>s.type==='chart').series,initial.slides[2].elements.find(s=>s.type==='chart').series);
  }
  await click(edit);await shown(readOnly);await measure('focusAgain',focus);
  await select(0);await inputText('z');assert.equal(await readInput(),'z'+expected);await keypress('Escape',27);
  run.checks.push('table and chart retained, different chart unchanged, cold cell accepts input');
}

async function design(b){
  const {scenario,initial,go,measure,click,shown,evaluate,ui,frames,run,context:{valueOf},quick,enter,select,
    type,commit,now,ast,status,frameReady,until,save,verifyDisk,reopen,fieldText}=b;
  const layout=scenario==='layout',n=layout?1:3;
  const slide=d=>d.slides[n-1];
  const value=d=>layout?slide(d).layout.partPath:slide(d).background.fill.preset;
  const title=d=>slide(d).elements.find(s=>s.id==='2');
  const target=layout?initial.layouts.find(l=>l.name==='Title and Content'&&l.master.partPath===slide(initial).master.partPath).partPath:'ltDnDiag';
  assert.notEqual(value(initial),target);
  let expected;
  if(layout){
    await enter('f2');await select(0);await type('u');await commit('local edit','u'+fieldText(title(initial)));
    expected=title(await ast()).textBody.paragraphs;
    await click(tab('开始'));
  }else{await go(n);await click(tab('设计'))}
  const panel=!layout&&process.env.MOKREW_UI_DESIGN_PANEL==='1';
  const dialog='.office-slide-background-picker';
  const option=layout?'.office-slide-layout-picker [data-layout-part='+JSON.stringify(target)+']':(panel?dialog:form)+' button[type=submit]';
  const panelField=label=>dialog+' [aria-label="'+label+'"]';
  const css=()=>evaluate(ui(b.canvas(n))+'.style.background');
  const readPattern=async()=>{
    const raw=await evaluate(ui(b.canvas(n))+'.style.backgroundImage');
    assert.ok(raw.startsWith('url("data:image/svg+xml,'),'pattern uses the SVG background renderer');
    const url=raw.slice(5,-2);
    const xml=decodeURIComponent(url.slice(url.indexOf(',')+1));
    for(const color of ['#7a1943','#e0f3ea'])assert.ok(xml.toLowerCase().includes(color),'pattern includes '+color);
    const pixels=await evaluate(`(async()=>{
      const image=new Image();image.src=${JSON.stringify(url)};await image.decode();
      const canvas=document.createElement('canvas');canvas.width=1280;canvas.height=720;
      const ctx=canvas.getContext('2d');ctx.drawImage(image,0,0,canvas.width,canvas.height);
      const data=ctx.getImageData(0,0,canvas.width,canvas.height).data;
      const bytes=new Uint8Array(await crypto.subtle.digest('SHA-256',data));
      return Array.from(bytes,b=>b.toString(16).padStart(2,'0')).join('');
    })()`);
    const stable=xml.replace(/slide-pattern-\d+/gu,'slide-pattern');
    const compared=stable.replace(/#[\da-f]{6}\b/giu,color=>color.toUpperCase());
    (run.patterns??=[]).push({xml:stable,pixels,raw:b.sha(Buffer.from(stable)),normalized:b.sha(Buffer.from(compared))});
    return pixels+':'+b.sha(Buffer.from(compared));
  };
  const previous=panel?await css():undefined;
  const withoutPatternCounter=source=>source.replace(/slide-pattern-\d+/gu,'slide-pattern');
  const before=await status();
  const untouched=async()=>{
    const state=await status();
    for(const key of ['revision','dirty','cursor'])assert.equal(state[key],before[key]);
    assert.equal(value(await ast()),value(initial));
    assert.equal(b.sha(readFileSync(b.path)),run.source);
  };
  if(panel)await measure('cancelPreview',async step=>{
    await click(tool('设置背景格式'));await shown(option);
    await valueOf(panelField('填充类型'),'gradient');
    await valueOf(panelField('结束颜色'),'#5533dd');
    await valueOf(panelField('渐变角度'),'37');await frames();
    const gradient=await css();
    assert.ok(gradient.includes('linear-gradient(127deg')&&gradient.includes('85, 51, 221'),'full gradient preview, including end stop');
    step.gradient=gradient;await untouched();
    await click(dialog+' button[aria-label="取消"]');await frames();
    assert.equal(await css(),previous);await untouched();
  });
  await measure('designPreview',async step=>{
    await click(tool(layout?'版式':panel?'设置背景格式':'图案填充'));step.picker=now();await shown(option);
    if(layout){
      const thumbnail=option+' .office-slide-layout-preview:not([data-slide-style-loading])';
      await evaluate(ui(option)+'.scrollIntoView({block:"nearest",behavior:"instant"})');
      await shown(thumbnail);
      step.placeholders=await evaluate('Array.from('+ui(thumbnail)+'.querySelectorAll("[data-layout-placeholder]"),p=>p.dataset.layoutPlaceholder)');
      assert.ok(step.placeholders.includes('title')&&step.placeholders.length>=2,'selected title and content layout has a populated preview');
    }else if(panel){
      await valueOf(panelField('填充类型'),'pattern');
      for(const [key,val] of [['图案',target],['背景颜色','#7a1943'],['结束颜色','#e0f3ea']])await valueOf(panelField(key),val);
      step.readyPattern=await readPattern();
    }
    await frames();
  });
  await untouched();
  if(!layout&&!panel)for(const [label,v] of Object.entries({'图案':target,'前景色':'#7a1943','背景色':'#e0f3ea'}))await valueOf(form+' [aria-label="'+label+'"]',v);
  for(const [label,button,want] of [['apply',option,target],['undo',quick('撤销'),value(initial)],['redo',quick('重做'),target]]){
    await measure(label,async step=>{
      await click(button);step.click=now();
      await until(async()=>value(await ast())===want,label+' design',5000);step.applied=now();
      await frameReady(n,(await status()).revision);
      const thumb='.office-nav [data-slide-number="'+n+'"]';
      await shown(thumb);
      await until(()=>evaluate(ui(thumb)+'.closest(".office-slide-thumbnail-entry")?.dataset.thumbnailStatus==="ready"'),'updated thumbnail ready');
      await frames();step.ready=now();
      step.thumb=await evaluate(ui(thumb)+'.querySelectorAll("svg,canvas,img").length');
    });
    if(panel){
      if(label==='undo'){
        assert.equal(withoutPatternCounter(await css()),withoutPatternCounter(previous));
        assert.deepEqual(slide(await ast()).background,slide(initial).background);
      }
      else assert.equal(await readPattern(),run.steps.find(s=>s.label==='designPreview').readyPattern);
    }
    if(layout)assert.deepEqual(title(await ast()).textBody.paragraphs,expected);
  }
  await save('button');
  for(const deck of [await verifyDisk(),await reopen(null,n)]){
    assert.equal(value(deck),target);
    if(layout)assert.deepEqual(title(deck).textBody.paragraphs,expected);
    else assert.equal(slide(deck).background.fill.foreground.color,'#7A1943');
    for(const [i,source] of initial.slides.entries())if(i!==n-1){
      assert.equal(deck.slides[i].layout.partPath,source.layout.partPath);
      assert.deepEqual(deck.slides[i].background,source.background);
    }
  }
  if(panel){
    assert.equal(await readPattern(),run.steps.find(s=>s.label==='designPreview').readyPattern);
    run.checks.push('gradient preview cancelled, pattern decoded and verified before and after apply, redo and cold reopen');
  }
  run.checks.push('native design undo, redo, target and adjacent pages after reopen');
}

// Renderer-only observations. Do not dispatch input, call decode(), change
// the dialog or issue additional previews from the diagnostic callback.
function observeImageFrames({canvas,existing,dialog}){
  const stamp=()=>performance.timeOrigin+performance.now();
  const state={};
  const release=[];
  let frameId,photo,oldSource,button;
  if(dialog){
    const root=document.querySelector(dialog);
    photo=root.querySelector('img');
    oldSource=photo.src;
    button=root.querySelector('button[aria-label="应用到所选图片"]');
    const field=root.querySelector('input[aria-label="锐化强度 (%)"]');
    const onInput=event=>{
      state.inputAt=stamp();state.trusted=event.isTrusted;
      state.amount=field.valueAsNumber;
    };
    field.addEventListener('input',onInput);
    const observer=new MutationObserver(records=>{
      for(const record of records){
        if(record.target===button){
          if(button.disabled)state.disabledAt??=stamp();
          else state.enabledAt=stamp();
        }
        if(record.target===photo&&photo.src!==oldSource)state.sourceAt=stamp();
      }
    });
    observer.observe(button,{attributes:true,attributeFilter:['disabled']});
    observer.observe(photo,{attributes:true,attributeFilter:['src']});
    release.push(()=>{field.removeEventListener('input',onInput);observer.disconnect()});
  }
  const sample=()=>{
    const at=stamp();
    if(dialog){
      if(!state.sourceAt||photo.src===oldSource)return;
    }else{
      const page=document.querySelector(canvas);
      if(!page?.dataset.documentRevision)return;
      const added=[...page.querySelectorAll('[data-slide-text-object]')].find(node=>
        !existing.includes(node.dataset.slideTextObject)&&node.querySelector('.slide-picture-frame > img'));
      if(!added)return;
      photo=added.querySelector('.slide-picture-frame > img');
      state.shape=added.dataset.slideTextObject;
      state.revision=page.dataset.documentRevision;
    }
    state.mountedFrame??=at;
    if(!photo.complete||!photo.naturalWidth||!photo.naturalHeight)return;
    state.firstFrame??=at;
    state.width=photo.naturalWidth;state.height=photo.naturalHeight;
    if(button?.disabled)return;
    if(state.readyFrame===undefined)state.readyFrame=at;
    else state.stable=at;
  };
  function tick(){
    sample();
    if(!state.stable)frameId=requestAnimationFrame(tick);
  }
  window.__pptxImageProbe={
    state,
    stop(){
      cancelAnimationFrame(frameId);
      for(const fn of release)fn();
      delete window.__pptxImageProbe;
      return state;
    },
  };
  frameId=requestAnimationFrame(tick);
  return true;
}

export async function insertLocalPicture(b){
  const {initial,context:{pickerAddress,pickerRow,pickerButton,project,waitForFolder,valueOf,mousePoint},run,measure,
    ui,click,ast,status,now,evaluate,until,frameReady,canvas,shown,frames,save,verifyDisk,reopen,call}=b;
  const target='pptx-55-replacement-poster.png';
  const items=d=>d.slides[0].elements;
  const pick=pickerRow(join(project,target));
  await click(tab('插入'));
  await measure('picturePicker',async()=>{
    await click(tool('图片'));await until(()=>evaluate('Boolean('+pickerAddress+')'),'image picker',4000);
    await evaluate('(()=>{const field='+pickerAddress+';field.value='+JSON.stringify(project)+';field.form.requestSubmit()})()');
    await waitForFolder(project);await until(()=>evaluate('Boolean('+pick+')'),'available image',3500);
  });
  const observe=b.scenario==='picture';
  let inserted,measurement;
  if(observe)await evaluate('('+observeImageFrames.toString()+')('+JSON.stringify({
    canvas:canvas(1),existing:items(initial).map(s=>'slide:'+s.id),
  })+')');
  try{
    await measure('insert',async step=>{
      measurement=step;
      await evaluate(pick+'.click();'+pickerButton('确认')+'.click()');step.confirmed=now();
      inserted=await until(async()=>items(await ast()).find(s=>s.resourceId&&!items(initial).some(o=>o.id===s.id)),'new image',5000);
      step.created=now();
      const image=canvas(1)+' [data-slide-text-object="slide:'+inserted.id+'"] .slide-picture-frame > img';
      await until(()=>evaluate(ui(image)+'?.naturalWidth>0'),'decoded picture',5000);await frames();
    });
    if(observe)await until(()=>evaluate('Boolean(window.__pptxImageProbe.state.stable)'),'two loaded picture frames',5000);
  }finally{
    if(observe){
      const paint=await evaluate('window.__pptxImageProbe.stop()');
      if(measurement)measurement.paint=paint;
    }
  }
  if(observe){
    const paint=measurement.paint;
    assert.equal(paint.shape,'slide:'+inserted.id);
    assert.equal(paint.revision,String((await status()).revision));
    assert.ok(paint.mountedFrame<=paint.firstFrame&&paint.firstFrame<paint.stable);
    paint.toFirstFrameMs=paint.firstFrame-measurement.start;
    paint.toStableMs=paint.stable-measurement.start;
  }
  return inserted;
}

// A separate diagnostic pass exercises actual toolbar history without
// adding Undo/Redo or intermediate value changes to the paired timings.
async function imageHistory(b,states){
  if(process.env.MOKREW_UI_IMAGE_HISTORY!=='1')return;
  const pictureState=deck=>deck.slides[0].elements.filter(s=>s.resourceId)
    .map(({id,resourceId,bounds,crop,effects})=>({id,resourceId,bounds,crop,effects}));
  const history=b.run.imageHistory=[];
  let revision=(await b.status()).revision;
  for(const [action,index] of states.slice(1).map((_,i)=>['撤销',states.length-2-i])
    .concat(states.slice(1).map((_,i)=>['重做',i+1]))){
    await b.shown(b.quick(action));
    await b.click(b.quick(action));
    const next=await b.until(async()=>{
      const s=await b.status();
      return s.revision>revision&&s;
    },action+' image revision');
    assert.equal(next.revision,revision+1);
    revision=next.revision;
    await b.frameReady(1,revision);
    const view=pictureState(await b.ast());
    assert.deepEqual(view,pictureState(states[index]));
    history.push({action,index,revision,pictures:view});
  }
}

async function image(b){
  const {initial,context:{valueOf,mousePoint},run,measure,ui,click,ast,status,now,evaluate,until,frameReady,shown,frames,save,verifyDisk,reopen,call}=b;
  const items=d=>d.slides[0].elements;
  const source=items(initial).filter(s=>s.resourceId);
  assert.ok(source.length>=2);
  const inserted=await insertLocalPicture(b);
  const insertedState=process.env.MOKREW_UI_IMAGE_HISTORY==='1'?await ast():undefined;
  await click(tab('图片工具'));
  const controls='.office-slide-quick-tools[aria-label="图片裁剪操作"]';
  const crop='.office-slide-crop-box';
  const corner=crop+' button[data-x="right"][data-y="bottom"]';
  await measure('cropPreview',async step=>{
    await click(tool('在画布上裁剪'));await shown(corner);step.controls=now();
    await valueOf(controls+' select[aria-label="裁剪比例和适应方式"]','1:1');await frames();
    const point=await mousePoint(corner);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
    for(let i=1;i<=8;i++){
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:point.x-i*2,y:point.y-i*2,button:'left',buttons:1});
    }
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',x:point.x-16,y:point.y-16,button:'left',clickCount:1});
    await frames();
  });
  const added=d=>items(d).find(s=>s.id===inserted.id);
  await measure('cropConfirm',async step=>{
    await click(controls+' button[aria-label="应用裁剪"]');step.clicked=now();
    await until(async()=>added(await ast())?.crop?.right>0,'clip changed',5000);
    await frameReady(1,(await status()).revision);
  });
  const cropped=await ast();
  const result=run.crop=added(cropped).crop;
  if(insertedState)await imageHistory(b,[initial,insertedState,cropped]);
  await save('button');
  for(const deck of [await verifyDisk(),await reopen()]){
    assert.deepEqual(added(deck).crop,result);
    for(const old of source){
      const kept=items(deck).find(s=>s.id===old.id);
      assert.equal(kept.resourceId,old.resourceId);
      for(const key of ['bounds','crop','effects'])assert.deepEqual(kept[key],old[key]);
    }
  }
  run.checks.push('local PNG imported and interactively cropped, original instances and effects retained');
}

async function effect(b){
  const {path,sha,initial,inputText,shape,measure,now,ui,click,shown,evaluate,until,frames,status,ast,frameReady,save,verifyDisk,reopen,run}=b;
  const pictures=d=>d.slides[0].elements.filter(s=>s.type==='image');
  const original=pictures(initial);
  const item=original.find(p=>original.some(q=>p.id!==q.id&&p.resourceId===q.resourceId));
  assert.ok(item,'need at least two pictures referencing the same native part');
  const peer=original.find(q=>item.id!==q.id&&item.resourceId===q.resourceId);
  const active=d=>pictures(d).find(p=>p.id===item.id);
  const bytes=unzipSync(readFileSync(path))[item.resourceId];
  run.shared={part:item.resourceId,original:sha(bytes),target:item.id,peer:peer.id};
  await click(shape(1,item.id));await shown(shape(1,item.id)+'.office-active-object');
  await click(tab('图片工具'));
  const dialog='dialog[open].pptx-picture-adjustment';
  const apply=dialog+' button[aria-label="应用到所选图片"]:not(:disabled)';
  const hash=async()=>sha(Buffer.from((await evaluate(ui(dialog+' img')+'.src')).split(',')[1],'base64'));
  const revision=(await status()).revision;
  await measure('effectDialog',async step=>{
    const button=' button[data-office-command][aria-label="批量处理"]:not(:disabled)';
    const placement=await evaluate(ui(ribbon+button)+'.closest("[data-office-group]")?.dataset.officeGroup');
    if(placement==='inline')await click(ribbon+button);
    else {
      if(placement==='compact')await click(ribbon+' .office-group-trigger[aria-label="批量处理"]');
      else{
        await click(ribbon+' .office-group-overflow');
        await click('[role=menuitem][aria-label="批量处理"]');
      }
      await click('.office-group-popup'+button);
    }
    await click('[role=menuitem][aria-label="锐化"]:not(:disabled)');
    await shown(dialog);step.dialog=now();await shown(apply);await frames();
    assert.equal(await evaluate(ui(dialog+' select[aria-label="处理范围"]')+'.value'),'selected');
    assert.equal(await evaluate(ui(dialog+' select[aria-label="预览图片"]')+'.length'),1);
    step.defaultImage=await hash();
  });
  const field=dialog+' input[aria-label="锐化强度 (%)"]';
  await click(field);
  assert.equal(await evaluate('(()=>{const field='+ui(field)+';field.select();return document.activeElement===field&&field.valueAsNumber})()'),80);
  const first=run.steps.find(s=>s.label==='effectDialog').defaultImage;
  const probe='window.__pptxImageProbe';
  await evaluate('('+observeImageFrames.toString()+')('+JSON.stringify({dialog})+')');
  let preview;
  try{
    await measure('effectPreview',async step=>{
      preview=step;
      await inputText('135');step.input=now();
      await until(()=>evaluate('Boolean('+probe+'.state.disabledAt)'),'preview disables Apply',2500);
      await shown(apply);step.decoded=now();await frames();
      run.shared.output=await hash();
      assert.notEqual(run.shared.output,first,'135% must replace the default 80% preview');
      assert.notEqual(run.shared.output,run.shared.original);
    });
    await until(()=>evaluate('Boolean('+probe+'.state.stable)'),'decoded preview in two frames',5000);
  }finally{
    const paint=await evaluate(probe+'.stop()');
    if(preview)preview.paint=paint;
  }
  const paint=preview.paint;
  assert.equal(paint.trusted,true);
  assert.equal(paint.amount,135);
  assert.ok(paint.inputAt<=paint.disabledAt&&paint.disabledAt<paint.sourceAt&&paint.sourceAt<=paint.enabledAt);
  assert.ok(paint.sourceAt<=paint.firstFrame&&paint.enabledAt<=paint.readyFrame&&paint.readyFrame<paint.stable);
  paint.disabledMs=paint.enabledAt-paint.disabledAt;
  paint.toFirstFrameMs=paint.firstFrame-paint.inputAt;
  paint.toStableMs=paint.stable-paint.inputAt;
  if(process.env.MOKREW_UI_IMAGE_HISTORY==='1'){
    await evaluate(ui(field)+'.select()');
    await inputText('80');
    await shown(apply);await frames();
    assert.equal(await hash(),first);
    await evaluate(ui(field)+'.select()');
    const changes=run.shared.burst=[];
    for(const digit of '135'){
      const sent=now();
      await inputText(digit);
      changes.push({digit,sent});
    }
    assert.equal(await evaluate(ui(field)+'.valueAsNumber'),135);
    await shown(apply);await frames();
    assert.equal(await hash(),run.shared.output);
  }
  assert.equal((await status()).revision,revision,'preview must not mutate the AST');
  await measure('effectConfirm',async step=>{
    await click(apply);step.confirmed=now();
    await until(async()=>active(await ast())?.resourceId!==item.resourceId,'independent image part');
    step.applied=now();await frameReady(1,(await status()).revision);
  });
  if(process.env.MOKREW_UI_IMAGE_HISTORY==='1')await imageHistory(b,[initial,await ast()]);
  await save('button');
  const pkg=unzipSync(readFileSync(path));
  for(const deck of [await verifyDisk(),await reopen()]){
    const part=active(deck).resourceId;
    assert.notEqual(part,item.resourceId);
    assert.equal(sha(pkg[part]),run.shared.output);
    assert.equal(sha(pkg[peer.resourceId]),run.shared.original);
    for(const old of original.filter(p=>p.id!==item.id)){
      const kept=pictures(deck).find(p=>p.id===old.id);
      for(const key of ['resourceId','bounds','crop','effects'])assert.deepEqual(kept[key],old[key]);
    }
  }
  // Recompute both amounts after the last timed step using the untouched
  // source. A stale default that was both previewed and saved must fail.
  const {pathToFileURL}=await import('node:url');
  const {createPptxDocumentSession}=await import(pathToFileURL(join(b.context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  assert.equal(sha(b.input),run.source);
  const reference=createPptxDocumentSession(path,b.input);
  try{
    const expected=run.shared.reference={};
    for(const amount of [80,135]){
      const result=reference.preview({view:'presentation-export-pictures',
        slideId:initial.slides[0].id,shapeIds:[item.id],format:'image/png',adjustment:{mode:'sharpen',amount}});
      expected[amount]=sha(Buffer.from(result.base64,'base64'));
    }
    assert.equal(first,expected[80]);
    assert.equal(run.shared.output,expected[135]);
    assert.notEqual(expected[80],expected[135]);
  }finally{reference.close()}
  run.checks.push('sharpened preview bytes match cold file, shared siblings retain image bytes and properties');
}

export async function content(b){
  if(b.scenario==='effect')return effect(b);
  if(b.scenario==='drag')return (await import('./pptx-ui-bench-drag.mjs')).dragObjects(b);
  if(b.scenario==='picture')return image(b);
  if(b.scenario==='layout'||b.scenario==='background')return design(b);
  if(b.scenario==='rehearse')return rehearse(b);
  if(b.scenario==='table')return nativeGrid(b);
  throw new Error('Unknown content scenario '+b.scenario);
}
