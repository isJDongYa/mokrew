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
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {strFromU8} from 'fflate';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';
import {tableDriver} from './check-pptx-table-menu-desktop.mjs';
import {selectSlideText,slideTextEditor} from './check-pptx-text-input.mjs';

const file='pptx-07-tables-and-charts.pptx';
export const extraInsertFixtures=[file];
const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const shape=id=>page+' [data-slide-shape="'+id+'"]';
const button=label=>'button[aria-label="'+label+'"]';
const item=label=>'[role=menuitem][aria-label="'+label+'"]';
const form='.form-popover form';
const key=async(call,key,code)=>{
  for(const type of ['rawKeyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code});
};

export async function checkPptxInsertGlyphDesktop(context) {
  const {call,waitForForm,ui,evaluate,mouseClick,shot,hit}=context;
  const describe=shapes=>shapes.map(e=>({id:e.id,text:e.text??'',math:Boolean(e.textBody?.paragraphs.some(p=>p.runs.some(r=>r.math)))}));
  const {move,wait,tab,tool,commit,finish,status,cancel,nextFrame,current}=await tableDriver(context,'insertGlyph',file,1,describe);
  const choice=glyph=>'.pptx-symbol-grid '+button(glyph);
  const grid=async()=>{await tool('符号');await wait(choice('β'),'open the symbol grid')};
  const start=await status(),original=await current();
  await tab('插入');await grid();
  await move(choice('≈'));
  assert.equal(await evaluate(ui('.pptx-symbol-preview')+'.value'),'≈');
  await shot('pptx-glyph-pointer-preview');
  await cancel();await nextFrame();
  assert.deepEqual(await current(),original);
  assert.equal((await status()).revision,start.revision);
  await commit('D15-empty',async()=>{await grid();await mouseClick(choice('β'))},async (before,after)=>{
    assert.equal(after.length,before.length+1);
    assert.equal(after.at(-1).text,'β');assert.equal(after.at(-1).math,false);
    return after.at(-1);
  });
  await tab('插入');
  await hit('choose the title',shape(2));
  await mouseClick(shape(2)+' .slide-text-paragraph span');
  await key(call,'F2',113);
  const editor=shape(2)+' '+slideTextEditor;
  await wait(editor,'start title range selection');
  await evaluate(selectSlideText(ui(editor),9,16));
  await nextFrame();
  await commit('D15-caret',async()=>{await grid();await mouseClick(choice('Ω'))},async(before,after)=>{
    assert.equal(after.length,before.length);
    assert.equal(after.find(e=>e.id==='2').text,'Editable Ω table');
    const caret=await evaluate('(()=>{const e='+ui(editor)+',s=getSelection();if(!e?.contains(s.focusNode)||!s.isCollapsed)return null;'+
      'const r=document.createRange();r.selectNodeContents(e);r.setEnd(s.focusNode,s.focusOffset);return r.toString()})()');
    assert.equal(caret,'Editable Ω');
    return {caret};
  });
  await tab('插入');
  await commit('D16-formula',async()=>{
    await tool('常用公式结构');await wait(item('分式与根式'),'show the built-in equation structures');
    await shot('pptx-glyph-equation-structures');
    await mouseClick(item('分式与根式'));
    await wait(form+' input','preview a fraction before insertion');
    assert.equal(await evaluate(ui(form+' input')+'.value'),'√(x)/2');
    await mouseClick(form+' button[type="submit"]');await waitForForm();
  },async(before,after)=>{
    const last=after.at(-1);assert.equal(after.length,before.length+1);
    assert.equal(last.math,true,JSON.stringify(last));
    await wait(shape(last.id)+' math mfrac msqrt','show the formula as an editable fraction with a radical');
    return last;
  });
  await finish(['U-D15','U-D16'],{preview:'≈'},(changed,before,after)=>{
    assert.deepEqual(changed,['ppt/slides/slide1.xml']);
    const xml=strFromU8(after[changed[0]]);
    assert.match(xml,/<m:f[ >]/u);assert.match(xml,/<m:rad[ >]/u);
  });
}

export async function checkPptxNoteAttachmentDesktop(context) {
  const {call,tree,ui,evaluate,mouseClick,waitForForm,shot,valueOf}=context;
  const {readOfficeFileAttachment}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/opc/ooxml/embeddedFile.js')));
  const describe=shapes=>shapes.filter(e=>e.type==='embedded-object').map(({id,name,embeddedObject:e})=>
    ({id,name,part:e.sourcePartPath,icon:e.fallback.resourceId,program:e.programId,asIcon:e.showAsIcon}));
  const {wait,tab,tool,commit,finish,status,cancel,nextFrame,current}=await tableDriver(context,'noteAttachment',file,1,describe);
  const name='测试说明',content='离线附件\n日期 2026-12-16。';
  await tab('插入');
  const revision=(await status()).revision;
  const menu=async()=>{await tool('插入对象');await wait(item('新建文本附件…'),'show supported object choices')};
  await menu();await mouseClick(item('选择文件作为附件…'));
  await wait('.path-picker[open]','show local file picker from the object menu');await cancel();await nextFrame();
  assert.equal((await status()).revision,revision);
  await commit('D21-new',async()=>{
    await menu();await mouseClick(item('新建文本附件…'));
    await wait(form+' textarea','show the local note composer');
    await valueOf(form+' input',name);await valueOf(form+' textarea',content);
    const options=await evaluate('Array.from('+ui(form+' select')+'.options,o=>o.value)');
    assert.deepEqual(options,['note','document']);
    await valueOf(form+' select','note');await shot('pptx-note-attachment-create');
    await mouseClick(form+' button[type="submit"]');await waitForForm();
  },async(before,after)=>{
    assert.deepEqual(before,[]);assert.equal(after.length,1);
    const [attachment]=after;
    assert.equal(attachment.program,'Package');assert.equal(attachment.asIcon,true);
    assert.equal(attachment.name,name+'.txt');
    await wait(shape(attachment.id)+' [data-object-preview-status=ready] img','decode the attachment icon');
    return attachment;
  });
  const [attachment]=await current(),first={};
  await finish([],{},(changed,before,after)=>{
    const embedded=readOfficeFileAttachment(after[attachment.part]);
    assert.equal(embedded.name,name+'.txt');
    assert.equal(Buffer.from(embedded.bytes).toString('utf8'),content);
    const icon=changed.find(p=>p.startsWith('ppt/media/'));
    assert.ok(icon&&after[icon]?.length);
    Object.assign(first,{changed,icon,content});
  });
  const object=shape(attachment.id);
  await mouseClick(object);
  await evaluate(ui(object)+'.focus({preventScroll:true})');
  await key(call,'Enter',13);
  const panel='.office-slide-embedded-panel';
  await wait(panel+' '+button('下载附件'),'offer the download action without launching the attached file');
  assert.match(await evaluate(ui(panel)+'.textContent'),/下载附件后/u);
  await shot('pptx-note-attachment-prompt');
  await mouseClick(panel+' '+button('关闭'));
  await commit('D22-delete',async()=>{
    await evaluate(ui(object)+'.focus({preventScroll:true})');
    await key(call,'Backspace',8);
  },async(before,after)=>{assert.deepEqual(after,[]);return before[0]});
  await finish(['U-D21','U-D22'],first,(changed,before,after)=>{
    assert.equal(after[attachment.part],undefined,'remove the unreferenced OLE binary');
    assert.equal(after[first.icon],undefined,'remove the unreferenced poster');
    assert.doesNotMatch(strFromU8(after['ppt/slides/_rels/slide1.xml.rels']),/oleObject/u);
  });
}

export const insertPageFixtures=['pptx-17-master-layout-design.pptx'];

export async function checkPptxInsertPagesDesktop(context) {
  const {ui,evaluate,call,hit,shot,mouseClick,until,valueOf,waitForForm}=context;
  const {history,deck}=pptxGuideDesktopDriver(context);
  const describe=shapes=>shapes.filter(e=>['dt','ftr','sldNum'].includes(e.placeholder?.type)).map(e=>({
    role:e.placeholder.type,index:e.placeholder.index,text:e.text,bounds:e.bounds,
    field:e.textBody?.paragraphs[0]?.runs[0]?.fieldType,
  }));
  const {tab,tool,wait,commit,finish,status,nextFrame}=await tableDriver(context,'insertPages',insertPageFixtures[0],1,describe);
  const original=await deck(),ids=d=>d.slides.map(s=>s.id),evidence={};
  const change=async run=>{
    const old=(await status()).revision;
    await run();await until(async()=>(await status()).revision!==old,'commit the slide operation');await nextFrame();
  };
  const notes='.office-notes:not([hidden]) textarea[aria-label="讲者备注"]';
  for (const [label,n] of [['thumbnails',3],['title',1],['notes',2]]) {
    const row='.office-nav [data-slide-number="'+n+'"]';
    await hit('select slide '+n,row);
    await wait('.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])','render the target page');
    await nextFrame();
    let target=row;
    if(label==='title'){
      await hit('select the title placeholder',shape(2));
      await mouseClick(shape(2)+' .slide-text-paragraph span');
      await key(call,'F2',113);target=shape(2)+' '+slideTextEditor;
      await wait(target,'enter the title text');
    }else if(label==='notes'){
      if(!await evaluate('Boolean('+ui(notes)+')'))await hit('show notes','.slide-status-tools '+button('显示讲者备注'));
      target=notes;
      await wait(target,'focus speaker notes');
    }
    await evaluate(ui(target)+'.focus({preventScroll:true})');
    assert.equal(await evaluate('document.activeElement==='+ui(target)),true,label);
    await tab('插入');
    assert.equal(await evaluate(ui(row)+'.getAttribute("aria-current")'),'page');
    await change(()=>tool('新建幻灯片'));
    const modified=await deck(),added=modified.slides[n];
    assert.equal(modified.slides.length,original.slides.length+1);
    assert.ok(!ids(original).includes(added.id));
    assert.deepEqual(ids(modified).filter(id=>id!==added.id),ids(original));
    assert.equal(added.layout.partPath,original.slides[n-1].layout.partPath);
    evidence[label]={after:original.slides[n-1].id,order:ids(modified),newSlide:added.id};
    await shot('pptx-insertPages-D01-'+label);
    for(const [name,expected] of [['撤销',original],['重做',modified],['撤销',original]]){
      await change(()=>history(name));
      assert.deepEqual(ids(await deck()),ids(expected));
    }
  }
  await hit('apply footer scope from slide one','.office-nav [data-slide-number="1"]');
  await wait(page,'first page after inserting a new slide');
  await tab('插入');
  const placeholders=original.layouts.find(l=>l.partPath===original.slides[0].layout.partPath).effectiveElements;
  const check=items=>{
    assert.equal(items.length,3);
    for(const [role,field] of [['dt','datetime1'],['sldNum','slidenum'],['ftr',undefined]]){
      const saved=items.find(e=>e.role===role),source=placeholders.find(e=>e.placeholder?.type===role);
      assert.deepEqual(saved.bounds,source.bounds);assert.equal(saved.index,source.placeholder.index);
      assert.equal(saved.field,field);
      if(role==='ftr')assert.equal(saved.text,'跨页页脚');
    }
  };
  await commit('D18-all',async()=>{
    await tool('页眉和页脚');await wait(form+' input','edit footer fields');
    for(const [label,value] of [['本页页脚文字','跨页页脚'],['本页幻灯片编号','yes'],['日期和时间','auto'],['应用范围','all']]){
      await valueOf(form+' [aria-label="'+label+'"]',value);
    }
    await mouseClick(form+' button[type=submit]');await waitForForm();
  },async(before,after)=>{
    for(const slide of (await deck()).slides)check(describe(slide.elements));
    return after;
  });
  await finish([],evidence,(changed,before,after)=>{
    const main='ppt/presentation.xml';
    const ids=xml=>Array.from(strFromU8(xml).matchAll(/<p:sldId[ ]+[^>]*?\bid="(\d+)"/gu),m=>m[1]);
    assert.deepEqual(ids(after[main]),ids(before[main]));
    assert.deepEqual(changed.filter(p=>p!==main).sort(),original.slides.map(s=>s.partPath).sort());
    for(const part of changed.filter(p=>p!==main))for(const field of ['slidenum','datetime1'])assert.ok(strFromU8(after[part]).includes('type="'+field+'"'));
  });
  for(const slide of (await deck()).slides)check(describe(slide.elements));
  context.passed('U-D01','U-D18');
}

const pictures=['pptx-80-background-inspection.png','pptx-80-aerial-photo.jpg'];
export const insertPictureFixtures=[file,...pictures];

export async function selectAssets(context,names){
  const {ui,evaluate,until,project,hit}=context;
  const dialog='.path-picker[open]';
  const address=ui(dialog+' .path-picker-toolbar input');
  const row=name=>ui(dialog+' .path-picker-row[data-path='+JSON.stringify(join(project,name))+']');
  await until(()=>evaluate('Boolean('+address+')'),'open local picker');
  await evaluate('(()=>{const f='+address+';if(f.value!=='+JSON.stringify(project)+'){f.value='+JSON.stringify(project)+';f.form.requestSubmit()}})()');
  for(const [index,name] of names.entries()){
    await until(()=>evaluate(row(name)+'?.closest("[aria-busy]")?.getAttribute("aria-busy")==="false"'),'list the local asset '+name);
    await evaluate(row(name)+'.dispatchEvent(new MouseEvent("click",{bubbles:true,metaKey:'+Boolean(index)+'}))');
  }
  for(const name of names)assert.equal(await evaluate(row(name)+'.getAttribute("aria-selected")'),'true');
  await hit('import the selected local assets',dialog+' .path-picker-accept:not(:disabled)');
  await until(()=>evaluate('!'+ui(dialog)),'dismiss the local picker');
}

export async function checkPptxInsertPicturesDesktop(context){
  const {evaluate,ui}=context;
  const describe=shapes=>shapes.filter(e=>e.type==='image').map(e=>({id:e.id,name:e.name,bounds:e.bounds,src:e.resourceId}));
  const {tab,tool,wait,commit,finish,cancel,status,current}=await tableDriver(context,'insertPictures',file,1,describe);
  const before=await status(),initial=await current();
  await tab('开始');await tool('图片');await wait('.path-picker[open]','choose a local picture from Home');await cancel();
  assert.equal((await status()).revision,before.revision);assert.deepEqual(await current(),initial);
  for(const [name,assets] of [['开始',pictures.slice(0,1)],['插入',pictures]]){
    await tab(name);
    await commit('D03-'+assets.length,async()=>{
      await tool('图片');await selectAssets(context,assets);
    },async(before,after)=>{
      const added=after.slice(before.length);
      assert.deepEqual(added.map(e=>e.name),assets);
      const {slideSize:size}=await pptxGuideDesktopDriver(context).deck();
      for(const item of added){
        const {x,y,width,height}=item.bounds;
        assert.ok(width>0&&height>0&&x>=0&&y>=0&&x+width<=size.width&&y+height<=size.height);
        await wait(shape(item.id)+'.office-active-object','keep new image '+item.id+' selected');
        assert.equal(await evaluate('Boolean('+ui(shape(item.id)+' img')+')'),true);
      }
      if(added.length===2)assert.ok(added[0].bounds.x+added[0].bounds.width<=added[1].bounds.x);
      return added;
    },assets.length===1);
  }
  await finish(['U-D03'],{cancelled:true},(changed,before,after,final)=>{
    for(const item of final)assert.ok(after[item.src]?.length>0);
    assert.ok(changed.includes('ppt/slides/slide1.xml')&&changed.includes('ppt/slides/_rels/slide1.xml.rels'));
  });
}

export async function checkPptxCaptureDeniedDesktop(context) {
  assert.equal(process.env.MOKREW_TEST_LAUNCH_SERVICES,'1','Use a separate macOS app with no screen grant');
  return checkPptxCaptureCancelDesktop(context,true);
}

export async function checkPptxCaptureCancelDesktop(context,denied=false){
  const {ui,evaluate,mouseClick,until,desktopPid,savedChecklistSamples,project}=context;
  const {execFileSync}=await import('node:child_process'),{fileURLToPath}=await import('node:url');
  const {writeFileSync}=await import('node:fs');
  const helper=join(project,'cancel-capture');
  execFileSync('swiftc',[fileURLToPath(new URL('./check-pptx-capture-cancel.swift',import.meta.url)),'-o',helper]);
  const native=action=>execFileSync(helper,[String(desktopPid),action],{encoding:'utf8'}).trim();
  const scenario=denied?'captureDenied':'captureCancel';
  const {tab,tool,wait,current,status,nextFrame}=await tableDriver(context,scenario,file,1,shapes=>shapes.map(s=>s.id));
  const original=await current(),before=await status(),observed=[];
  for(const [label,mode] of [['截取屏幕区域','visible'],['截屏时隐藏当前窗口','hidden']]){
    native('focus');await until(()=>evaluate('document.hasFocus()'),'focus this test process');
    await context.hit('select title before opening capture',shape(2));
    await tab('插入');await tool('屏幕截图');
    await wait(item(label),'show both native capture choices');
    assert.equal(await evaluate(ui(item(label))+'.disabled'),false);
    await mouseClick(item(label));
    assert.equal(native(denied?'denied':'cancel'),mode);
    await until(()=>evaluate('document.hasFocus()&&document.visibilityState==="visible"'),'return to the visible presentation');
    await nextFrame();
    const focused=await until(()=>evaluate('document.activeElement.dataset.slideShape||document.activeElement.getAttribute("aria-label")'),'restore the presentation control focus');
    assert.ok(focused==='2'||focused==='屏幕截图',focused);
    assert.deepEqual(await current(),original);
    assert.equal((await status()).cursor,before.cursor);
    assert.equal((await status()).revision,before.revision);
    observed.push({mode,focused,cancelled:true,...(denied?{status:'denied',permissionRequest:false}:{})});
  }
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,scenario+'.json'),JSON.stringify(observed));
  context.passed(denied?'U-D05 U-S05 denied by macOS, cancelled':'U-D05-cancel-only');
}

export async function checkPptxCaptureCardsDesktop(context) {
  const {ui,evaluate,mouseClick,until,desktopPid,project,call}=context;
  const {execFileSync}=await import('node:child_process'),{fileURLToPath}=await import('node:url');
  const {startDisplay}=await import('./check-pptx-native-displays-desktop.mjs');
  const display=join(project,'test-display'),helper=join(project,'capture-cards');
  execFileSync('clang',['-fobjc-arc','-framework','AppKit','-framework','CoreGraphics','-framework','QuartzCore',
    fileURLToPath(new URL('./check-pptx-native-display-macos.m',import.meta.url)),'-o',display]);
  execFileSync('swiftc',[fileURLToPath(new URL('./check-pptx-capture-cancel.swift',import.meta.url)),'-o',helper]);
  const native=action=>execFileSync(helper,[String(desktopPid),action],{encoding:'utf8'}).trim();
  const {tab,tool,wait,status,nextFrame,finish,commit,cancel}=await tableDriver(context,'captureCards',file,1,
    shapes=>shapes.map(s=>({id:s.id,text:s.text??'',type:s.type,source:s.resourceId,bounds:s.bounds})));
  const before=await status();
  const screen=await startDisplay(display,'labels');
  const canvas='dialog[open] canvas[aria-label="截图画布"]';
  const pixels=async selector=>evaluate(`(()=>{
    const node=${ui(selector)};
    if(!node)return;
    let source=node;
    if(source.tagName==='IMG'){
      if(!node.naturalWidth)return;
      source=document.createElement('canvas');
      source.width=node.naturalWidth;source.height=node.naturalHeight;
      source.getContext('2d').drawImage(node,0,0);
    }
    const ctx=source.getContext('2d');
    const at=x=>Array.from(ctx.getImageData(source.width*x,source.height/2,1,1).data);
    return {width:source.width,height:source.height,left:at(.25),right:at(.75)};
  })()`);
  const inspect=sample=>{
    assert.ok(sample.left[1]>sample.left[2]+50&&sample.right[2]>sample.right[1]+80,JSON.stringify(sample));
  };
  const samples=[];
  try {
    for(const [label,mode] of [['截取屏幕区域','visible'],['截屏时隐藏当前窗口','hidden'],['截屏时隐藏当前窗口','hidden']]){
      native('focus');await until(()=>evaluate('document.hasFocus()'),'focus isolated presentation');
      await context.hit('select slide title',shape(2));
      await tab('插入');await tool('屏幕截图');
      await wait(item(label),'open native capture');
      await mouseClick(item(label));
      assert.equal(native('cards'),mode);
      const sample=await until(()=>pixels(canvas),'capture only the private test display');
      inspect(sample);
      assert.deepEqual([sample.width,sample.height],[1600,1000]);
      await until(()=>evaluate('document.hasFocus()&&document.visibilityState==="visible"'),'restore hidden window');
      samples.push({mode,sample});
      if(samples.length<3){
        await mouseClick('dialog[open] '+button('识别截图文字'));
        const area='dialog[open] textarea[aria-label="可校对的识别文字"]';
        const recognized=await until(()=>evaluate(ui(area)+'?.value'),'recognize QA card titles');
        assert.ok(/GREEN/i.test(recognized)&&/BLUE/i.test(recognized),recognized);
        samples.at(-1).recognized=recognized;
        await evaluate(ui(area)+'.focus();'+ui(area)+'.select()');
        await call('Input.insertText',{text:'GREEN CHANNEL / BLUE CHANNEL 核验'});
        await mouseClick('dialog[open] '+button('复制结果'));
        await until(()=>evaluate("navigator.clipboard.readText().then(s=>s==='GREEN CHANNEL / BLUE CHANNEL 核验')"),'copy screenshot correction');
      }
      if(samples.length===2) {
        await commit('text',()=>mouseClick('dialog[open] '+button('插入为文本框')),async(before,after)=>{
          assert.equal(after.at(-1).text,'GREEN CHANNEL / BLUE CHANNEL 核验');
          assert.equal(after.length,before.length+1);
          return after.at(-1);
        });
      } else if(mode==='visible'){
        await cancel();
        await until(()=>evaluate('!'+ui(canvas)),'discard before editing');
        assert.equal((await status()).revision,before.revision);
      }
    }
  } finally {await screen.close()}
  await nextFrame();
  const [start,end]=await evaluate(`(()=>{const r=${ui(canvas)}.getBoundingClientRect();
    return [.2,.8].map(k=>({x:r.left+k*r.width,y:r.top+k*r.height}))})()`);
  for(const [type,point] of [['mousePressed',start],['mouseMoved',end],['mouseReleased',end]]){
    await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  }
  const read=async item=>{
    const sample=await until(()=>pixels(shape(item.id)+' .slide-picture-frame img'),'render inserted screenshot');
    inspect(sample);
    assert.ok(Math.abs(sample.width-960)<6&&Math.abs(sample.height-600)<6,JSON.stringify(sample));
    return sample;
  };
  await commit('capture',()=>mouseClick('dialog[open] '+button('插入当前页')),async(before,after)=>{
    assert.equal(after.length,before.length+1);
    return read(after.at(-1));
  });
  let last;
  await finish([],{samples,display:screen.state},(changed,before,after,items)=>{
    last=items.at(-1);
    assert.ok(changed.includes(last.source)&&changed.includes('ppt/slides/slide1.xml'));
    assert.equal(Buffer.from(after[last.source]).subarray(1,4).toString(),'PNG');
  });
  await read(last);
  context.passed('U-D05-private-display','U-S05-screen-ocr');
}
