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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {setTimeout as delay} from 'node:timers/promises';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

import {pathToFileURL} from 'node:url';
import {createCanvas} from '@napi-rs/canvas';
import {commitSlideText} from './check-pptx-text-input.mjs';
const sample='pptx-07-tables-and-charts.pptx';
export const systemMenuSamples=[sample];

export const menuMasterSamples=['pptx-42-notes-and-handout-masters.pptx'];
export const windowSamples=[sample,...menuMasterSamples];

async function nativeDriver(context,file=sample){
  const {project,desktopPid,savedChecklistSamples,openOffice,hit,ui,evaluate,until,passed}=context;
  const g=pptxGuideDesktopDriver(context);
  const binary=process.env.MOKREW_TEST_PPTX_MENU_DRIVER||join(project,'check-menu');
  if(!process.env.MOKREW_TEST_PPTX_MENU_DRIVER)
    execFileSync('swiftc',['scripts/check-pptx-menu-macos.swift','-o',binary]);
  const log=[];
  const ax=(action,path)=>{
    try{
      const value=JSON.parse(execFileSync(binary,[String(desktopPid),action,...path],{timeout:6500,encoding:'utf8'}));
      console.log(action,path.join(' > '),value.map(v=>v.title+(v.enabled?'':'×')+v.mark).join(' '));
      log.push({action,path,value});
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'system-menu.json'),JSON.stringify(log,null,2));
      return value;
    }catch(error){console.error(error.stdout);throw error}
  };
  const read=async(...path)=>{await delay(125);return ax('read',path)};
  const press=async(...path)=>{await delay(110);ax('press',path);await g.nextFrame()};
  // The AppKit menu is published over IPC. Observe the requested state before
  // sending a real keystroke, without retrying any mutating command.
  const expectMenu=async(path,condition)=>{
    let observed;
    await until(async()=>condition(observed=await read(...path)),'native menu state '+path.join(' › '));
    return observed;
  };
  const home='.document-body .slide-surface[data-document-page="1"]';
  const title=home+' [data-slide-shape="2"]';
  await context.resize(1520,920);
  await openOffice(file,home);
  const menus=await read();
  assert.ok(menus.some(row=>row.title==='幻灯片放映'));
  const menuFile=await read('文件');
  assert.equal(menuFile.find(item=>item.title==='保存')?.enabled,false);
  await g.edit();
  const status=()=>g.status();
  const change=async(fn,label)=>{
    const before=await status();
    await fn();
    await until(async()=>(await status()).revision!==before.revision,label);
    await g.wait('.document-body .slide-surface[data-document-revision="'+(await g.status()).revision+'"]:not([hidden])','render the current revision');
    await g.nextFrame();
  };
  const undo=()=>change(()=>press('编辑','撤销'),'undo from system menu');
  const redo=()=>change(()=>press('编辑','重做'),'redo from system menu');
  const persist=async()=>{
    await press('文件','保存');
    await until(async()=>!(await g.status()).dirty,'save native change');
    await context.reopenSavedOffice(file,'.slide-surface');
    await g.edit();
  };
  return {...g,read,press,expectMenu,change,undo,redo,persist,home,title,menus,nativeKey:async key=>{
    await delay(140);
    ax('key',[key]);
    await g.nextFrame();
  }};
}

export async function checkPptxSystemMenus(context){
  const {hit,passed}=context;
  const g=await nativeDriver(context);
  const {read,press,change,undo,redo,persist,title}=g;
  await hit('select title',title);
  await read('格式','对齐方式');
  await read('格式','文字对齐方式');
  await read('视图');
  for(const [group,prop,list] of [
    ['对齐方式','alignment',[['右对齐','right'],['左对齐','left'],['居中','center'],['两端对齐','justify'],['分散对齐','distributed']]],
    ['文字对齐方式','fontAlignment',[['顶端对齐','t'],['居中','ctr'],['罗马方式对齐','base'],['底端对齐','b']]],
  ]){
    const field=async()=>(await g.drawing('2')).textBody.paragraphs[0][prop];
    for(const [label,expected] of list){
      await hit('target title',title);
      const before=await field();
      await change(()=>press('格式',group,label),'set '+label);
      assert.equal(await field(),expected);
      assert.ok((await read('格式',group)).find(e=>e.title===label)?.mark);
      await undo();assert.equal(await field(),before);
      await redo();assert.equal(await field(),expected);
      await persist();
      assert.equal(await field(),expected);
    }
  }
  passed('U-T24','U-T25','U-T26','U-T27','U-T28','U-T29','U-T30','U-T31','U-T32');
}
export async function checkNativeInk(context){
  const {createPptxDocumentSession}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(context.project,sample);
  const d=createPptxDocumentSession(path,readFileSync(path));
  const canvas=createCanvas(150,55),ctx=canvas.getContext('2d');
  ctx.strokeStyle='#315B70';ctx.lineWidth=3;ctx.moveTo(12,15);ctx.lineTo(52,44);ctx.lineTo(135,9);ctx.stroke();
  for(const [index,slideId] of ['256','256','257','258'].entries()){
    d.apply({kind:'presentation.addInk',slideId,bounds:{x:3000000,y:1350000+index*850000,width:2100000,height:800000},
      color:'#315B70',width:2.5,points:[{x:.1,y:.3},{x:.35,y:.8},{x:.9,y:.15}],previewBase64:canvas.toBuffer('image/png').toString('base64')});
  }
  writeFileSync(path,d.serialize());d.close();
  const g=await nativeDriver(context);
  const count=async()=>(await g.deck()).slides.map(slide=>slide.elements.filter(item=>item.type==='ink').length);
  for(const [label,before,after] of [['删除本页的墨迹对象',[2,1,1],[0,1,1]],['删除所有墨迹对象',[0,1,1],[0,0,0]]]){
    assert.deepEqual(await count(),before);
    await g.change(()=>g.press('编辑','标记',label),label);
    assert.deepEqual(await count(),after);
    await g.undo();assert.deepEqual(await count(),before);
    await g.redo();assert.deepEqual(await count(),after);
    await g.persist();assert.deepEqual(await count(),after);
    const marked=await g.read('编辑','标记');
    assert.deepEqual(marked.map(entry=>entry.enabled),[false,after[1]===1]);
  }
  context.passed('U-T14','U-T15');
}

export async function checkNativeInsert(context){
  const {call,hit,passed,until,evaluate,ui}=context;
  const g=await nativeDriver(context);
  const rev=(await g.status()).revision;
  for(const [category,label] of [['图片','本地图片'],['视频和音频','文件中的视频'],['视频和音频','文件中的音频']]){
    await g.press('插入',category,label);
    await g.wait('dialog.path-picker[open]','show local picker for '+label);
    await g.cancel();
    await until(()=>evaluate('!'+ui('dialog.path-picker[open]')),'cancel without insertion');
    assert.equal((await g.status()).revision,rev);
  }
  passed('U-T19','U-T20','U-T21');
  for(const [label,value,y] of [['横向文本框','North Pier',.62],['竖向文本框','海岸线',.32]]){
    const title=async()=>(await g.deck()).slides[0].elements.find(e=>e.textBox&&e.text===value);
    await g.press('插入','文本框',label);
    await g.wait('.document-body[data-slide-draw-tool="textBox"]','enter placement');
    const rect=await g.box(g.home);
    const xy=(x,y)=>({x:rect.x+rect.width*x,y:rect.y+rect.height*y});
    await g.mouse('mousePressed',xy(.15,y));
    await g.mouse('mouseMoved',xy(.36,y+.23));
    await g.mouse('mouseReleased',xy(.36,y+.23));
    const edit=g.home+' [data-slide-text-placement] [data-slide-inline-editor]';
    await g.wait(edit,'inline input for '+label);
    await until(()=>evaluate(ui(edit)+'?.contains(document.activeElement)'),'text box owns focus');
    await call('Input.insertText',{text:value});
    await until(()=>evaluate(ui(edit)+'.textContent.includes('+JSON.stringify(value)+')'),'draft text');
    await g.change(()=>commitSlideText(context),label);
    const check=async()=>{
      const item=await title();
      assert.ok(item);
      assert.equal(item.textBody.properties?.vertical??'horizontal',label==='竖向文本框'?'east-asian-vertical':'horizontal');
    };
    await check();
    await g.undo();assert.equal(await title(),undefined);
    await g.redo();await check();
    await g.persist();await check();
  }
  passed('U-T22','U-T23');
}

export async function checkNativeMasters(context){
  const g=await nativeDriver(context,menuMasterSamples[0]);
  await context.hit('navigate to page two','.office-nav [data-slide-number="2"]');
  const current='.slide-surface[data-document-page="2"]:not([hidden])';
  await g.wait(current,'selected slide 2');
  const rev=(await g.status()).revision;
  for(const [label,kind] of [["幻灯片母版","slide"],['备注母版','notes'],['讲义母版','handout']]){
    await g.press('视图','母版',label);
    const target=kind==='layout'?'.office-master-paper[aria-label="版式画布"]':'.office-master-paper[data-master-canvas="'+kind+'"]';
    await g.wait(target,'enter '+kind);
    await g.tool('关闭母版视图');
    await g.wait(current,'return to original slide');
    assert.equal((await g.status()).revision,rev);
  }
  context.passed('U-T16','U-T17','U-T18');
}
export async function checkPackageHandoff(context){
  const {project,hit,evaluate,until,passed,ui,savedChecklistSamples}=context;
  const {unzipSync,zipSync,strFromU8,strToU8}=await import('fflate');
  const {mkdirSync,existsSync}=await import('node:fs');
  const {createPptxDocumentSession}=await import(pathToFileURL(join(context.tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,sample);
  const parts=unzipSync(readFileSync(path));
  const keys=['east/chart.png','west/chart.png'];
  // Independent input fixture with two valid external relationships. Both
  // pictures have the same basename. Neither belongs in the other folder.
  for(const [index,key] of keys.entries()){
    const root=key.split('/')[0];
    mkdirSync(join(project,root));
    const picture=createCanvas(25,25),ctx=picture.getContext('2d');
    ctx.fillStyle=index?'#9e3542':'#35749e';ctx.fillRect(0,0,25,25);
    writeFileSync(join(project,key),picture.toBuffer('image/png'));
    const rels='ppt/slides/_rels/slide'+(index+1)+'.xml.rels';
    const slide='ppt/slides/slide'+(index+1)+'.xml';
    const id='rIdHandoff'+index;
    const schema='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    parts[rels]=strToU8(strFromU8(parts[rels]).replace('</Relationships>',
      '<Relationship Type="'+schema+'/hyperlink" Id="'+id+'" TargetMode="External" Target="'+key+'"/></Relationships>'));
    const source=strFromU8(parts[slide]);
    const edited=source.replace(/<p:cNvPr\b([^>]*?)\s*\/>/,(_,attrs)=>
      '<p:cNvPr'+attrs+'><a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="'+schema+'" r:id="'+id+'"/></p:cNvPr>');
    assert.notEqual(edited,source);
    parts[slide]=strToU8(edited);
  }
  const before=Buffer.from(zipSync(parts));
  writeFileSync(path,before);
  const native=process.env.MOKREW_PPTX_SCENARIO==='nativePackage';
  const g=native?await nativeDriver(context):pptxGuideDesktopDriver(context);
  if(!native){await context.resize(1552,960);await g.open(sample)}
  const rev=(await g.status()).revision;
  await hit('select the title','.document-body .slide-surface[data-document-page="1"] [data-slide-shape="2"]');
  await g.tab('开始');
  await g.tool('增大字号');
  await until(async()=>(await g.status()).revision!==rev,'use unsaved current AST');
  await g.painted();
  const picker='dialog.path-picker[open]';
  const actions=['打包成文件夹','将演示文档打包成压缩文件'];
  const dialog='dialog.pptx-handoff[open]';
  const result=[];
  for(const [i,label] of actions.entries()){
    if(native)await g.press('文件','文件打包',label);
    else{
      await hit('open file menu','.office-file-menu');
      await hit('package the current revision','[role=menuitem][aria-label="文件打包"]');
      await hit(label,'[role=menuitem][aria-label="'+label+'"]');
    }
    await g.wait(dialog,'confirm local resources');
    const listed=await evaluate('Array.from('+ui(dialog)+'.querySelectorAll("li"),n=>n.textContent)');
    assert.deepEqual(listed,[sample,...keys]);
    await hit('confirm local assets',dialog+' button[aria-label="确认打包"]');
    const ok=picker+' .path-picker-accept:not(:disabled)';
    await g.wait(ok,'destination');
    const filename=picker+' .path-picker-details input';
    const folder=await evaluate(ui(filename)+'.value');
    const entry=join(project,folder);
    if(!i){
      mkdirSync(entry);
      writeFileSync(join(entry,'original.txt'),'kept');
      await hit('reject an existing directory',ok);
      await until(()=>evaluate(ui(picker)+'?.textContent.includes("已存在")'),'report folder conflict');
      assert.equal(readFileSync(join(entry,'original.txt'),'utf8'),'kept');
      await context.valueOf(filename,folder+'-2');
    }
    await hit('write the local package',ok);
    const dest=i?entry:entry+'-2';
    await until(()=>existsSync(dest),'receive saved package');
    await until(()=>evaluate('!'+ui(picker)),'close picker');
    const unpacked=i?unzipSync(readFileSync(dest)):undefined;
    const root=i?join(project,'extracted'):dest;
    if(i){
      assert.deepEqual(Object.keys(unpacked).sort(),[...keys,sample].sort());
      for(const name of [sample,...keys]){
        if(name.includes('/'))mkdirSync(join(root,name.split('/')[0]),{recursive:true});
        else mkdirSync(root);
        writeFileSync(join(root,name),unpacked[name]);
      }
    }
    const bytes=readFileSync(join(root,sample));
    const cold=createPptxDocumentSession(join(root,sample),bytes);
    const deck=cold.ast().presentation;
    assert.equal(deck.slides[0].elements.find(e=>e.id==='2').textBody.paragraphs[0].runs[0].fontSize,36);
    const links=cold.ast().source.relationshipSets.flatMap(set=>set.relationships).filter(r=>r.targetMode==='External');
    assert.ok(keys.every(key=>links.some(r=>r.target===key&&r.type.endsWith('/hyperlink'))),JSON.stringify(links));
    const saved=unzipSync(bytes);
    for(const [index,key] of keys.entries()){
      assert.ok(strFromU8(saved['ppt/slides/slide'+(index+1)+'.xml']).includes('r:id="rIdHandoff'+index+'"'));
      assert.ok(strFromU8(saved['ppt/slides/_rels/slide'+(index+1)+'.xml.rels']).includes('Target="'+key+'"'));
    }
    cold.close();
    for(const key of keys)assert.equal(Buffer.compare(readFileSync(join(root,key)),readFileSync(join(project,key))),0);
    assert.equal(Buffer.compare(readFileSync(path),before),0);
    assert.equal((await g.status()).dirty,true);
    result.push({label,listed,bytes:bytes.length});
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,i?'handoff.zip':'handoff.pptx'),i?readFileSync(dest):bytes);
  }
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'handoff.json'),JSON.stringify(result));
  passed(...(native?['U-T12','U-T13']:['U-A16']));
}
export async function checkNativeBar(context) {
  const {hit,passed,until,ui,evaluate}=context;
  const g=await nativeDriver(context);
  const {read,press,menus,home}=g;
  const rev=(await g.status()).revision;
  const close=async selector=>{
    await g.cancel();
    await until(()=>evaluate('!'+ui(selector)),'restore the document after '+selector);
  };
  const application=menus[1].title;
  const actions=await read(application);
  assert.ok(actions.some(item=>item.title==='演示偏好设置'));
  assert.equal(actions.some(item=>item.title==='保存'),false);
  await press(application,'演示偏好设置');
  await g.wait('.pptx-file-preferences[open]','show the local preferences');
  await close('.pptx-file-preferences[open]');
  passed('U-T01');
  const view=async()=>read('视图');
  for(const text of ['标尺','网格']){
    const checked=async()=>Boolean((await view()).find(v=>v.title===text)?.mark);
    const current=await checked();
    for(const enabled of [!current,current]){
      await press('视图',text);
      await until(()=>evaluate(ui('.document-ribbon:not([hidden]) button[aria-label="'+text+'"]')+'?.ariaPressed==="'+enabled+'"'),'sync '+text);
      assert.equal(await checked(),enabled);
    }
  }
  assert.equal((await g.status()).revision,rev);
  passed('U-T04');
  await read('工具');
  for(const [text,selector] of [['拼写检查','.office-slide-spelling[open]'],['文档比对','dialog.path-picker[open]'],
    ['文档加密','.office-package-protection[open]'],['幻灯片大小','[role=menu]']]){
    await press('工具',text);
    await g.wait(selector,text);
    await close(selector);
    await g.wait(home,'return to original page');
    assert.equal((await g.status()).revision,rev);
  }
  passed('U-T07');
  const windows=await read('窗口');
  assert.ok(windows.some(v=>v.mark&&v.title===sample));
  await read('帮助');
  await press('帮助','查找命令');
  const search='.office-command-search input';
  await g.wait(search,'local command search');
  await context.call('Input.insertText',{text:'版式'});
  await g.wait('.office-command-result[aria-label="版式"]','find Layout without an external browser');
  await close(search);
  await until(()=>evaluate('!'+ui('.office-command-search')),'leave local search');
  await g.nextFrame();
  await until(()=>evaluate('document.hasFocus() && !document.querySelector("dialog:modal")'),'search returned focus to the presentation');
  await g.expectMenu(['帮助'],entries=>entries.some(v=>v.title==='快捷键'&&v.enabled));
  await press('帮助','快捷键');
  const keys='dialog[aria-label="快捷键"][open]';
  try {
    await g.wait(keys,'local key reference');
  } catch (error) {
    console.log('Help focus after native action',await evaluate(`[document.hasFocus(),document.activeElement?.className,
      [...document.querySelectorAll('dialog[open]')].map(item=>item.ariaLabel)]`));
    throw error;
  }
  assert.match(await evaluate(ui(keys)+'.textContent'),/F5/);
  await close(keys);
  passed('U-T11');
}

export async function checkNativeBarEdit(context){
  const {hit,passed,until,ui,evaluate}=context;
  const g=await nativeDriver(context);
  const {read,press,nativeKey,change,title}=g;
  const verify=async value=>assert.equal((await g.drawing('2')).textBody.paragraphs[0].runs[0].fontSize,value);
  const file=await read('文件');
  assert.ok(file.some(v=>v.title==='保存'&&v.enabled&&v.key==='S'));
  const edit=await read('编辑');
  assert.equal(edit.find(v=>v.title==='撤销')?.enabled,false);
  await hit('select title',title);
  await g.tab('开始');
  await change(()=>g.tool('增大字号'),'dirty title');
  await verify(36);
  assert.ok((await g.status()).dirty);
  await g.wait('.office-quick-actions button[aria-label="撤销"]:not(:disabled)','enable undo after one edit');
  const dirtyEdit=await g.expectMenu(['编辑'],entries=>entries.some(v=>v.title==='撤销'&&v.enabled));
  const undo=dirtyEdit.find(v=>v.title==='撤销');
  assert.ok(undo?.enabled&&undo.key==='Z',JSON.stringify(undo));
  await change(()=>nativeKey('undo'),'Command-Z through macOS');
  await verify(34);
  assert.equal((await g.status()).canUndo,false);
  await g.expectMenu(['编辑'],entries=>entries.some(v=>v.title==='重做'&&v.enabled));
  await change(()=>nativeKey('redo'),'Command-Shift-Z through macOS');
  await verify(36);
  assert.equal((await g.status()).canRedo,false);
  await nativeKey('save');
  await until(async()=>!(await g.status()).dirty,'native save of the draft');
  await context.reopenSavedOffice(sample,'.slide-surface');
  await verify(36);
  await g.edit();
  passed('U-T02','U-T03');
  const blank=await until(()=>evaluate(`(()=>{
    const sheet=${ui(g.home)}, bounds=sheet.getBoundingClientRect();
    for(const fy of [.82,.72,.92,.54,.3])for(const fx of [.92,.84,.67,.1,.03]){
      const x=bounds.left+bounds.width*fx, y=bounds.top+bounds.height*fy;
      if(document.elementFromPoint(x,y)===sheet)return {x,y};
    }
  })()`),'locate empty paper clear of the slideshow controls');
  await g.mouse('mousePressed',blank);await g.mouse('mouseReleased',blank);
  await g.nextFrame();
  assert.equal(await evaluate('Boolean(document.querySelector("dialog:modal, .slide-surface .office-active-object"))'),false);
  assert.equal((await g.status()).mode,'edit');
  const disabled=await g.expectMenu(['格式','对齐方式'],entries=>entries.every(entry=>!entry.enabled));
  assert.ok(disabled.length===5&&disabled.every(entry=>!entry.enabled));
  await g.tab('插入');
  const groups=await read('插入');
  assert.ok(groups.some(v=>v.title==='文本框'));
  await g.expectMenu(['插入'],entries=>entries.some(v=>v.title==='新建幻灯片'&&v.enabled));
  const links=await read('插入','批注与链接');
  assert.ok(links.some(v=>v.title.includes('超链接')&&!v.enabled));
  passed('U-T05');
  await hit('select full title',title);
  await g.wait(title+'.office-active-object','focus on full title');
  await g.expectMenu(['格式','对齐方式'],entries=>entries.some(v=>v.enabled));
  const {selectSlideText,slideTextEditor}=await import('./check-pptx-text-input.mjs');
  await context.mouseClick(title+' .slide-text-paragraph span');
  for(const type of ['keyDown','keyUp'])await context.call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
  const editor=title+' '+slideTextEditor;
  await g.wait(editor,'select a part of the title');
  await evaluate(selectSlideText(ui(editor),1,6));
  await g.nextFrame();
  await change(()=>press('格式','对齐方式','右对齐'),'native command honors active text focus');
  assert.equal((await g.drawing('2')).textBody.paragraphs[0].alignment,'right');
  await g.cancel();
  await g.undo();
  await g.redo();
  await g.persist();
  assert.equal((await g.drawing('2')).textBody.paragraphs[0].alignment,'right');
  passed('U-T06');
}

export async function checkNativeBarShow(context){
  const {hit,passed,until,evaluate,ui}=context;
  const g=await nativeDriver(context);
  const {read,press,nativeKey}=g;
  const show='.office-slideshow[open]';
  const pages=(await g.deck()).slides;
  await hit('select slide two','.office-nav [data-slide-number="2"]');
  const page='.document-body .slide-surface[data-document-page="2"]:not([hidden])';
  await g.wait(page,'page two');
  await read('幻灯片放映');
  for(const [name,cmd,index] of [['从当前页放映','current',1],['从头放映','start',0]]){
    for(const keyboard of [false,true]){
      if(keyboard)await nativeKey(cmd);
      else await press('幻灯片放映',name);
      await until(()=>evaluate(ui(show+' .office-slideshow-stage')+'?.dataset.slideId==='+JSON.stringify(pages[index].id)),name+' goes to the right slide');
      const menuState=enabled=>g.expectMenu(['幻灯片放映'],items=>
        ['从头放映','从当前页放映'].every(title=>items.find(entry=>entry.title===title)?.enabled===enabled));
      await menuState(false);
      await hit('stop show',show+' button[aria-label="关闭"]');
      await g.wait(page,'restore page two');
      await menuState(true);
    }
  }
  passed('U-T08');
  await read('工作区');
  await hit('select title for companion',page+' [data-slide-shape="2"]');
  await g.tab('开始');
  await g.change(()=>g.tool('增大字号'),'pending draft for both views');
  // The new edit changes the native menu token. Wait for the draft menu
  // before pressing its workspace command, just as for native undo/redo.
  await g.expectMenu(['文件'],entries=>entries.some(entry=>entry.title==='保存'&&entry.enabled));
  await g.press('工作区','打开第二视图');
  const other='.office-slide-companion[open]';
  await g.wait(other,'show second view');
  const first=page+' [data-slide-shape="2"] .slide-text-paragraph span';
  const second=other+' .slide-surface[data-document-page="2"] .slide-text-paragraph span';
  await g.wait(second,'render same slide in second view');
  const content=selector=>evaluate('['+ui(selector)+'.textContent,'+ui(selector)+'.style.fontSize]');
  const found=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(second)+'),n=>[n.textContent,n.style.fontSize])');
  const expected=await content(first);
  assert.ok(expected[0]);
  assert.ok(found.some(([text,size])=>expected[0]===text&&expected[1]===size),JSON.stringify({expected,found}));
  await hit('close companion',other+' button[aria-label="关闭"]');
  assert.ok((await g.status()).dirty);
  await g.undo();
  passed('U-T09');
}
export async function checkNativeWindow(context) {
  const {activeDocument,evaluate,hit,openOffice,passed,toggleMax,ui,until}=context;
  const g=await nativeDriver(context);
  const current=await activeDocument();
  const other=menuMasterSamples[0];
  const active=name=>'.tab[data-active=true] button.title[aria-label="'+name+'"]';
  const currentMenu=async name=>{
    const rows=await g.expectMenu(['窗口'],entries=>entries.some(item=>item.title===name&&item.mark));
    assert.deepEqual(rows.filter(entry=>entry.mark).map(entry=>entry.title),[name]);
    return rows;
  };
  await hit('select the title',g.title);
  await g.tab('开始');
  await g.change(()=>g.tool('增大字号'),'keep the first tab dirty');
  const before=await g.status();
  assert.equal(before.dirty,true);
  await toggleMax(false);
  await openOffice(other,'.slide-surface');
  const second=await activeDocument();
  assert.notEqual(current,second);
  const menus=await currentMenu(other);
  assert.deepEqual(menus.filter(entry=>windowSamples.includes(entry.title)).map(entry=>entry.title),windowSamples);
  for(const [name,id] of [[sample,current],[other,second],[sample,current]]){
    await g.press('窗口',name);
    await g.wait(active(name),'native tab '+name);
    await g.wait('.document-pane .slide-surface','restore '+name);
    await currentMenu(name);
    assert.equal(await activeDocument(),id);
  }
  assert.equal((await g.status()).revision,before.revision);
  assert.equal((await g.status()).dirty,true);
  const dialog='.editor-close-dialog[open]';
  for(const choice of ['取消','放弃']){
    await g.press('文件','关闭');
    await g.wait(dialog,'confirm closure of the correct tab');
    assert.ok((await evaluate(ui(dialog)+'.textContent')).includes(sample));
    await hit(choice,dialog+' button[aria-label="'+choice+'"]');
    await until(()=>evaluate('!'+ui(dialog)),'return to the workbench');
    if(choice==='取消'){
      await currentMenu(sample);
      assert.equal((await g.status()).revision,before.revision);
    }
  }
  await g.wait(active(other),'only the second document remains');
  assert.equal((await currentMenu(other)).some(item=>item.title===sample),false);
  await g.press('文件','关闭');
  await until(()=>evaluate('!'+ui('.document-pane .slide-surface')),'last presentation closed');
  await g.expectMenu([],entries=>!entries.some(v=>v.title==='幻灯片放映'));
  passed('U-T02','U-T10');
}
