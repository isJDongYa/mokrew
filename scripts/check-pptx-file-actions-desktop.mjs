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
import {createHash} from 'node:crypto';
import {copyFileSync,existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

export const fileActionFixtures=['pptx-07-tables-and-charts.pptx','pptx-22-paragraph-properties-and-lists.pptx'];
const [source,second]=fileActionFixtures;
const sha=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
const fileButton='.document-ribbon:not([hidden]) .office-file-menu';
const menuLabel=name=>'[role=menuitem][aria-label="'+name+'"]';
const tab=name=>'.tab[data-file-tab] button.title[aria-label="'+name+'"]';
const active=name=>'.tab[data-active=true] button.title[aria-label="'+name+'"]';
const picker='dialog.path-picker[open]';
const accept=picker+' .path-picker-accept:not(:disabled)';
const input=picker+' .path-picker-details input[type=text]';
const shape=id=>'.slide-surface:not([hidden]) [data-slide-shape="'+id+'"]';
const button=label=>'button[aria-label="'+label+'"]';
const settings='dialog.pptx-file-preferences[open]';
const dirty='.tab[data-active=true] .tab-dirty:not([hidden])';

async function fileDriver(context,name) {
  const {evaluate,ui,hit,mouseClick,until,valueOf,project,savedChecklistSamples,resize}=context;
  const g=pptxGuideDesktopDriver(context);
  const {open,wait,status,painted}=g;
  const path=file=>join(project,file);
  const files=async label=>{
    await hit('open file menu',fileButton);
    await wait(menuLabel(label),'file command '+label);
    await evaluate(ui(menuLabel(label))+'.scrollIntoView({block:"nearest"})');
    await g.nextFrame();
    await mouseClick(menuLabel(label));
  };
  const choose=async name=>{
    const row=picker+' .path-picker-row[data-path='+JSON.stringify(path(name))+']';
    await wait(row,'select '+name);await hit('choose '+name,row);
    await hit('accept selected source',accept);
  };
  const gone=async selector=>until(()=>evaluate('!'+ui(selector)),'dismiss '+selector);
  const save=async name=>{
    await wait(input,'native file name');await valueOf(input,name);
    await hit('save to '+name,accept);
  };
  const select=async name=>{
    await hit('activate '+name,tab(name));await wait(active(name),'active '+name);
    await wait(fileButton,'load '+name+' menu');await g.nextFrame();
  };
  const mark=async()=>{
    await hit('select title',shape(2));await g.tab('开始');
    const s=await status();
    await g.tool('斜体');
    await until(async()=>(await status()).revision>s.revision,'edit native title');
    await painted();await wait(dirty,'show dirty marker');
  };
  const proof=(data,artifacts=[])=>{
    if(!savedChecklistSamples)return;
    mkdirSync(savedChecklistSamples,{recursive:true});
    const outputs=Object.fromEntries(artifacts.map(n=>{
      copyFileSync(path(n),join(savedChecklistSamples,n));return [n,sha(path(n))];
    }));
    writeFileSync(join(savedChecklistSamples,name+'.json'),JSON.stringify({...data,outputs},null,2));
  };
  await resize(1750,1000);await open(source);
  return {...g,path,files,choose,gone,save,select,mark,proof};
}

export async function checkPptxFileCopyDesktop(context) {
  const {hit,ui,evaluate,until,activeDocument,shot,passed,host}=context;
  const {files,save,path,proof,mark,status,wait,gone,choose,cancel,edit,history}=await fileDriver(context,'fileCopy');
  const name='Copy from unsaved revision.pptx',copy='保存演示文稿副本';
  const original=sha(path(source)),replacement=sha(path(second));
  copyFileSync(path(second),path(name));
  const id=await activeDocument();
  await mark();
  const initial=await status();
  await files(copy);
  await save('Reject .xlsx');
  await wait(picker+' .path-picker-error:not([hidden])','reject extension');
  assert(!existsSync(path('Reject .xlsx')));
  const replace='.pptx-replace-target[open]';
  await save(name);
  await until(()=>evaluate('Boolean('+ui(replace)+'||'+ui(picker+' .path-picker-error:not([hidden])')+')'),'prompt before replacing');
  assert(await evaluate('Boolean('+ui(replace)+')'),await evaluate(ui(picker+' .path-picker-error')+'?.textContent'));
  await wait(replace,'prompt before replacing');
  assert.equal(sha(path(name)),replacement);
  await shot('pptx-fileCopy-confirm');
  await hit('do not replace',replace+' '+button('取消'));
  await gone(replace);
  assert.equal(sha(path(name)),replacement);
  await save(name);await wait(replace,'second confirmation');
  assert.equal(sha(path(name)),replacement);
  await hit('confirm independent copy',replace+' '+button('替换'));
  await gone(picker);
  await until(()=>sha(path(name))!==replacement,'write current revision');
  const edited=sha(path(name));
  assert.notEqual(edited,original);
  assert.equal(sha(path(source)),original);assert.equal(await activeDocument(),id);
  assert.equal((await status()).revision,initial.revision);
  assert((await status()).dirty);
  const xml=unzipSync(readFileSync(path(name)))['ppt/slides/slide1.xml'];
  assert.match(Buffer.from(xml).toString(),/\bi="1"/u);
  await shot('pptx-fileCopy-origin');
  await files(copy);await save('Another native copy');
  await gone(picker);assert.equal(sha(path('Another native copy.pptx')),edited);
  await files('打开演示文稿');
  await choose(name);await wait(active(name),'open actual native clone');
  await wait(shape(2),'reopened cloned title');await edit();
  const other=await activeDocument();assert.notEqual(other,id);
  await mark();
  await history('撤销');await until(async()=>!(await status()).dirty,'undo clone change');
  await history('重做');await until(async()=>(await status()).dirty,'redo clone change');
  await files('保存');await until(async()=>!(await status()).dirty,'save clone only');
  assert((await host.runtime.dispatch('document.status',{id})).dirty);
  assert.equal(sha(path(source)),original);
  await shot('pptx-fileCopy-clone');
  proof({source,original,replacement,edited,current:sha(path(name)),firstId:id,secondId:other},[name,'Another native copy.pptx']);
  passed('U-A15','U-A29');
}

export async function checkPptxFileOpenDesktop(context) {
  const {hit,ui,evaluate,until,activeDocument,shot,passed}=context;
  const {files,save,path,proof,mark,status,wait,gone,choose,cancel,select}=await fileDriver(context,'fileOpen');
  const name='New empty presentation.pptx',clone='Local template copy.pptx',original=sha(path(source));
  const id=await activeDocument();
  await mark();
  const revision=(await status()).revision;
  await hit('open file menu',fileButton);
  await wait(menuLabel('新建演示文稿'),'native File command');
  await shot('pptx-fileOpen-menu');
  await cancel();await gone(menuLabel('新建演示文稿'));
  assert.equal((await status()).revision,revision);
  await files('演示偏好设置');await wait(settings,'local preference dialog');
  const readOnly=settings+' input[type=checkbox]';
  assert(await evaluate('document.activeElement==='+ui(readOnly)));
  await hit('toggle read-only preference',readOnly);
  await hit('cancel preference',settings+' '+button('取消'));await gone(settings);
  await files('演示偏好设置');await wait(settings,'preference after cancel');
  assert.equal(await evaluate(ui(readOnly)+'.checked'),false);
  await hit('toggle read-only preference',readOnly);
  await hit('choose a local template',settings+' '+button('选择模板'));await choose(second);
  await until(()=>evaluate(ui(settings+' input[readonly]')+'?.value?.endsWith('+JSON.stringify(second)+')'),'remember template');
  await shot('pptx-fileOpen-preferences');
  await hit('accept preference',settings+' '+button('确认'));await gone(settings);
  await files('打开演示文稿');await wait(picker,'open a native deck');
  assert(await evaluate(ui(picker+' input[type=checkbox]')+'.checked'));
  await cancel();await gone(picker);
  assert.equal(await activeDocument(),id);assert.equal((await status()).revision,revision);
  await files('打开演示文稿');await choose(second);
  await wait(active(second),'open native deck read-only');
  await wait('.document-reading-controls:not([hidden])','view mode only');
  const opened=await activeDocument();assert.notEqual(opened,id);
  assert.equal((await status()).mode,'read');
  await select(source);await wait(dirty,'original unsaved data');
  await files('打开演示文稿');await choose(second);
  await wait(active(second),'activate existing deck');
  assert.equal(await activeDocument(),opened);
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(tab(second))+').length'),1);
  await select(source);
  await files('新建演示文稿');await save(name);
  await wait(active(name),'open new blank file');
  await wait('.slide-surface:not([hidden])','blank slide');
  const id2=await activeDocument();assert.notEqual(id2,id);
  const native=unzipSync(readFileSync(path(name)));
  assert(native['ppt/slides/slide1.xml']);assert(!native['ppt/slides/slide2.xml']);
  await select(source);await wait(dirty,'retain modified original title');
  await files('从默认模板新建');await save(clone);
  await wait(active(clone),'new deck from default template');
  await wait(shape(6),'editable list from source template');
  assert.equal(sha(path(clone)),sha(path(second)));
  await select(source);await wait(dirty,'restore dirty source');
  await hit('show recent presentations',fileButton);
  const recent=file=>'.pptx-recent-files [data-pptx-recent='+JSON.stringify(path(file))+']';
  await wait(recent(clone),'default template output in Recents');await wait(recent(second),'read-only second deck in Recents');
  await shot('pptx-fileOpen-recent');
  await context.mouseClick(recent(second));
  await wait(active(second),'activate recent presentation');
  assert.equal(await activeDocument(),opened);
  await select(source);
  assert.equal((await status()).revision,revision);assert.equal(sha(path(source)),original);
  await shot('pptx-fileOpen-isolated-documents');
  proof({source,original,revision,docIds:[id,opened,id2]},[name,clone]);passed('U-A11','U-A12','U-A13','U-A20');
}

export const filePrintFixtures=['pptx-42-notes-and-handout-masters.pptx'];
export async function checkPptxFilePrintDesktop(context) {
  const {execFileSync}=await import('node:child_process');
  const {evaluate,ui,hit,valueOf,call,resize,project,savedChecklistSamples,until,shot,passed}=context;
  const {open,wait,status,cancel}=pptxGuideDesktopDriver(context);
  const print='dialog.office-slide-print-preview[open]';
  const paper=print+' .office-slide-print-paper';
  const side=print+' select[aria-label="手动双面打印"]';
  const range=print+' input[aria-label="选择要打印的幻灯片"]';
  const file=filePrintFixtures[0],folder=join(project,'manual-duplex');
  mkdirSync(folder);
  const receipt=[];
  await resize(1820,1040);await open(file);
  const before=await status();
  const preview=async label=>{
    await hit('file',fileButton);await hit(label,menuLabel(label));await wait(side,'manual duplex choices');
  };
  await preview('打印预览');await cancel();
  await until(()=>evaluate('!'+ui(print)),'cancel print preview');
  assert.equal((await status()).revision,before.revision);
  await preview('打印');
  const sheets=()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(paper)+'),e=>Number(e.dataset.printSourceSlide))');
  const titles=['Layout color mapping','Local placeholder position','Master strip hidden','Sunset palette','Local background','Master paper fallback'];
  const target=join(folder,file.replace('.pptx','.pdf'));
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
  try {
    await valueOf(print+' select[aria-label="打印内容"]','slides');
    await valueOf(range,'2-6');
    const hidden=print+' input[aria-label="打印隐藏幻灯片"]';
    if(await evaluate(ui(hidden)+'.checked'))await hit('skip hidden slide',hidden);
    assert.deepEqual(await sheets(),[2,3,5,6]);
    for(const [sides,expected] of [['front',[2,5]],['back',[6,3]]]){
      await valueOf(side,sides);assert.deepEqual(await sheets(),expected);
      await shot('pptx-duplex-'+sides);
      await hit('generate the '+sides+'s PDF',print+' '+button('导出 PDF'));
      await until(()=>existsSync(target)&&readFileSync(target).subarray(-32).includes(Buffer.from('%%EOF')),'print actual PDF',30000);
      const text=JSON.parse(execFileSync('swift',['-e',`
import Foundation
import PDFKit
let d=PDFDocument(url: URL(fileURLWithPath: CommandLine.arguments[1]))!
let pages=(0..<d.pageCount).map { d.page(at: $0)?.string ?? "" }
print(String(decoding:try JSONEncoder().encode(pages),as:UTF8.self))
`,target],{encoding:'utf8'}));
      assert.equal(text.length,2,JSON.stringify(text));
      for(const [index,page] of expected.entries()) assert(text[index].replace(/\s+/gu,' ').includes(titles[page-1]),JSON.stringify(text[index]));
      receipt.push({sides,expected,titles:expected.map(p=>titles[p-1]),sha256:sha(target),size:readFileSync(target).length});
      const {renameSync}=await import('node:fs');
      const label='duplex-'+sides+'.pdf';
      renameSync(target,join(folder,label));
      if(savedChecklistSamples)copyFileSync(join(folder,label),join(savedChecklistSamples,label));
    }
    await valueOf(range,'2');
    assert.deepEqual(await sheets(),[]);
    assert(await evaluate(ui(print+' '+button('打印'))+'.disabled'));
    await hit('close after output',print+' '+button('关闭'));
  } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
  assert.equal((await status()).revision,before.revision);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'duplex.json'),JSON.stringify({file,receipt},null,2));
  passed('U-A17');
}

export async function checkPptxFileHistoryDesktop(context) {
  const {ui,evaluate,until,hit,activeDocument,host,shot,passed,project}=context;
  const {files,path,proof,mark,status,wait,history,painted,edit,choose,select}=await fileDriver(context,'fileHistory');
  const original=sha(path(source));
  const id=await activeDocument();
  await mark();await history('撤销');await until(async()=>!(await status()).dirty,'undo mark');
  await history('重做');await until(async()=>(await status()).dirty,'redo mark');await painted();
  await files('保存');await until(async()=>!(await status()).dirty,'save this revision');
  const revised=sha(path(source));assert.notEqual(revised,original);
  const version=(await status()).version;
  await files('文件版本');
  const dialog='.pptx-file-versions[open]';
  await hit('inspect native prior backup',dialog+' '+button('预览备份'));
  const image=dialog+' .pptx-backup-preview:not([hidden]) img';
  await until(()=>evaluate(ui(image)+'?.naturalWidth===800||'+ui(dialog+' [role=status]')+'?.textContent?.includes("无法")'),'render backup');
  const location=await evaluate(ui(dialog+' .pptx-backup-preview small')+'.textContent');
  assert(location.includes('本地备份目录')&&location.endsWith(host.runtime.store.paths.wordBackups),location);
  const hash=async()=>{
    const png=await evaluate(ui(image)+'.src.split(",")[1]');
    return createHash('sha256').update(Buffer.from(png,'base64')).digest('hex');
  };
  const first=await hash();
  await hit('view next backup page',dialog+' '+button('下一页'));
  await until(async()=>await hash()!==first,'changed preview on backup page 2');
  assert((await evaluate(ui(dialog+' .pptx-backup-preview .pdf-signing-actions')+'.textContent')).includes('2 / 3'));
  const second=await hash();assert.notEqual(second,first);
  await shot('pptx-fileHistory-preview');
  await hit('recover as a distinct copy',dialog+' '+button('恢复备份副本'));
  const copy=source.replace('.pptx','-restored.pptx');
  await hit('write recovered copy',accept);await wait(active(copy),'open restored document');
  assert.equal(sha(path(copy)),original);assert.equal(sha(path(source)),revised);
  assert.equal((await host.runtime.dispatch('document.status',{id})).version,version);
  const clone=await activeDocument();assert.notEqual(clone,id);
  await edit();
  const preview=await host.runtime.dispatch('document.preview',{id:clone,view:'pptx-agent-page',selector:{page:2,width:800}});
  assert.equal(preview.content.metadata.sha256,second);
  await shot('pptx-fileHistory-restored');
  proof({source,original,revised,first,second,directoryVerified:true},[copy]);
  passed('U-A14','U-A19');
}

export async function checkPptxFileTabsDesktop(context) {
  const {ui,evaluate,until,hit,activeDocument,host,shot,passed,project,resize,mouseClick}=context;
  const {files,path,proof,mark,status,wait,gone,choose,select,nextFrame,cancel}=await fileDriver(context,'fileTabs');
  const sourceId=await activeDocument();
  const long='Production handover dashboard and daily inventory comparison December - loading station register.pptx';
  copyFileSync(path(second),path(long));
  await mark();
  await hit('retain page two in the original','.office-nav [data-slide-number="2"]');
  const paper=n=>'.slide-surface[data-document-page="'+n+'"]:not([hidden])';
  await wait(paper(2),'page two');
  const selectShape=paper(2)+' [data-slide-shape]';
  await hit('select a drawing on page two',selectShape);
  const target=selectShape+'.office-active-object';await wait(target,'native selection before switching');
  const selected=await evaluate(ui(target)+'.dataset.slideShape');
  const revision=(await status()).revision;
  await files('打开演示文稿');await choose(long);await wait(active(long),'open long file');
  await wait(fileButton,'mount long PPTX');
  const secondId=await activeDocument();
  await resize(960,810);await nextFrame();
  const title=await evaluate(`(()=>{
    const title=${ui(active(long))},s=title.querySelector('.tab-name');
    return {width:s.clientWidth,actual:s.scrollWidth,overflow:getComputedStyle(s).textOverflow,title:title.title};
  })()`);
  assert(title.actual>title.width&&title.overflow==='ellipsis'&&title.title.endsWith(long),JSON.stringify(title));
  await shot('pptx-fileTabs-clipped');
  await resize(1620,980);await nextFrame();
  const tabCommands=['保存演示文稿副本','输出为 PDF','批量输出图片','文档属性'];
  const selectTabAction=async(name,label)=>{
    await evaluate(`(()=>{
      const t=${ui(tab(name))},r=t.getBoundingClientRect();
      t.dispatchEvent(new MouseEvent('contextmenu',{button:2,bubbles:true,clientX:r.left+15,clientY:r.top+15}));
    })()`);
    await wait('[role=menu] [role=menuitem]','show tab commands');
    const labels=await evaluate('Array.from(document.querySelectorAll("[role=menu] [role=menuitem]"),x=>x.getAttribute("aria-label"))');
    const commands=labels.filter(item=>tabCommands.includes(item));
    if (!label) {
      assert.deepEqual(commands,[]);
      await cancel();
      await gone('[role=menu] [role=menuitem]');
      return commands;
    }
    assert.deepEqual(commands,tabCommands);
    assert(labels.includes(label),JSON.stringify(labels));
    await wait(menuLabel(label),'tab action '+label);await mouseClick(menuLabel(label));
    return commands;
  };
  const order=()=>evaluate('Array.from(document.querySelectorAll("[data-editor-tabs] [data-document-id] button.title"),t=>t.title.split("/").pop())');
  const inactive=await selectTabAction(source);
  assert.equal(await activeDocument(),secondId);
  const activeCommands=await selectTabAction(long,'保存演示文稿副本');
  await wait(input,'copy the active presentation from its tab');
  assert.equal(await evaluate(ui(input)+'.value'),long.replace(/\.pptx$/u,'-副本.pptx'));
  await hit('dismiss the copy without saving',picker+' '+button('关闭'));
  await gone(picker);
  assert.equal(await activeDocument(),secondId);
  await selectTabAction(long,'固定标签');
  await wait('.tab[data-presentation-pinned]','pin second document first');
  assert.deepEqual(await order(),[long,source]);
  await selectTabAction(long,'打开文件位置');
  await wait(picker+' .path-picker-row[data-path='+JSON.stringify(path(long))+']','show containing folder and file');
  await hit('cancel opening another file',picker+' '+button('关闭'));
  await select(source);await wait(paper(2),'remember native page after switching');
  await wait(dirty,'restore native dirty dot');
  assert.equal(await activeDocument(),sourceId);
  assert.equal((await status()).revision,revision);
  await wait(target,'restore native selection after switching');
  const selectedAfter=await evaluate(ui(target)+'.dataset.slideShape');
  assert.equal(selectedAfter,selected);
  await select(long);await selectTabAction(long,'关闭右侧标签');
  const modal='.editor-close-dialog[open]';
  await wait(modal,'dirty sibling prompt');
  assert((await evaluate(ui(modal)+'.textContent')).includes(source));
  await hit('cancel closing a dirty sibling',modal+' '+button('取消'));
  await gone(modal);assert.deepEqual(await order(),[long,source]);
  await shot('pptx-fileTabs-pinned');
  await selectTabAction(long,'取消固定标签');await gone('.tab[data-presentation-pinned]');
  await selectTabAction(long,'关闭右侧标签');await wait(modal,'dirty sibling prompt again');
  await hit('save sibling and close',modal+' '+button('保存并关闭'));await gone(tab(source));
  await files('打开演示文稿');await choose(source);await wait(active(source),'reopen prior page');
  await wait(paper(2),'restore native bookmark on reopen');
  assert.equal((await status()).dirty,false);
  await shot('pptx-fileTabs-reopen');
  proof({source,long,title,sourceId,secondId,selected,selectedAfter,activeCommands,inactive,order:await order()});
  passed('U-A01','U-A02');
}

export async function checkPptxFileCloseDesktop(context) {
  const {execFileSync}=await import('node:child_process');
  const {desktopPid,project,activeDocument,hit,ui,evaluate,until,passed,shot}=context;
  const {wait,status,mark,gone,path,proof}=await fileDriver(context,'fileClose');
  const helper=join(project,'press-command-w');
  execFileSync('swiftc',['scripts/check-pptx-close-macos.swift','-o',helper]);
  const close=()=>assert.equal(execFileSync(helper,[String(desktopPid)],{encoding:'utf8'}).trim(),'Command-W');
  const modal='.editor-close-dialog[open]';
  const original=sha(path(source));
  const id=await activeDocument();
  await mark();
  const before=await status();
  await wait(shape(2)+'.office-active-object','selected title');
  close();await wait(modal,'close dirty native draft via Command-W');
  assert((await evaluate(ui(modal)+'.textContent')).includes(source));
  for(const label of ['取消','保存并关闭','放弃'])await wait(modal+' '+button(label),'close choice '+label);
  await shot('pptx-fileClose-prompt');
  await hit('cancel close',modal+' '+button('取消'));await gone(modal);
  await wait(shape(2)+'.office-active-object','restore selection on cancel');
  assert.equal((await status()).revision,before.revision);
  assert.equal(await activeDocument(),id);
  await wait(dirty,'retain unsaved dot');assert.equal(sha(path(source)),original);
  close();await wait(modal,'prompt again');
  await hit('discard the last test draft',modal+' '+button('放弃'));await gone(tab(source));
  assert.equal(sha(path(source)),original);
  await shot('pptx-fileClose-workspace');
  proof({source,original,revision:before.revision,key:'Command-W',choices:['取消','放弃'],workspaceOpen:true});
  passed('U-A37');
}

const template='comparison-38-identity.potx';
const oldPresentation='comparison-38-legacy-labelled.ppt';
const mislabelled='PPTX under the wrong extension.ppt';
export const fileScopeFixtures=[...fileActionFixtures,template,oldPresentation];
export function preparePptxScopeCopies(project) {
  copyFileSync(join(project,source),join(project,mislabelled));
}

export async function checkPptxScopeDesktop(context) {
  const {hit,ui,evaluate,until,activeDocument,shot,passed,host,mouseClick,call}=context;
  const {files,save,path,proof,mark,status,wait,gone,choose,cancel,select,tab,history,painted}=await fileDriver(context,'scopeAudit');
  const original=sha(path(source)),before=sha(path(template)),id=await activeDocument();
  const ribbon='.document-ribbon:not([hidden]) ';
  const menu='[role=menuitem][aria-label]';
  const labels=selector=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector)+'),n=>n.getAttribute("aria-label"))');
  const commands={};
  const forbidden=/会员|特权|专享|登录|购买|开通|付费|订阅|更多工具目录|安全中心|宏安全|运行宏|开发工具|加载项|开发者工具|卡证识别|证件抠图|抠商品|人像美颜|图片文本修复|截屏工具窗口|在线流程图|PDF 转 (Word|Excel)|\.(?:dps|dpt|ppt|pot|pps)\b/iu;
  const collect=async (key,selector)=>{
    const items=await labels(selector);
    assert(items.length,key);
    assert.deepEqual(items.filter(item=>forbidden.test(item)),[],key);
    commands[key]=items;
  };
  const contextMenu=async (key,selector)=>{
    await evaluate(`(() => {
      const target=${ui(selector)},r=target.getBoundingClientRect();
      target.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:r.left+15,clientY:r.top+15}));
    })()`);
    await wait(menu,key+' context menu');
    await collect(key,menu);
    await cancel();await gone(menu);
  };
  await collect('tabs',ribbon+'[role=tab]');
  for(const name of ['开始','插入','设计','切换','动画','放映','审阅','视图','工具']) {
    await tab(name);
    await collect(name,ribbon+'[data-office-command]');
  }
  await mark();
  const modified=await status();
  const agent=async()=> {
    const result=await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',
      selector:{scope:'text',page:1,shapeId:'2',detail:true}});
    const run=result.content.pptx.paragraphs.items[0].runs.items[0];
    return {text:run.text,italic:run.effective.italic===true,revision:result.document.revision};
  };
  const dirtyRun=await agent();
  assert.deepEqual(dirtyRun,{text:'Editable station table',italic:true,revision:modified.revision});
  assert.equal(await evaluate(ui(ribbon+button('斜体'))+'.getAttribute("aria-pressed")'),'true');
  await contextMenu('title',shape(2));
  await hit('expand the File menu',fileButton);
  await wait(menuLabel('新建演示文稿'),'File menu');
  await collect('file',menu);
  await cancel();await gone(menu);
  const inline=ribbon+'.office-command-inline';
  for(const name of ['导出当前幻灯片图像','会员专享','External 加载项','运行宏','人像美颜','图片文本修复','开发工具','图片转 Word','PDF 转 Excel','独立截图工具']) {
    await mouseClick(inline);
    await call('Input.insertText',{text:name});
    if(name==='导出当前幻灯片图像')await wait('.office-command-result[aria-label="'+name+'"]','native local command');
    const matches=await labels('.office-command-result');
    if(name!=='导出当前幻灯片图像')assert(!matches.includes(name));
    commands['search-'+name]=matches;
    await cancel();
  }
  await shot('pptx-scopeAudit-command-search');
  assert.equal((await status()).revision,modified.revision);
  const copy='保存演示文稿副本';
  await files(copy);
  for(const suffix of ['dps','dpt','ppt','pot','pps']) {
    const name='unsupported.'+suffix;
    await save(name);
    await wait(picker+' .path-picker-error:not([hidden])','decline '+suffix);
    assert(!existsSync(path(name)));
  }
  await cancel();await gone(picker);
  const name='From local template.pptx';
  await files('从本地模板新建');await choose(template);
  await wait(input,'blank template target');
  await context.valueOf(input,name);
  await cancel();await gone(picker);
  assert(!existsSync(path(name)));assert.equal(await activeDocument(),id);
  assert.deepEqual(await agent(),dirtyRun);
  await files('从本地模板新建');await choose(template);await save(name);
  await wait(active(name),'open actual derivative');
  await wait(shape(2),'title on theme');
  const created=await activeDocument();
  assert.notEqual(created,id);
  const inventory=async id=>(await host.runtime.dispatch('document.preview',{id,view:'presentation-package',section:'overview'})).content.rows[0].detail;
  const newIdentity=await inventory(created);
  assert.equal(newIdentity.identity,'pptx');
  assert.equal(newIdentity.mismatch,undefined);
  assert.equal(sha(path(template)),before);
  const native=unzipSync(readFileSync(path(template))),fresh=unzipSync(readFileSync(path(name)));
  const same=Object.keys(native).filter(key=>key!=='[Content_Types].xml'&&!key.endsWith('/'));
  for(const key of same)assert.deepEqual(fresh[key],native[key],key);
  assert(same.some(p=>p.includes('slideMasters/')) && same.some(p=>p.includes('theme/')));
  assert.match(Buffer.from(fresh['[Content_Types].xml']).toString(),/presentationml\.presentation\.main\+xml/u);
  assert.match(Buffer.from(native['[Content_Types].xml']).toString(),/presentationml\.template\.main\+xml/u);
  await shot('pptx-scopeAudit-potx-copy');
  await select(source);
  assert.deepEqual(await agent(),dirtyRun);
  await history('撤销');await until(async()=>!(await agent()).italic,'Agent sees undo of native edit');await painted();
  await history('重做');await until(async()=>(await agent()).italic,'Agent sees redo of native edit');await painted();
  assert.equal(sha(path(source)),original);
  const blocked=[];
  await context.toggleMax(false);
  for(const [file,notice] of [[oldPresentation,'旧版 PowerPoint 二进制格式'],[mislabelled,'扩展名 .ppt 与 Office Open XML 封装不符']]) {
    const previous=sha(path(file));
    await hit('open '+file,'.file-row[aria-label='+JSON.stringify(file)+']');
    await until(()=>evaluate(ui('#notice')+'?.textContent.includes('+JSON.stringify(notice)+')'),notice);
    assert.equal(sha(path(file)),previous);
    await shot('pptx-scopeAudit-'+(blocked.length?'renamed':'binary'));
    blocked.push({file,notice,sha256:previous});
  }
  assert.equal(sha(path(source)),original);
  proof({source,original,before,dirtyRun,commands,parts:same,identity:newIdentity.identity,blocked},[name]);
  passed('X14 X15 X16 X17 X18 X19 X20 X24 scoped commands, legacy diagnostics and native templates');
}
