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
import { profile, tab } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {readFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {spawn} from 'node:child_process';
import {once} from 'node:events';
import {createInterface} from 'node:readline';
import {action,doubleClick,owner,page,reader,stage,tool} from './check-pdf-core-metrics-desktop.mjs';
import {gesture,historyStep,key,theme} from './check-pdf-local-desktop.mjs';
const file='pdf-ui-overlap-routing-20261210.pdf';
export const fixtures=[file];
const pane='.document-body.pdf-document';
const caption='.pdf-page-status';
const widget=n=>stage(n)+' .pdf-page-widget input[aria-label="'+(n===1?'Overlapping text field':'Second page field')+'"]';
const corner='.pdf-widget-transform [data-pdf-image-corner="1,1"]';
async function run(ctx,compact) {
  const {hit,evaluate,call,ui,until,resize,host,openOffice,activeDocument,project,savedChecklistSamples}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  const path=join(project,file),original=readFileSync(path);
  await resize(1460,980);
  await owner(ctx);
  await openOffice(file,page(1));
  await checkSize();
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const field=async()=> (await host.runtime.dispatch('document.preview',{id,page:1})).content.formFields.find(f=>f.name==='overlap');
  const rect=async()=> (await field()).widgets[0].rect;
  const data=async scope=>(await tool(ctx,'document_read',{id,pdf:{scope,page:1}})).content;
  const text=async words=>assert.ok((await data('text')).items.some(item=>item.text===words));
  const at=async(x=94,y=235)=>until(()=>evaluate(`(()=>{
    const s=${ui(stage(1))},b=s?.getBoundingClientRect();if(!b?.width||!s.querySelector('canvas.pdf-page'))return;
    const p={x:b.left+b.width*${x}/510,y:b.top+b.height*(1-${y}/380)};
    if(s.contains(document.elementFromPoint(p.x,p.y)))return p;
  })()`),'visible physical point '+x+' '+y);
  const onPage=n=>until(()=>evaluate(ui(caption)+'?.textContent.startsWith("'+n+' / 2") && !!'+ui(page(n))),'page '+n);
  const mode=kind=>until(()=>evaluate(ui(pane)+'?.dataset.pdfTool==="'+kind+'"'),'mode '+kind);
  const settle=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const focus=selector=>until(()=>evaluate('document.activeElement==='+ui(selector)),'focus '+selector);
  const picked=caption=>until(()=>evaluate(ui('.pdf-selection-status')+'?.textContent==="'+caption+'"'),'select '+caption);
  const originalFields=await field();
  const bounds=await rect();
  await hit('fit page',reader+' '+action('适应整页'));
  await settle();
  const query=reader+' input[type=search]';
  await evaluate(ui(query)+'.focus()');
  await call('Input.insertText',{text:'Same place'});
  await key(ctx,'Enter',13);
  await until(()=>evaluate('!!'+ui('.pdf-active-search i')),'active search');
  await record('search-match',await at());
  await evaluate(ui(query)+'.focus()');
  await evaluate(`(()=>{const q=${ui(query)};window.pdfKeyEvents=[];for(const e of ['keydown','keyup']) q.addEventListener(e,x=>queueMicrotask(()=>window.pdfKeyEvents.push([x.key,x.defaultPrevented,x.metaKey,q.selectionStart,q.selectionEnd,q.value,x.isTrusted])))})()`);
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'a',code:'KeyA',windowsVirtualKeyCode:65,modifiers:process.platform==='darwin'?4:2,...(type==='keyDown'?{commands:['selectAll']}:{})});
  const selected=await evaluate(`(()=>{const q=${ui(query)};return q.value.slice(q.selectionStart,q.selectionEnd)})()`);
  assert.equal(selected,'Same place',JSON.stringify(await evaluate('window.pdfKeyEvents')));
  await record('search-selected',undefined,{selected});
  await key(ctx,'Delete',46);
  await until(()=>evaluate(ui(query)+'.value==="" && !'+ui('.pdf-active-search i')),'clear just the query');
  await text('Same place');
  assert.equal((await status()).cursor,0);
  await record('search-cleared',await at());
  await hit('close pinned results',action('关闭查找结果'));
  await settle();
  const link=await at();
  await record('link-before',link);
  await gesture(ctx,link);
  await onPage(2);
  await record('link-after',link);
  await hit('return to location',action('返回上一位置')+':enabled');
  await onPage(1);
  await settle();
  const back=await at();
  assert.ok(Math.abs(back.y-link.y)<2 && Math.abs(back.x-link.x)<2,JSON.stringify({link,back}));
  await record('link-back',back);
  await hit('edit','button.document-mode[aria-label="编辑"]');
  await hit('content',tab('编辑'));
  await mode('content');
  await settle();
  const location=await at();
  const input='.pdf-inline-text-input';
  await record('inline-before',location);
  await doubleClick(ctx,location);
  await focus(input);
  await onPage(1);
  const state=()=>evaluate(`(()=>{const input=${ui(input)};return {value:input.value,start:input.selectionStart,end:input.selectionEnd}})()`);
  const initial=await state();
  assert.equal(initial.value,'Same place');
  await key(ctx,'ArrowRight',39);
  const right=await state();
  await key(ctx,'ArrowLeft',37);
  const left=await state();
  assert.equal(left.start,right.start-1);
  await record('inline-caret',location,{initial,right,left});
  await key(ctx,'Escape',27);
  await until(()=>evaluate('!'+ui(input)),'cancel editing');
  await record('inline-closed',location);
  await hit('form',tab('填写并签名'));
  await hit('fill','.document-ribbon '+action('填写字段'));
  await mode('fill');
  await settle();
  const pos=await at();
  await record('fill-ready',pos,{field:originalFields});
  await gesture(ctx,pos);
  await focus(widget(1));
  await onPage(1);
  assert.equal(await evaluate(ui(widget(1))+'.value'),'Original');
  await record('fill-first',pos);
  await key(ctx,'Tab',9);
  await focus(widget(2));
  assert.equal(await evaluate(ui(widget(2))+'.value'),'Next value');
  await onPage(2);
  await record('fill-next');
  await key(ctx,'Tab',9,8);
  await focus(widget(1));
  await onPage(1);
  await hit('design','.document-ribbon '+action('设计字段'));
  await mode('form');
  await settle();
  const edge=await at(65,222);
  await gesture(ctx,edge);
  await picked('表单字段');
  await until(()=>evaluate('document.querySelectorAll(".pdf-widget-transform button").length===8'),'8 resize handles');
  const handles=await evaluate(`[...document.querySelectorAll(".pdf-widget-transform button")].map(button=>{
    const {x,y,width,height}=button.getBoundingClientRect();
    const target=document.elementFromPoint(x+width/2,y+height/2);
    return {x,y,width,height,handle:button.dataset.pdfImageCorner,actual:target?.dataset.pdfImageCorner??target?.className};
  })`);
  await record('design-ready',edge,{bounds,handles});
  assert.ok(handles.every(g=>g.actual===g.handle),JSON.stringify(handles));
  const grip=await until(()=>evaluate(`(()=>{
    const button=${ui(corner)},b=button?.getBoundingClientRect();if(!b?.width)return;
    const x=b.x+b.width/2,y=b.y+b.height/2;if(button.contains(document.elementFromPoint(x,y)))return {x,y};
  })()`),'physical top right grip');
  const mouse=(type,point)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  await mouse('mousePressed',grip);
  const move={x:grip.x+21,y:grip.y-14};
  await mouse('mouseMoved',move);
  await until(()=>evaluate('!!'+ui('.pdf-widget-transform[data-pdf-image-dragging]')),'captured resize');
  await record('design-drag',move);
  await key(ctx,'Escape',27);
  await mouse('mouseReleased',move);
  await until(()=>evaluate('!'+ui('.pdf-widget-transform[data-pdf-image-dragging]')),'cancelled geometry');
  assert.deepEqual(await rect(),bounds);
  await onPage(1);
  assert.equal((await status()).cursor,0);
  await record('design-restored',move,{bounds});
  await key(ctx,'ArrowRight',39);
  await until(async()=> (await status()).cursor===1,'arrow moves selected Widget');
  const moved=await rect();
  assert.deepEqual(moved,bounds.map((x,i)=>x+(i%2?0:1)));
  await record('design-moved',edge,{moved});
  await historyStep(ctx,'撤销',0);
  assert.deepEqual(await rect(),bounds);
  await historyStep(ctx,'重做',1);
  assert.deepEqual(await rect(),moved);
  assert.deepEqual(readFileSync(path),original);
  await ctx.saveDocument();
  copyFileSync(path,join(savedChecklistSamples,'moved.pdf'));
  await ctx.reopenSavedOffice(file,page(1));
  const reopened=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  assert.deepEqual(reopened.formFields.find(row=>row.name==='overlap').widgets[0].rect,moved);
  await record('design-reopened',undefined,{moved});
}
export const wide=ctx=>run(ctx,false);
export const compact=ctx=>run(ctx,true);

const review='pdf-18-annotation-review-and-measurement.pdf';
export const clipboardFixtures=[file,review];
async function clipboard(ctx,compact) {
  const {openOffice,resize,evaluate,ui,call,hit,until,host,activeDocument,project}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  await resize(1460,980);
  await owner(ctx);
  await openOffice(file,page(1));
  await checkSize();
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const original=readFileSync(join(project,file));
  await hit('fit page',reader+' '+action('适应整页'));
  const points=await until(()=>evaluate(`(()=>{
    const s=[...document.querySelectorAll('${stage(1)} .pdf-text span')].find(n=>n.textContent==='Same place');
    if(!s)return;
    const at=i=>{
      const r=document.createRange();r.setStart(s.firstChild,i);r.setEnd(s.firstChild,i+1);
      const b=r.getBoundingClientRect();const x=b.left+b.width*.15,y=b.top+b.height*.5;
      if(document.elementFromPoint(x,y)?.closest('[data-pdf-link]'))return {x,y};
    };
    const from=at(0),to=at(4);
    if(from&&to)return {from,to};
  })()`),'native text immediately behind the link');
  const mouse=(type,p)=>call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1});
  const source=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true})).content.pages[0];
  const stack=await evaluate(`document.elementsFromPoint(${points.from.x},${points.from.y}).filter(e=>e.matches('.pdf-text span')).map(e=>[e.textContent,e.dataset.pdfSearchRun])`);
  await record('link-selection-before',points.from,{points,stack,runs:source.textItems});
  await mouse('mousePressed',points.from);
  await mouse('mouseMoved',points.to);
  await until(()=>evaluate('getSelection().toString().length>0'),'selected while pointer held');
  await record('link-selection-drag',points.to);
  await mouse('mouseReleased',points.to);
  const selected=await evaluate('getSelection().toString()');
  assert.equal(selected,'Same');
  assert.match(await evaluate(ui(caption)+'.textContent'),/^1 \/ 2/u);
  const send=async(key,command)=>{
    const info={key,code:'Key'+key.toUpperCase(),windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0),modifiers:4};
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,...info,...(type==='keyDown'?{commands:[command]}:{})});
  };
  assert.ok(process.env.MOKREW_PDF_MACOS_IME_HELPER,'requires the scoped pasteboard helper');
  const witness=spawn(process.env.MOKREW_PDF_MACOS_IME_HELPER,['--test-clipboard',selected],{stdio:['pipe','pipe','inherit']});
  const done=once(witness,'close'),lines=createInterface({input:witness.stdout})[Symbol.asyncIterator]();
  try {
    assert.equal((await lines.next()).value,'ready clipboard');
    await send('c','copy');
    witness.stdin.write(selected+'\n');
    assert.equal((await lines.next()).value,'matched clipboard');
    await record('link-selection-release',points.to,{copied:selected});
    assert.equal((await status()).cursor,0);
    assert.deepEqual(readFileSync(join(project,file)),original);
    await ctx.toggleMax(false);
    await openOffice(review,page(1));
    await checkSize();
    const bytes=readFileSync(join(project,review));
    const {contents,target,rows,before}=await replyFocus(ctx,record);
    await evaluate(ui(contents)+'.addEventListener("paste",event=>window.pdfReplyPaste=[event.isTrusted,event.clipboardData.getData("text/plain")],{once:true})');
    await send('v','paste');
    assert.deepEqual(await evaluate('window.pdfReplyPaste'),[true,selected]);
    assert.equal(await evaluate(ui(contents)+'.value'),selected);
    assert.deepEqual(await rows(),before);
    assert.equal((await status()).cursor,0);
    await record('reply-paste',target,{pasted:selected});
    await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(contents)),'dismiss draft');
    assert.equal(await evaluate('document.querySelectorAll(".pdf-review-row").length'),4);
    assert.deepEqual(await rows(),before);
    assert.deepEqual(readFileSync(join(project,review)),bytes);
    assert.equal((await status()).cursor,0);
    await record('reply-cancelled',target,{count:before.length});
  }finally{
    witness.stdin.end('stop\n');
    assert.equal((await done)[0],0,'restore the native clipboard');
  }
}
export const copyWide=ctx=>clipboard(ctx,false);
export const copyCompact=ctx=>clipboard(ctx,true);

async function comments(ctx,compact) {
  const {openOffice,resize,evaluate,ui,call,hit,until,host,activeDocument,project,savedChecklistSamples}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  await resize(1460,980);
  await owner(ctx);
  await openOffice(file,page(1));
  await checkSize();
  const source=join(project,file),original=readFileSync(source);
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const inspect=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    const {textItems,annotations}=content.pages[0];
    return {text:textItems.map(t=>t.text),layers:annotations.map(a=>[a.id,a.subtype,a.rect,a.contents]),
      fields:content.formFields.map(f=>[f.name,f.value,f.widgets.map(w=>w.rect)])};
  };
  const active=async()=> (await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope:'text',page:1}})).content.items.map(t=>t.text);
  const point=async(x,y)=>until(()=>evaluate(`(()=>{
    const p=${ui(stage(1))},r=p?.getBoundingClientRect();
    if(!r?.width)return;
    const x=r.x+r.width*${x}/510,y=r.y+r.height*(1-${y}/380);
    return p.contains(document.elementFromPoint(x,y))?{x,y}:null;
  })()`),'overlap on page one');
  await hit('fit page',reader+' '+action('适应整页'));
  await hit('edit','button.document-mode[aria-label="编辑"]');
  await hit('comment',tab('批注'));
  await until(()=>evaluate(ui(pane)+'.dataset.pdfTool==="annotation"'),'review active');
  const before=await inspect();
  const square=before.layers.find(a=>a[1]==='Square');
  assert.ok(square);
  const [left,bottom,,top]=square[2];
  const corner=await point(left+.3,(bottom+top)/2);
  await record('comment-before',corner,{before});
  await gesture(ctx,corner);
  const selected=await until(()=>evaluate(ui('.pdf-selected-annotation')+'?.dataset.annotationId'),'square selected');
  assert.equal(selected,square[0]);
  assert.equal(await evaluate('document.activeElement==='+ui(pane)),true);
  await record('comment-picked',corner,{selected});
  await key(ctx,'Delete',46);
  await until(async()=> (await status()).cursor===1,'one deletion');
  const deleted={...before,layers:before.layers.filter(a=>a[0]!==selected)};
  assert.deepEqual(await inspect(),deleted);
  await record('comment-deleted',corner,{deleted});
  await historyStep(ctx,'撤销',0);
  assert.deepEqual(await inspect(),before);
  await record('comment-undone',corner);
  await historyStep(ctx,'重做',1);
  assert.deepEqual(await inspect(),deleted);
  await record('comment-redone',corner);
  await hit('edit original text',tab('编辑'));
  await until(()=>evaluate('!!'+ui(stage(1)+' [data-pdf-inline-text-target]')),'mounted native targets');
  const text=await point(94,235);
  await doubleClick(ctx,text);
  const input='.pdf-inline-text-input';
  await until(()=>evaluate('document.activeElement==='+ui(input)),'native text focus');
  assert.equal(await evaluate(ui(input)+'.value'),'Same place');
  const preEdit=await status();
  await evaluate(ui(input)+'.setSelectionRange(1,2)');
  await call('Input.insertText',{text:'o'});
  await until(()=>evaluate('!!'+ui('.pdf-inline-page-preview')),'private preview');
  assert.deepEqual(await status(),preEdit);
  assert.ok((await active()).includes('Same place'));
  await record('form-before',text,{draft:await evaluate(ui(input)+'.value')});
  await hit('switch to form',tab('填写并签名'));
  await until(()=>evaluate('["form","fill"].includes('+ui(pane)+'.dataset.pdfTool) && !'+ui(input)),'switch to forms');
  const edited=await status();
  assert.equal(edited.revision,preEdit.revision+1);
  assert.equal(edited.cursor,2);
  assert.equal(edited.dirty,true);
  assert.ok((await active()).includes('Some place'));
  const after={...deleted,text:deleted.text.map(t=>t==='Same place'?'Some place':t)};
  assert.deepEqual(await inspect(),after);
  await record('form-open',text,{preEdit,edited});
  await historyStep(ctx,'撤销',1);
  assert.deepEqual(await inspect(),deleted);
  await record('form-undone',text);
  await historyStep(ctx,'重做',2);
  assert.deepEqual(await inspect(),after);
  await record('form-redone',text);
  assert.deepEqual(readFileSync(source),original);
  await ctx.saveDocument();
  copyFileSync(source,join(savedChecklistSamples,'overlap.pdf'));
  await ctx.reopenSavedOffice(file,page(1));
  assert.deepEqual(await inspect(),after);
  assert.ok((await active()).includes('Some place'));
  await record('overlap-reopened',undefined,{after});
}
export const commentsWide=ctx=>comments(ctx,false);
export const commentsCompact=ctx=>comments(ctx,true);

async function replyFocus(ctx,record) {
    const {hit,evaluate,ui,until,host,activeDocument}=ctx;
    await hit('edit','button.document-mode[aria-label="编辑"]');
    await hit('comment',tab('批注'));
    await hit('review list','.document-ribbon '+action('批注列表'));
    const card='.pdf-review-row[aria-label="Review lift clearance"]';
    const reply='.pdf-review-list .pdf-card-reply';
    const contents='dialog.pdf-review-reply[open] textarea';
    const rows=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:2})).content.annotationIndex;
    const before=await rows();
    await hit('second page card',card);
    const locate=()=>until(()=>evaluate(`new Promise(resolve=>{
      const e=${ui(reply)};if(!e)return resolve(null);
      e.scrollIntoView({block:'center'});
      const b=e.getBoundingClientRect(),x=b.x+b.width/2,y=b.y+b.height/2;
      requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(
        e.isConnected && e.contains(document.elementFromPoint(x,y)) ? {x,y}:null
      )));
    })`),'visible reply action');
    await until(()=>evaluate('!!'+ui(page(2))+' && !!'+ui(reply)),'render the second page and reply card');
    const target=await locate();
    await record('reply-before',target,{count:before.length});
    const clicked=await locate();
    await doubleClick(ctx,clicked);
    await until(()=>evaluate('!!'+ui(contents)),'reply modal');
    await record('reply-focus',clicked,{focus:await evaluate('document.activeElement.tagName')});
    assert.equal(await evaluate('document.activeElement==='+ui(contents)),true,'reply editor');
    assert.equal(await evaluate('document.querySelectorAll("dialog.pdf-review-reply[open]").length'),1);

    return {contents,target,rows,before};
}
async function focusOnly(ctx,compact) {
  await ctx.resize(1460,980);await owner(ctx);await ctx.openOffice(review,page(1));
  const {checkSize,record}=profile(ctx,compact);
  await checkSize();
  const {contents,rows,before}=await replyFocus(ctx,record);
  await key(ctx,'Escape',27);
  await ctx.until(()=>ctx.evaluate('!'+ctx.ui(contents)),'close reply without writing');
  assert.deepEqual(await rows(),before);
  await record('reply-focus-end');
}
export const replyWide=ctx=>focusOnly(ctx,false);
export const replyCompact=ctx=>focusOnly(ctx,true);
