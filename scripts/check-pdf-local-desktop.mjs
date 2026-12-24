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
import { testQpdf } from './document-check.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,existsSync,mkdirSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {spawn,execFileSync} from 'node:child_process';
import {once} from 'node:events';
import {createInterface} from 'node:readline';
import {action,doubleClick,editReady,owner,page,stage,tool} from './check-pdf-core-metrics-desktop.mjs';

const A='pdf-ui-visual-native-backgrounds-20261210.pdf';
const E='pdf-09-page-organization.pdf';
const H='pdf-ui-overlap-routing-20261210.pdf';
const C='pdf-18-annotation-review-and-measurement.pdf';
export const pdfLocalTextFixtures=[A];
const bar='.pdf-context:not([hidden]) ';
const input='.pdf-inline-text-input';
const selector='[data-pdf-inline-text-target]';
const tab=name=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(name)+']';
const history=name=>'.office-quick-actions '+action(name)+':enabled';
const cursor=async ctx=>(await ctx.host.runtime.dispatch('document.status',{id:await ctx.activeDocument()})).cursor;
const read=async(ctx,n=1)=>(await tool(ctx,'document_read',{id:await ctx.activeDocument(),pdf:{scope:'text',page:n,order:'drawing'}})).content.items;
const preview=async(ctx,n=1)=>(await ctx.host.runtime.dispatch('document.preview',{id:await ctx.activeDocument(),page:n,textHitGeometry:true})).content;
async function key({call},key,windowsVirtualKeyCode,modifiers=0) {
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode,modifiers});
}
async function glyph({until,evaluate},needle,offset=0,query=selector) {
  return until(()=>evaluate(`(()=>{
    const span=[...document.querySelectorAll(${JSON.stringify(query)})].find(s=>s.textContent===${JSON.stringify(needle)} && s.offsetWidth);
    if(!span?.firstChild)return;
    const r=document.createRange();
    r.setStart(span.firstChild,${offset});r.setEnd(span.firstChild,${offset+1});
    const b=r.getBoundingClientRect(),x=b.left+b.width*.36,y=b.top+b.height*.52;
    if(span.contains(document.elementFromPoint(x,y)))return {x,y};
  })()`),'target '+needle+'['+offset+']');
}
async function openText(ctx,name,offset=0){
  await doubleClick(ctx,await glyph(ctx,name,offset));
  await ctx.until(()=>ctx.evaluate('document.activeElement==='+ctx.ui(input)),'focus the page editor');
}
async function theme({hit,until,evaluate},light) {
  await hit('desktop settings','#activity [data-rail-view="account"]');
  await hit('preferences','.management-home '+action('设置'));
  await hit('appearance','.settings-tabs '+action('常规'));
  await hit('change theme','.theme-options '+action(light?'浅色':'深色'));
  await hit('apply theme','.management-footer .primary-button');
  await until(()=>evaluate('document.documentElement.dataset.theme==='+JSON.stringify(light?'light':'dark')),'apply theme');
  await hit('close management','.management-header '+action('关闭管理中心'));
}
async function saveCopy(ctx,file,name){
  await ctx.saveDocument();
  copyFileSync(join(ctx.project,file),join(ctx.savedChecklistSamples,name+'.pdf'));
  await ctx.reopenSavedOffice(file,page(1));
}
async function replaceWord(ctx,keep) {
  const {shot,call,ui,evaluate,hit,until,project}=ctx;
  const label=keep?'keep':'flow';
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A));
  const before=await read(ctx);
  const italic=items=>items.find(r=>r.text==='Italic');
  const red=items=>items.find(r=>r.text.startsWith('RED'));
  assert.ok(Math.abs(italic(before).x-171.573)<.01);
  const choose=async fixed=>{
    const select=bar+'select[aria-label="文字排法"]';
    await ctx.valueOf(select,fixed?'preserve-position':'inline');
    await until(()=>evaluate(ui(select)+'.value==='+JSON.stringify(fixed?'preserve-position':'inline')),'choose '+label);
    await evaluate(ui(input)+'.focus({preventScroll:true})');
  };
  async function prepare() {
    await openText(ctx,'BOLD ',1);
    assert.equal(await evaluate(ui(input)+'.value'),'Plain BOLD Italic');
    await evaluate(ui(input)+'.setSelectionRange(6,10)');
    await until(()=>evaluate(ui('.pdf-context-range')+'.textContent.includes("«BOLD»")'),'indicate only the edited range');
    assert.match(await evaluate(ui('.pdf-context-range')+'.textContent'),/跟随移动.*Italic.*Helvetica.*23 pt.*#A3211A/u);
  }
  await prepare();
  if(keep) {
    await choose(true);
    await call('Input.insertText',{text:'BOLD PLUS'});
    const message=await until(()=>evaluate(ui('.pdf-inline-text-error')+'?.textContent || ('+ui('.pdf-inline-page-preview')+' && "unexpected preview")'),'report the native position conflict');
    console.log('conflict',message);
    assert.match(message,/缩短/u);
    assert.match(await evaluate(ui('.pdf-inline-text-error')+'.textContent'),/行内续排/u);
    assert.equal(await cursor(ctx),0);
    await shot('pdf-L038-conflict');
    await hit('discard the conflicting text',bar+action('放弃改字'));
    assert.deepEqual(await read(ctx),before);
    await prepare();
    await choose(true);
  } else {
    await choose(true);
    await choose(false);
  }
  await evaluate(ui(input)+'.setSelectionRange(6,10)');
  await shot('pdf-L035-'+label);
  await call('Input.insertText',{text:'RED'});
  await until(()=>evaluate('Boolean('+ui('.pdf-inline-page-preview')+')'),'AST draft of RED');
  assert.equal(await evaluate(ui(input)+'.value'),'Plain RED Italic');
  assert.equal(await cursor(ctx),0);
  await shot('pdf-red-'+label+'-preview');
  await hit('apply edited range',bar+action('应用改字')+':enabled');
  await until(async()=>await cursor(ctx)===1,'one AST change');
  const after=await read(ctx);
  const check=async(items)=>{
    console.log(label,JSON.stringify(items.map(({text,x,y,fontSize})=>[text,x,y,fontSize])));
    assert.equal(items.map(r=>r.text).join(''),before.map(r=>r.text).join('').replace('BOLD','RED'));
    assert.ok(Math.abs(italic(items).x-(keep?171.573:154.967))<.01);
    assert.equal(italic(items).y,264);
    assert.equal(red(items).fontSize,23);
    const page=(await preview(ctx)).pages[0];
    const r=red(page.textItems);
    assert.equal(r.editorAppearance.bold,true);
    assert.equal(r.editorAppearance.color.map(v=>Math.round(255*v).toString(16).padStart(2,'0')).join(''),'a3211a');
  };
  await check(after);
  for (const [name,n] of [['撤销',0],['重做',1]]) {
    await hit(name,history(name));
    await until(async()=>await cursor(ctx)===n,'history '+name);
    assert.deepEqual((await read(ctx)).map(r=>[r.text,r.x,r.y]),(n?after:before).map(r=>[r.text,r.x,r.y]));
  }
  assert.deepEqual(readFileSync(join(project,A)),original);
  await saveCopy(ctx,A,'pdf-red-'+label);
  await check(await read(ctx));
  await hit('re-enter native editing after reopening','button.document-mode[aria-label="编辑"]');
  await hit('show text tools after reopening',tab('编辑'));
  await openText(ctx,'Italic',2);
  assert.match(await evaluate(ui(input)+'.value'),/Italic/u);
  assert.match(await evaluate(ui('.pdf-context-range')+'.textContent'),/Times.*17 pt/u);
  await shot('pdf-red-'+label+'-reopened');
}
export const checkPdfLocalKeepDesktop=ctx=>replaceWord(ctx,true);
export const checkPdfLocalFlowDesktop=ctx=>replaceWord(ctx,false);
const B='pdf-01-operations-report.pdf';
export const pdfLocalSearchFixtures=[E];
export const pdfLocalHitsFixtures=[B];
const panel='.pdf-results:not([hidden]) ';
const row=i=>panel+'.pdf-result-row[data-match="'+i+'"]';
const queryField=panel+'input[type=search]';
const status='.pdf-page-status';
const hits='.pdf-find-count';
async function search(ctx,query,n){
  const {call,evaluate,ui,until}=ctx;
    await evaluate(ui('.pdf-document')+'.focus({preventScroll:true})');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'f',code:'KeyF',windowsVirtualKeyCode:70,modifiers:process.platform==='darwin'?4:2});
  console.log('cmd-f',await evaluate('[document.activeElement.outerHTML.slice(0,160),document.querySelector(".pdf-results")?.hidden]'));
  await until(()=>evaluate('document.activeElement==='+ui(queryField)),'open docked PDF search');
  await call('Input.insertText',{text:query});
  await key(ctx,'Enter',13);
  await until(()=>evaluate(ui(hits)+'?.textContent==="1 / '+n+'" && Boolean('+ui(row(1)+'[aria-current]')+')'),'first of '+n+' search hits');
}
async function checkHit(ctx,i,p,label,n,word){
  const {evaluate,ui,until}=ctx;
  await until(()=>evaluate(`Boolean(${ui(row(i)+'[aria-current][data-page="'+p+'"]')}) &&
    ${ui(hits)}?.textContent==="${i} / ${n}" &&
    ${ui(status)}?.textContent.includes(${JSON.stringify(label)}) &&
    Boolean(${ui(stage(p)+' .pdf-active-search i')}) &&
    getSelection().toString().toLowerCase()===${JSON.stringify(word)}`),'synchronize match '+i+' on page '+p);
  const excerpt=await evaluate(ui(row(i))+'.textContent');
  console.log('Search',i,p,label,excerpt);
  return excerpt;
}
export async function checkPdfLocalHitsDesktop(ctx) {
  const {openOffice,hit,resize,shot,evaluate,ui,project,until}=ctx;
  const before=readFileSync(join(project,B));
  await resize(1450,930);
  await openOffice(B,page(1));
  await search(ctx,'RECORD',10);
  const values=await evaluate(`Array.from(document.querySelectorAll('.pdf-result-row[data-page="3"]'),b=>[b.dataset.match,b.innerText])`);
  assert.deepEqual(values.map(v=>v[0]),['3','4']);
  assert.notEqual(values[0][1],values[1][1]);
  await hit('select record number four directly',row(4));
  await checkHit(ctx,4,3,'3 / 10',10,'record');
  await shot('pdf-L020-record-on-page-three');
  await hit('toggle whole word',panel+action('全词匹配'));
  await until(()=>evaluate(ui(panel+action('全词匹配'))+'.getAttribute("aria-pressed")==="true" && '+ui(hits)+'.textContent==="1 / 10"'),'repeat using whole words');
  await hit('clear matches in the pane',panel+action('清空查询'));
  assert.equal(await evaluate('document.querySelectorAll(".pdf-result-row,.pdf-active-search,.pdf-find-navigation:not([hidden])").length'),0);
  assert.deepEqual(readFileSync(join(project,B)),before);
}
export async function checkPdfLocalSearchDesktop(ctx) {
  const {openOffice,hit,resize,shot,evaluate,ui,until,project,valueOf}=ctx;
  const before=readFileSync(join(project,E));
  await resize(1510,930);
  await owner(ctx);
  await openOffice(E,page(1));
  const top='.document-reading-controls ';
  const field=top+'input[type=number]';
  if(await evaluate(ui('.office-nav')+'.hidden')) await hit('show physical thumbnails',top+action('缩略图'));
  const verify=async(n,label)=>{
    console.log('pager',await evaluate(`[${ui(status)}?.textContent,${ui(field)}?.value,${ui(top+'[data-pdf-page-label]')}?.textContent,document.querySelector('[data-office-pdf-page][aria-current=page]')?.textContent]`));
    await until(()=>evaluate(`${ui(status)}?.textContent==="${n} / 6 · ${label}" &&
      ${ui(field)}?.value==="${n}" && ${ui(top+'[data-pdf-page-label]')}?.textContent==="${label}" &&
      Boolean(${ui('[data-office-pdf-page="'+n+'"][aria-current=page]')})`),'show physical page and label '+label);
    await shot('pdf-L009-'+n);
  };
  await valueOf(field,'2');
  await verify(2,'ii');
  await valueOf(field,'3');
  await verify(3,'DIVIDER');
  await hit('go home from physical page 3',top+action('首页'));
  await verify(1,'i');
  for(const name of ['首页','上一页'])assert.equal(await evaluate(ui(top+action(name))+'.disabled'),true);
  await shot('pdf-U01-018-first');
  await valueOf(field,'3');await verify(3,'DIVIDER');
  if(ctx.visualWidth===416){
    // Keep the final page taller than the viewport so its top can be placed
    // below the leading part of page five on a narrow pane.
    await valueOf(top+'input[data-zoom]','125%');
    await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="125%"'),'prepare a scrollable last sheet');
  }
  await hit('jump to the final page',top+action('末页'));
  await verify(6,'CAL-10');
  const boundary=()=>evaluate(`(()=>{
    const viewport=${ui('.pdf-document')}.getBoundingClientRect(),a=${ui(stage(5))}?.getBoundingClientRect(),b=${ui(stage(6))}?.getBoundingClientRect();
    return a && b && a.bottom>viewport.top+15 && b.top<viewport.top+viewport.height*.42 && ${ui(field)}.value==='5';
  })()`);
  await evaluate(`(()=>{
    const viewport=${ui('.pdf-document')},current=${ui(stage(6))};
    viewport.scrollTop+=current.getBoundingClientRect().top-viewport.getBoundingClientRect().top-.25*viewport.clientHeight;
  })()`);
  // The top of the viewport shows the end of 5. Wait for the scroll
  // handler to update every indicator before issuing the previous command.
  await until(boundary,'current page 5 with the start of page 6 visible');
  await verify(5,'CAL-9');
  await shot('pdf-U01-019-boundary');
  await hit('go back one physical page',top+action('上一页'));
  await verify(4,'CAL-8');
  await hit('advance to the fifth page',top+action('下一页'));
  await verify(5,'CAL-9');
  await hit('go forward one physical page',top+action('下一页'));
  await verify(6,'CAL-10');
  assert.ok(await evaluate(ui(top+action('末页'))+'.disabled'));
  await hit('jump to the first page',top+action('首页'));
  await verify(1,'i');
  await hit('choose by logical label',top+action('按页标签跳转'));
  await until(()=>evaluate('Boolean(document.querySelector("select[aria-label=按页标签跳转]"))'),'choose page label');
  await valueOf('select[aria-label=按页标签跳转]','3');
  await evaluate('document.querySelector("select[aria-label=按页标签跳转]").closest("form").requestSubmit()');
  await verify(3,'DIVIDER');
  const extent=()=>evaluate(ui('.pdf-document')+(ctx.visualWidth===416?'.clientHeight':'.clientWidth'));
  const initial=await extent();
  await search(ctx,'page',3);
  await hit('direct to the Appendix',row(3));
  assert.match(await checkHit(ctx,3,6,'CAL-10',3,'page'),/independent page/u);
  await shot('pdf-U01-027-appendix');
  await hit('jump to the second row',row(2));
  assert.match(await checkHit(ctx,2,3,'DIVIDER',3,'page'),/page label/u);
  await shot('pdf-L019-divider');
  await paperMouse(ctx,364,102,1,612,792,3);
  assert.equal(await evaluate('document.querySelectorAll(".pdf-result-row").length'),3);
  assert.ok(await extent()<initial);
  await hit('edit while retaining results','button.document-mode[aria-label="编辑"]');
  await hit('show content actions',tab('编辑'));
  await until(()=>evaluate('Boolean('+ui(row(2)+'[aria-current]')+')'),'retain result on mode switch');
  await pointClick(ctx,queryField);
  assert.ok(await evaluate('document.activeElement==='+ui(queryField)));
  await evaluate(ui(row(3))+'.scrollIntoView({block:"nearest"})');
  await pointClick(ctx,row(3));
  await checkHit(ctx,3,6,'CAL-10',3,'page');
  await hit('carry the query to replace',panel+action('预览文字替换'));
  const dialog='.pdf-find-replace[open] ';
  await until(()=>evaluate('Boolean('+ui(dialog+'.pdf-find-replace-match[aria-current][data-page="6"]')+')'),'carry the actual third hit across');
  assert.equal(await evaluate(ui(dialog+'input[aria-label="查找文字"]')+'.value'),'page');
  assert.equal(await evaluate('document.querySelectorAll(".pdf-find-replace-match input:checked").length'),0);
  await hit('confirm one preview only',dialog+'input[aria-label="确认第 3 项"]');
  await shot('pdf-L022-confirm-one');
  await hit('recompute replacement scope',dialog+action('预览替换范围'));
  await until(()=>evaluate('document.querySelectorAll(".pdf-find-replace-match").length===3 && !document.querySelector(".pdf-find-replace-match input:checked")'),'drop stale confirmation');
  await hit('dismiss replacement review',dialog+action('关闭'));
  assert.equal(await cursor(ctx),0);
  const occupied=await extent();
  await hit('dismiss side pane',panel+action('关闭查找结果'));
  await until(async()=>ctx.visualWidth===416 ? await extent()>occupied : await extent()>=initial-1,'restore available paper area');
  assert.deepEqual(readFileSync(join(project,E)),before);
  await shot('pdf-L018-pane-closed');
}
const grid='.office-workspace[data-pdf-grid] ';
const card=n=>grid+'[data-office-pdf-page="'+n+'"]';
async function pointClick({evaluate,ui,call,until},selector,modifiers=0,count=1) {
  const point=await until(()=>evaluate(`(()=>{
    const b=${ui(selector)}?.getBoundingClientRect();
    if(!b?.width)return;
    const x=b.left+b.width/2,y=b.top+b.height/2;
    if(${ui(selector)}.contains(document.elementFromPoint(x,y)))return {x,y};
  })()`),'hit '+selector);
  for(let clickCount=1;clickCount<=count;clickCount++)
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,modifiers,button:'left',clickCount,buttons:type==='mousePressed'?1:0});
}
export async function checkPdfLocalGridDesktop(ctx) {
  const {openOffice,hit,resize,shot,evaluate,ui,until,project,valueOf}=ctx;
  const original=readFileSync(join(project,E));
  await resize(1510,875);
  await owner(ctx);
  await openOffice(E,page(1));
  await hit('edit the six-page file',action('编辑')+'.document-mode');
  await hit('open the page tab',tab('页面'));
  await hit('enter the page grid',ribbon('多列组织页面'));
  await until(()=>evaluate('document.querySelectorAll("[data-pdf-grid] .office-pdf-thumbnail canvas").length===6'),'six thumbnails in the page grid');
  const input=grid+'input[aria-label="选择物理页码"]';
  const read=()=>evaluate(`[...document.querySelectorAll("[data-pdf-grid] [data-office-pdf-page][aria-pressed=true]")].map(row=>+row.dataset.officePdfPage)`);
  const ensure=async(range,pages)=>{
    await until(()=>evaluate(ui(input)+'?.value==='+JSON.stringify(range)),'show page range '+range);
    assert.deepEqual(await read(),pages);
    assert.equal(await evaluate(ui(grid+'.pdf-grid-count')+'.textContent'),'/ 6');
    console.log('PDF-L-095',range,await evaluate(ui(grid+'.pdf-grid-labels')+'.textContent'));
  };
  const before=[0,0,0,90,0,0],after=[90,90,0,90,90,0];
  const angles=async()=> (await preview(ctx)).pageSizes.map(p=>p.rotation||0);
  const waitAngles=async expected=>{
    await until(async()=>JSON.stringify(await angles())===JSON.stringify(expected),'rotation '+expected);
    console.log('PDF-L-098',await angles(),await cursor(ctx));
  };
  const geometry=()=>evaluate(`Array.from(document.querySelectorAll('[data-pdf-grid] .office-pdf-thumbnail'),t=>{
    const {x,y,width,height}=t.getBoundingClientRect();
    return {x,y,width,height,label:t.closest('button').querySelector('small')?.textContent};
  })`);
  const info=await geometry();
  assert.deepEqual(info.map(r=>r.label),['i','ii','DIVIDER','CAL-8','CAL-9','CAL-10']);
  assert.ok(info[0].y===info[1].y && info[0].x!==info[1].x && info.every(r=>r.height>0));
  await shot('pdf-page-grid');
  const zoom=grid+'.pdf-grid-tools input[type=range]';
  await evaluate(ui(zoom)+'.focus()');
  await key(ctx,'End',35);
  const large=await until(async()=>{const g=await geometry();return g[0].width>info[0].width+20 && g},'enlarge visible thumbnails independently');
  await key(ctx,'Home',36);
  await until(async()=> (await geometry())[0].width<large[0].width-30,'reduce the same thumbnails');
  console.log('PDF-L094',info[0].width,large[0].width,(await geometry())[0].width);
  await valueOf(input,'1');
  await pointClick(ctx,card(1));await ensure('1',[1]);
  await pointClick(ctx,card(2),8);await ensure('1-2',[1,2]);
  await pointClick(ctx,card(5),process.platform==='darwin'?4:2);await ensure('1-2,5',[1,2,5]);
  await pointClick(ctx,card(2),process.platform==='darwin'?4:2);await ensure('1,5',[1,5]);
  await valueOf(input,'1-2,5');
  await ensure('1-2,5',[1,2,5]);
  for(const invalid of ['7','1,1','3-1']){
    await valueOf(input,invalid);
    assert.ok(await evaluate(ui(input)+'.getAttribute("aria-invalid")==="true"'));
    assert.deepEqual(await read(),[1,2,5]);
    assert.ok(await evaluate(ui(grid+action('右旋所有选中页'))+'.disabled'));
  }
  await valueOf(input,'1-2,5');
  for (const light of [false,true]) {
    if(light)await theme(ctx,true);
    await hit('see the exact permanent rotation scope',grid+action('旋转选中页'));
    const box=await evaluate(`(()=>{
      const e=document.querySelector('.pdf-delete-pages-summary'),style=getComputedStyle(e),b=e.getBoundingClientRect();
      const r=document.createRange();r.selectNodeContents(e);
      const pixels=document.createElement('canvas').getContext('2d');
      pixels.fillStyle=style.backgroundColor;pixels.fillRect(0,0,1,1);
      return {caption:e.textContent,bg:style.backgroundColor,fg:style.color,alpha:pixels.getImageData(0,0,1,1).data[3],
        inside:[...r.getClientRects()].every(t=>t.left>=b.left&&t.right<=b.right&&t.top>=b.top&&t.bottom<=b.bottom)};
    })()`);
    console.log('PDF-L-093',box);
    assert.equal(box.caption,'永久旋转 1 · i、2 · ii、5 · CAL-9');
    assert.ok(box.alpha===255 && box.inside && box.bg!==box.fg);
    await shot('pdf-rotate-scope-'+(light?'light':'dark'));
    await key(ctx,'Escape',27);
  }
  await waitAngles(before);
  await valueOf(input,'1,4');
  await hit('relative left rotation from different angles',grid+action('左旋所有选中页'));
  await waitAngles([270,0,0,0,0,0]);
  await historyStep(ctx,'撤销',0);await waitAngles(before);
  await valueOf(input,'1-2,5');
  await hit('rotate only selected pages',grid+action('右旋所有选中页'));
  await waitAngles(after);await ensure('1-2,5',[1,2,5]);
  assert.equal(await cursor(ctx),1);
  await hit('undo all three rotations once',history('撤销'));
  await waitAngles(before);await ensure('1-2,5',[1,2,5]);
  await hit('redo them together',history('重做'));
  await waitAngles(after);await ensure('1-2,5',[1,2,5]);
  await shot('pdf-grid-rotated');
  await hit('return to original viewport',grid+action('退出页面网格'));
  assert.match(await evaluate(ui(status)+'.textContent'),/^1 \/ 6/u);
  assert.deepEqual(readFileSync(join(project,E)),original);
  await saveCopy(ctx,E,'pdf-grid-rotated');
  await waitAngles(after);
  await shot('pdf-grid-reopened');
}
export const pdfLocalReviewFixtures=[C];
const cardFor=text=>'.pdf-review-row[aria-label='+JSON.stringify(text)+']';
const list='.pdf-review-list ';
const two='Review lift clearance';
const annotations=async ctx=>(await preview(ctx)).annotationIndex;
const reviewCount=n=>list+'[data-review-page="'+n+'"]';
async function openReview(ctx){
  await editReady(ctx,C,1);
  await ctx.hit('switch to comments',tab('批注'));
  await ctx.hit('show review cards','.document-ribbon '+action('批注列表'));
  await ctx.until(()=>ctx.evaluate('document.querySelectorAll(".pdf-review-row").length===4'),'four original cards');
}
async function historyStep(ctx,name,n) {
  await ctx.hit(name,history(name));
  await ctx.until(async()=>await cursor(ctx)===n,name+' '+n);
}
export async function checkPdfLocalReviewDesktop(ctx) {
  const {shot,call,ui,evaluate,hit,until,project}=ctx;
  await openReview(ctx);
  const original=readFileSync(join(project,C));
  const all=await annotations(ctx);
  assert.equal(all.length,4);
  const parent=all.find(r=>r.contents===two);
  const statusBefore=await cursor(ctx);
  const paper=()=>evaluate(`(()=>{
    const c=${ui(page(2))};
    if(!c?.width)return;
    const pixels=c.getContext('2d').getImageData(0,0,c.width,c.height).data;
    let hash=0,blue=0;
    for(let i=0;i<pixels.length;i+=4){
      hash=(Math.imul(31,hash)+pixels[i]+pixels[i+1]+pixels[i+2])|0;
      if(pixels[i+2]-pixels[i]>80)blue++;
    }
    return {hash,blue,w:c.width,h:c.height};
  })()`);
  await hit('click the second-page comment',cardFor(two));
  await until(()=>evaluate('Boolean('+ui(stage(2)+' .pdf-selected-annotation')+') && Boolean('+ui(list+'.pdf-card-reply')+')'),'select target and expose its reply');
  await shot('pdf-L087-card');
  const colored=await until(async()=>{const p=await paper();return p?.blue>20&&p},'blue frame');
  const toggle=async hidden=>{
    await hit('toggle temporary visibility','.document-ribbon '+action(hidden?'隐藏批注':'显示批注'));
    await until(()=>evaluate('Boolean('+ui('[data-pdf-review-hidden="'+hidden+'"]')+') && document.querySelectorAll(".pdf-review-row").length===4'),'retain cards while changing visibility');
    const pixels=await until(async()=>{const p=await paper();return p && (hidden?p.blue<colored.blue:p.blue===colored.blue)&&p},'redraw annotations');
    console.log('PDF-L-077',hidden,colored,pixels);
    assert.equal(await cursor(ctx),statusBefore);
    assert.deepEqual(await annotations(ctx),all);
    return pixels;
  };
  await toggle(true);
  assert.ok(!await evaluate('document.querySelector(".pdf-selected-annotation")!==null'));
  await hit('inspect hidden comment',cardFor(two));
  assert.equal(await evaluate('Boolean('+ui('.pdf-selected-annotation')+')'),false);
  await shot('pdf-L077-hidden');
  assert.deepEqual(await toggle(false),colored);
  assert.deepEqual(readFileSync(join(project,C)),original);
  await hit('return to the same card',cardFor(two));
  for(const cancel of [true,false]) {
    await hit('reply from the selected card',list+'.pdf-card-reply');
    const field='dialog.pdf-review-reply[open] textarea';
    await until(()=>evaluate('document.activeElement==='+ui(field)),'reply focus');
    await call('Input.insertText',{text:cancel?'Cancelled draft':'Lift verified on page two'});
    await hit(cancel?'cancel reply':'post one reply','dialog.pdf-review-reply[open] '+action(cancel?'取消':'提交回复'));
    await until(()=>evaluate('!'+ui(field)),'dismiss reply');
    if(cancel){
      assert.equal(await cursor(ctx),0);
      assert.ok(await evaluate('Boolean('+ui(cardFor(two)+'[aria-current=true]')+')'));
    }
  }
  const checkReply=async()=>{
    const items=await annotations(ctx);
    assert.deepEqual(items.filter(r=>r.inReplyToRef===parent.ref).map(r=>r.contents),['Lift verified on page two']);
    const anchor=items.find(r=>r.contents===two);
    assert.equal(anchor.title,parent.title);
    assert.deepEqual(anchor.rect,parent.rect);
  };
  await checkReply();
  await historyStep(ctx,'撤销',0);
  assert.deepEqual(await annotations(ctx),all);
  await historyStep(ctx,'重做',1);
  await checkReply();
  await saveCopy(ctx,C,'pdf-review-on-card');
  await checkReply();
  await shot('pdf-L087-reopened');
}
async function dragLine(ctx,n,needle,start=0,end=needle.length) {
  const {evaluate,call,until}=ctx;
  const [a,b]=await until(()=>evaluate(`(()=>{
    const span=[...document.querySelectorAll('${stage(n)} .pdf-text span')].find(s=>s.textContent.includes(${JSON.stringify(needle)}));
    if(!span)return;
    span.scrollIntoView({block:'nearest'});
    const offset=span.textContent.indexOf(${JSON.stringify(needle)});
    return [[${start},.1],[${end-1},.9]].map(([i,t])=>{
      const r=document.createRange();r.setStart(span.firstChild,offset+i);r.setEnd(span.firstChild,offset+i+1);
      const rect=r.getBoundingClientRect();
      return {x:rect.left+rect.width*t,y:rect.top+rect.height/2};
    });
  })()`),'locate the original glyphs of '+needle);
  for(const [type,p] of [['mousePressed',a],['mouseMoved',b],['mouseReleased',b]])await call('Input.dispatchMouseEvent',
    {type,...p,buttons:type==='mouseReleased'?0:1,button:'left',clickCount:1});
}
export async function checkPdfLocalQuoteDesktop(ctx){
  const {evaluate,hit,until,ui,shot,project}=ctx;
  await openReview(ctx);
  const original=readFileSync(join(project,C));
  const initial=await annotations(ctx);
  const needle='Check the lift clearance';
  console.log('Text on page 2',(await read(ctx,2)).map(r=>r.text));
  const counts=async n=>until(()=>evaluate(ui(reviewCount(2))+'?.textContent.endsWith("'+n+' / '+n+'")'),'second page count '+n);
  await counts(2);
  await hit('jump to the second sheet',cardFor(two));
  await hit('start the actual text highlight','.document-ribbon '+action('高亮'));
  await dragLine(ctx,2,needle);
  await counts(3);
  const verify=async()=>{
    const items=await annotations(ctx);
    assert.deepEqual(items.filter(i=>i.subtype!=='Highlight'),initial);
    const added=items.filter(i=>i.pageNumber===2 && i.subtype==='Highlight');
    assert.equal(added.length,1);
    assert.ok(added[0].quadPoints.length>=8);
    console.log('PDF-L-079',added[0].color,await evaluate('Array.from(document.querySelectorAll(".pdf-review-row"),r=>r.dataset.excerpt)'));
    return added[0];
  };
  const added=await verify();
  const quoted=list+'[data-excerpt="'+needle+'"]';
  await until(()=>evaluate('Boolean('+ui(quoted+' .pdf-review-swatch')+')'),'show the selected text directly on its card with a swatch');
  assert.equal(await evaluate(ui(quoted+' .pdf-review-swatch')+'.title'), '#'+added.color.map(n=>Math.round(255*n).toString(16).padStart(2,'0')).join(''));
  await shot('pdf-L079-selected-text');
  await historyStep(ctx,'撤销',0);
  await counts(2);
  assert.deepEqual(await annotations(ctx),initial);
  await historyStep(ctx,'重做',1);
  await counts(3);
  await verify();
  assert.deepEqual(readFileSync(join(project,C)),original);
  await saveCopy(ctx,C,'pdf-native-quote');
  await verify();
}
async function paperMouse(ctx,x,y,times=1,width=510,height=380,n=1) {
  const {call,ui,evaluate}=ctx;
  const pt=await evaluate(`(()=>{
    const b=${ui(stage(n)+' .pdf-surface')}.getBoundingClientRect();
    return {x:b.left+b.width*${x/width},y:b.top+b.height*${1-y/height}};
  })()`);
  for(let clickCount=1;clickCount<=times;clickCount++)
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...pt,button:'left',clickCount,buttons:type==='mousePressed'?1:0});
}
export async function checkPdfLocalDirectDesktop(ctx) {
  const {hit,until,evaluate,ui,call,shot,project,openOffice,resize}=ctx;
  const original=readFileSync(join(project,A));
  await resize(1490,985);await owner(ctx);await openOffice(A,page(1));
  const before=await read(ctx);
  await hit('use a fixed viewing scale',action('原始大小'));
  const word=await glyph(ctx,'BOLD ',2,'.pdf-text span');
  await gesture(ctx,word);
  assert.equal(await evaluate('getSelection().toString()'),'');
  await doubleClick(ctx,word);
  await until(()=>evaluate('getSelection().toString().trim()==="BOLD"'),'double click to select a word in reading mode');
  assert.ok(await evaluate('!document.querySelector(".pdf-text-block-transform,.pdf-inline-text-input,.pdf-text .office-active-object")'));
  await shot('pdf-L027-word');
  await gesture(ctx,word);
  await dragLine(ctx,1,'BOLD');
  await until(()=>evaluate('getSelection().toString()==="BOLD"'),'select only BOLD while reading');
  const zoom=()=>evaluate(ui('.pdf-zoom-status')+'.textContent');
  const scale=await zoom();
  console.log('Read selection',await evaluate('(()=>{const r=getSelection().getRangeAt(0);return [r.startContainer.parentElement.outerHTML.slice(0,172),r.startOffset,r.endOffset,r.startContainer===r.endContainer]})()'));
  const prior=await ctx.host.runtime.dispatch('document.status',{id:await ctx.activeDocument()});
  await shot('pdf-L026-read');
  await hit('jump directly to the original location','.pdf-start-edit');
  await until(()=>evaluate('document.activeElement==='+ui(input)),'carry the selected word directly into editing').catch(async error=>{
    const now=await ctx.host.runtime.dispatch('document.status',{id:await ctx.activeDocument()});
    console.log('After edit',prior.revision,now.revision,await evaluate('[document.activeElement.outerHTML.slice(0,170),document.querySelector(".pdf-context")?.innerText,document.querySelector("#notice")?.textContent,document.querySelector(".pdf-inline-text-input")?.value]'));
    await shot('pdf-L026-diagnostic');
    throw error;
  });
  const range=()=>evaluate(`(()=>{const input=${ui(input)};return [input.selectionStart,input.selectionEnd,input.value.slice(input.selectionStart,input.selectionEnd)]})()`);
  assert.deepEqual(await range(),[6,10,'BOLD']);
  assert.equal(await zoom(),scale);
  await shot('pdf-L026-edit');
  const caption=()=>evaluate(ui('.pdf-context-range')+'?.textContent');
  await key(ctx,'ArrowLeft',37);
  assert.deepEqual(await range(),[6,6,'']);
  for(const [keyName,code,family] of [['ArrowLeft',37,'20 pt'],['ArrowRight',39,'23 pt'],['ArrowRight',39,'23 pt']]){
    await key(ctx,keyName,code);
    await until(async()=>String(await caption()).includes(family),'show the font at '+family);
  }
  await evaluate(ui(input)+'.setSelectionRange(10,10)');
  await key(ctx,'ArrowRight',39);
  await until(async()=>String(await caption()).includes('17 pt'),'show the blue font on crossing the space');
  assert.match(await caption(),/Times.*斜体/u);
  await shot('pdf-L046-blue');
  await call('Input.insertText',{text:'Q'});
  await until(()=>evaluate('Boolean('+ui('.pdf-inline-page-preview')+')'),'draft text before search');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'f',code:'KeyF',windowsVirtualKeyCode:70,modifiers:process.platform==='darwin'?4:2});
  await until(()=>evaluate('document.activeElement==='+ui(queryField)),'switch from live draft to search');
  await call('Input.insertText',{text:'Turn'});
  await key(ctx,'Escape',27);
  await until(()=>evaluate('document.activeElement==='+ui(input)),'return to draft');
  await call('Input.insertText',{text:'R'});
  assert.equal(await evaluate(ui(input)+'.value'),'Plain BOLD QRItalic');
  await hit('discard explicitly',bar+action('放弃改字'));
  assert.deepEqual(await read(ctx),before);
  assert.deepEqual(readFileSync(join(project,A)),original);
}
export async function checkPdfLocalPlaceDesktop(ctx){
  const {evaluate,ui,call,until,shot,hit,project}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A));
  const place=async()=>{
    await hit('arm insertion','.document-ribbon '+action('在页上添加文字'));
    await until(()=>evaluate('Boolean(document.querySelector(\'[data-pdf-drawing="text-area"]\')) && '+ui('.document-ribbon '+action('在页上添加文字'))+'?.getAttribute("aria-pressed")==="true"'),'text tool is armed');
  };
  const start=async()=>{
    await place();
    await paperMouse(ctx,260,268);
    await until(()=>evaluate('document.activeElement==='+ui(input)+' && Boolean('+ui('[data-pdf-text-addition]')+')'),'new text at the blank point');
  };
  await start();await key(ctx,'Escape',27);
  assert.equal(await cursor(ctx),0);
  await start();
  const width=()=>evaluate(ui(input)+'.getBoundingClientRect().width');
  const blank=await width();
  const word='Local Pdf 27';
  await call('Input.insertText',{text:word});
  await until(async()=>await width()>blank+15,'expand the empty box for its first line');
  const typed=await width();
  await call('Input.insertText',{text:'X'});
  await until(async()=>await width()>typed+2,'grow the frame with its tail caret');
  console.log('PDF-L-055',blank,typed,await width());
  await shot('pdf-L055-append');
  await hit('commit the native line',bar+action('应用改字')+':enabled');
  const added=async()=> (await read(ctx)).find(item=>item.text===word+'X');
  const text=await until(added,'find new native text');
  assert.ok(Math.abs(text.x-260)<1 && Math.abs(text.y-268)<1,JSON.stringify(text));
  await historyStep(ctx,'撤销',0);
  assert.equal(await added(),undefined);
  await historyStep(ctx,'重做',1);
  await until(added,'restore the new line');
  await glyph(ctx,word+'X');
  await place();
  const point=await glyph(ctx,'BOLD ',0);
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'left',clickCount:1,buttons:type==='mousePressed'?1:0});
  await until(()=>evaluate(ui(input)+'?.value==="Plain BOLD Italic"'),'edit original text when placing on an existing glyph').catch(async error=>{
    console.log('Insertion on text',await evaluate('[document.activeElement.outerHTML.slice(0,130),document.querySelector(".pdf-context")?.innerText,document.querySelector("#notice")?.textContent,document.querySelector(".pdf-inline-text-input")?.value]'));
    await shot('pdf-L057-diagnostic');throw error;
  });
  await until(()=>evaluate(ui('.document-ribbon '+action('在页上添加文字'))+'?.getAttribute("aria-pressed")!=="true"'),'one-shot insertion is over');
  await key(ctx,'Escape',27);
  await paperMouse(ctx,360,130);
  assert.equal(await evaluate('Boolean('+ui(input)+')'),false);
  assert.equal(await cursor(ctx),1);
  assert.deepEqual(readFileSync(join(project,A)),original);
  await saveCopy(ctx,A,'pdf-point-text');
  assert.ok(await added());
  await hit('edit the saved line',action('编辑')+'.document-mode');
  await hit('text tools',tab('编辑'));
  await openText(ctx,word+'X',2);
  await shot('pdf-L055-reopened');
}
async function enterNumber(ctx,selector,value) {
  await pointClick(ctx,selector);
  await ctx.call('Input.dispatchKeyEvent',{type:'keyDown',key:'a',code:'KeyA',windowsVirtualKeyCode:65,modifiers:process.platform==='darwin'?4:2,commands:['selectAll']});
  await ctx.call('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',windowsVirtualKeyCode:65});
  await ctx.call('Input.insertText',{text:String(value)});
  assert.equal(await ctx.evaluate(ctx.ui(selector)+'.valueAsNumber'),value);
}
export async function checkPdfLocalPictureDesktop(ctx){
  const {hit,until,evaluate,ui,shot,project}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A));
  const quick='.pdf-image-quick';
  const size=bar+'.pdf-image-dimensions ';
  const width=size+'input[aria-label="图片宽度（pt）"]',height=size+'input[aria-label="图片高度（pt）"]';
  const selected=async(w,h)=>until(()=>evaluate(ui(width)+'?.valueAsNumber==='+w+' && '+ui(height)+'?.valueAsNumber==='+h),'show '+w+' x '+h+' pt');
  const check=async(w,h)=>until(async()=>{
    const im=(await preview(ctx)).pages[0].images[0].editablePlacement;
    return Math.abs(im.width-w)<.001 && Math.abs(im.height-h)<.001;
  },'AST image dimensions '+w+' x '+h);
  const pick=async()=>{
    await paperMouse(ctx,224,154);
    await selected(230,60);
    const placement=await until(()=>evaluate(`(()=>{
      const strip=${ui(quick)};
      if(!strip || getComputedStyle(strip).visibility!=='visible')return;
      const b=strip.getBoundingClientRect();
      const grips=Array.from(document.querySelectorAll('.pdf-image-transform-handle'),n=>n.getBoundingClientRect());
      return {count:grips.length,gap:b.left-Math.max(...grips.map(g=>g.right)),titles:Array.from(strip.children,e=>e.textContent)};
    })()`),'image shortcuts beside the selected instance');
    console.log('PDF-L062',placement);
    assert.equal(placement.count,8);
    assert.ok(placement.gap>=9);
    assert.deepEqual(placement.titles,['裁剪','替换','退出']);
  };
  await pick();
  await shot('pdf-L062-quick');
  const white=()=>evaluate(`(()=>{
    const span=[...document.querySelectorAll('[data-office-pdf-text]')].find(s=>s.textContent==='Image base');
    const b=span.getBoundingClientRect();return [b.left,b.top,b.width,b.height];
  })()`);
  const textBeforeCrop=await white();
  await pointClick(ctx,quick+' '+action('裁剪'));
  await until(()=>evaluate('Boolean('+ui('.pdf-image-crop-editor')+')'),'enter crop');
  const grip=await evaluate(ui(action('裁剪右上角'))+'.getBoundingClientRect().toJSON()');
  const mask='.pdf-image-crop-editor path';
  const shape=()=>evaluate(ui(mask)+'.getAttribute("d")');
  const originalShape=await shape();
  await gesture(ctx,{x:grip.x+grip.width/2,y:grip.y+grip.height/2},{x:grip.x-55,y:grip.y+25},true);
  await until(async()=>await shape()!==originalShape,'crop moves the upper right');
  const scrim=await evaluate('[getComputedStyle('+ui(mask)+').fill,getComputedStyle('+ui(mask)+').fillRule]');
  assert.match(scrim[0],/rgba.+0[.]\d+/u);
  assert.equal(scrim[1],'evenodd');
  assert.equal(await evaluate('document.querySelectorAll(".pdf-image-crop-grip").length'),8);
  await shot('pdf-L065-trim');
  await key(ctx,'Escape',27);
  await until(()=>evaluate('Boolean('+ui(quick)+')'),'recover after cancelling crop');
  await selected(230,60);
  assert.deepEqual(await white(),textBeforeCrop);
  assert.equal(await cursor(ctx),0);
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  await pointClick(ctx,quick+' '+action('退出'));
  await until(()=>evaluate('!'+ui(quick)+' && !'+ui(width)),'exit image tools');
  await pick();
  await openText(ctx,'Image base',2);
  assert.equal(await evaluate('Boolean('+ui(quick)+'||'+ui(width)+'||'+ui('.pdf-image-transform')+')'),false);
  await key(ctx,'Escape',27);
  await pick();
  await hit('reset view scale','.pdf-zoom-status');
  await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="100%"'),'view at 100%');
  await selected(230,60);
  const lock=size+action('锁定比例');
  assert.equal(await evaluate(ui(lock)+'.getAttribute("aria-pressed")'),'true');
  const dimensions=async()=>{
    const more=bar+action('更多当前工具');
    if(ctx.visualWidth===416 && await evaluate(ui(more)+'?.getAttribute("aria-expanded")==="false"'))await pointClick(ctx,more);
  };
  await dimensions();
  await enterNumber(ctx,width,115);await selected(115,30);
  await shot('pdf-L063-locked');
  await pointClick(ctx,size+action('应用尺寸')+':enabled');
  await check(115,30);
  const revision=(await preview(ctx)).astRevision.revision;
  await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.dataset.pdfRevision==="'+revision+'"'),'refresh the selected image after applying its width');
  await selected(115,30);
  await dimensions();
  await pointClick(ctx,lock);
  assert.equal(await evaluate(ui(lock)+'.getAttribute("aria-pressed")'),'false');
  await enterNumber(ctx,height,48);await selected(115,48);
  await pointClick(ctx,size+action('应用尺寸')+':enabled');
  await check(115,48);
  for(const [name,index,w,h] of [['撤销',1,115,30],['撤销',0,230,60],['重做',1,115,30],['重做',2,115,48]]){
    await historyStep(ctx,name,index);await check(w,h);
  }
  assert.deepEqual(readFileSync(join(project,A)),original);
  await saveCopy(ctx,A,'pdf-image-dimensions');
  await check(115,48);
  await shot('pdf-L063-reopen');
}
export const pdfLocalFormFixtures=[H];
async function editCommand(ctx,command) {
  const key=({selectAll:'a',copy:'c',paste:'v'})[command];
  const info={key,code:'Key'+key.toUpperCase(),windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0),modifiers:4};
  await ctx.call('Input.dispatchKeyEvent',{type:'keyDown',...info,commands:[command]});
  await ctx.call('Input.dispatchKeyEvent',{type:'keyUp',...info});
}
async function pasteWitness(ctx,selector,text){
  const {call,until,evaluate,ui}=ctx;
  const clipboard=spawn(process.env.MOKREW_PDF_MACOS_IME_HELPER,['--test-clipboard',text],{stdio:['pipe','pipe','inherit']});
  const done=once(clipboard,'close');
  const lines=createInterface({input:clipboard.stdout})[Symbol.asyncIterator]();
  try {
    assert.equal((await lines.next()).value,'ready clipboard');
    await evaluate(ui('.pdf-document')+'.focus({preventScroll:true})');
    await key(ctx,'f',70,4);
    await until(()=>evaluate('document.activeElement==='+ui(queryField)),'copy sample from the local find bar');
    await call('Input.insertText',{text});
    await editCommand(ctx,'selectAll');
    await editCommand(ctx,'copy');
    clipboard.stdin.write(text+'\n');
    assert.equal((await lines.next()).value,'matched clipboard');
    await key(ctx,'Escape',27);
    await pointClick(ctx,selector);
    await until(()=>evaluate('document.activeElement==='+ui(selector)),'insert in the field');
    await editCommand(ctx,'selectAll');
    await evaluate(ui(selector)+'.addEventListener("paste",e=>window.localPaste=[e.isTrusted,e.clipboardData.getData("text/plain")],{once:true})');
    await editCommand(ctx,'paste');
    assert.deepEqual(await evaluate('window.localPaste'),[true,text]);
    assert.equal(await evaluate(ui(selector)+'.value'),text);
  } finally {
    clipboard.stdin.end('stop\n');
    assert.equal((await done)[0],0,'restore the native clipboard');
  }
}
const ribbon=name=>'.document-ribbon '+action(name);
const getField=async(ctx,name)=>(await preview(ctx)).formFields.find(item=>item.name===name);
async function setFormMode(ctx,fill) {
  const {hit,until,evaluate,ui}=ctx;
  const label=fill?'填写字段':'设计字段';
  await hit('activate '+label,ribbon(label));
  await until(()=>evaluate(ui(ribbon(label))+'?.getAttribute("aria-pressed")==="true" && '+ui('.pdf-document')+'?.dataset.pdfTool==="'+(fill?'fill':'form')+'"'),'show active mode '+label);
  assert.equal(await evaluate(ui(bar+'.pdf-context-title')+'.textContent'),fill?'填写表单':'设计字段');
}
export async function checkPdfLocalFormDesktop(ctx){
  const {hit,evaluate,ui,until,shot,project}=ctx;
  await editReady(ctx,H,2);
  const original=readFileSync(join(project,H));
  const next=stage(2)+' .pdf-page-widget input[aria-label="Second page field"]';
  const value=async()=> (await getField(ctx,'next')).value;
  await hit('forms and signatures',tab('填写并签名'));
  await setFormMode(ctx,true);
  await pointClick(ctx,next);
  await until(()=>evaluate('document.activeElement==='+ui(next)),'focus the actual next textbox');
  assert.equal(await evaluate(ui(next)+'.value'),'Next value');
  await pasteWitness(ctx,next,'QA27');
  await shot('pdf-L112-paste');
  const blank=await evaluate(`(()=>{const b=${ui(stage(2))}.getBoundingClientRect();return {x:b.x+.68*b.width,y:b.y+.65*b.height}})()`);
  for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,...blank,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  await until(async()=>await value()==='QA27' && await cursor(ctx)===1,'commit once on blur');
  await until(()=>evaluate(ui(next)+'?.value==="QA27"'),'render QA27');
  await pointClick(ctx,bar+action('完成填写'));
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==="general"'),'return to general view');
  assert.equal(await value(),'QA27');
  assert.equal(await cursor(ctx),1);
  assert.deepEqual(readFileSync(join(project,H)),original);
  await hit('open forms again',tab('填写并签名'));
  await setFormMode(ctx,true);
  await pointClick(ctx,next);
  assert.equal(await evaluate(ui(next)+'.value'),'QA27');
  await setFormMode(ctx,false);
  await paperMouse(ctx,113,226,1,510,380,2);
  const label='.pdf-widget-transform-label[data-field-name="next"]';
  await until(()=>evaluate('Boolean('+ui(label)+')'),'widget handles with field name');
  const details=await evaluate(`[...[...document.querySelectorAll('.pdf-field-identity dd')].map(el=>el.textContent),${ui('input[aria-label="字段说明"]')}?.value]`);
  console.log('PDF-L119',details);
  assert.deepEqual(details,['next','QA27','Next value','Second page field']);
  await shot('pdf-L119-widget');
  await pointClick(ctx,bar+action('退出工具'));
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==="fill" && !'+ui(label)),'return to filling');
  assert.equal(await evaluate(ui(next)+'.value'),'QA27');
  await historyStep(ctx,'撤销',0);
  assert.equal(await value(),'Next value');
  await historyStep(ctx,'重做',1);
  assert.equal(await value(),'QA27');
  await saveCopy(ctx,H,'pdf-next-QA27');
  const field=await getField(ctx,'next');
  assert.deepEqual([field.name,field.alternateName,field.value,field.defaultValue],['next','Second page field','QA27','Next value']);
  await shot('pdf-L112-reopened');
}
export async function checkPdfLocalHiddenDesktop(ctx){
  const {hit,until,evaluate,ui,shot,project}=ctx;
  await openReview(ctx);
  const original=readFileSync(join(project,C));
  const four=await annotations(ctx);
  const clicked=()=>evaluate('Boolean('+ui('.pdf-selected-annotation')+')');
  const toggle=async hidden=>{
    await hit('toggle view only',ribbon(hidden?'隐藏批注':'显示批注'));
    await until(()=>evaluate('Boolean('+ui('[data-pdf-review-hidden="'+hidden+'"]')+')'),'visibility of the paper');
    await until(()=>evaluate('Boolean('+ui('.pdf-stage[aria-current=page] .pdf-surface[data-pdf-revision],.pdf-stage:not([hidden]) .pdf-surface[data-pdf-revision]')+') && Boolean('+ui('.pdf-stage:not([hidden]) canvas.pdf-page')+')'),'wait for the selected page to render');
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  };
  const pin='Check gate clearance';
  const cases=[[1,pin,505,624],[1,'Handoff outline',440,395],[2,two,505,601],[2,'Check scale label',476,424]];
  for(const [n,title,x,y] of cases){
    await hit('locate '+title,cardFor(title));
    await until(()=>evaluate('Boolean('+ui(stage(n)+' .pdf-selected-annotation')+')'),'visible outline '+title);
    const touch=async()=>{
      await waitPage(ctx,n);
      await until(()=>evaluate(`(()=>{const b=${ui(stage(n)+' .pdf-surface')}?.getBoundingClientRect();
        return b?.width>0 && document.elementFromPoint(b.left+b.width*${x/612},b.top+b.height*${1-y/792})?.closest('.pdf-stage')?.dataset.page==='${n}'})()`),'annotation position in visible stage '+n);
      await paperMouse(ctx,x,y,1,612,792,n);
    };
    await toggle(true);
    await until(async()=>!await clicked(),'remove the selected outline on hide');
    await touch();
    assert.equal(await clicked(),false,title);
    assert.equal(await evaluate('document.querySelectorAll(".pdf-review-row").length'),4);
    await toggle(false);
    await touch();
    await until(()=>evaluate('Boolean('+ui(cardFor(title)+'[aria-current="true"]')+' && '+ui(stage(n)+' .pdf-selected-annotation')+')'),'restore the annotation hot zone '+title);
    console.log('PDF-L077',title,n,x,y);
  }
  assert.deepEqual(await annotations(ctx),four);
  assert.equal(await cursor(ctx),0);
  await pointClick(ctx,cardFor(pin),4);
  const hide='.pdf-review-batch '+action('隐藏选中批注');
  await until(()=>evaluate(ui('.pdf-review-batch [role=status]')+'?.textContent.startsWith("1 ")'),'only hide the selected pin');
  assert.match(await evaluate(ui('.pdf-hide-note')+'.textContent'),/保存后仍隐藏/u);
  await shot('pdf-L078-save-warning');
  await pointClick(ctx,hide);
  const absent=async()=>{const items=await annotations(ctx);return items.length===3 && !items.some(t=>t.contents===pin)};
  await until(absent,'exclude the non-viewable note');
  await until(()=>evaluate('document.querySelectorAll(".pdf-review-row").length===3 && !'+ui(cardFor(pin))),'receive the new review index before changing view').catch(async error=>{
    console.log('Hidden review',await evaluate(`[document.querySelector('.pdf-review-list')?.innerText,document.querySelector('#notice')?.textContent,document.querySelector('.pdf-document')?.dataset.pdfTool,document.querySelector('.pdf-review-batch')?.innerText]`));
    await shot('pdf-L078-diagnostic');throw error;
  });
  await toggle(true);await toggle(false);
  await until(()=>evaluate('!'+ui(cardFor(pin))+' && document.querySelectorAll(".pdf-review-row").length===3'),'do not unhide saved flags');
  assert.equal(await cursor(ctx),1);
  await historyStep(ctx,'撤销',0);
  assert.deepEqual((await annotations(ctx)).map(x=>x.contents),four.map(x=>x.contents));
  await historyStep(ctx,'重做',1);
  await until(absent,'restore no-view flag');
  assert.deepEqual(readFileSync(join(project,C)),original);
  await saveCopy(ctx,C,'pdf-no-view');
  assert.ok(await absent());
  const {content}=await ctx.host.runtime.dispatch('document.preview',{id:await ctx.activeDocument(),view:'annotation-data',pageNumbers:[1]});
  assert.match(content.xfdf,/flags="[^"]*noview[^"]*"/u);
  assert.match(content.xfdf,/Check gate clearance/u);
  await shot('pdf-L078-reopened');
}
export async function checkPdfLocalOverlapDesktop(ctx) {
  const {hit,until,evaluate,ui,shot}=ctx;
  await editReady(ctx,H,1);
  for(const [label,toolName,selection,summary] of [
    ['编辑','content','原生文字','Same place'],['批注','annotation','批注','Overlapping review square'],
    ['编辑','link','链接','目标第 2 页 · 拖动边框调整热区']]){
    await hit(label,tab(label));
    if(toolName==='link')await hit('enable link selection',ribbon('链接编辑模式'));
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==="'+toolName+'"'),'active '+toolName);
    await paperMouse(ctx,94,235);
    const text=await until(()=>evaluate(ui('.pdf-selection-status')+'?.textContent==="'+selection+'" && ('+
      ui(toolName==='content'?'.pdf-text .office-active-object':bar+'.pdf-context-summary')+'?.textContent||false)'),'identify the hit '+summary);
    console.log('PDF-L031',toolName,text);
    assert.equal(text,summary);
    if(toolName==='link'){
      const links=(await preview(ctx)).pages[0].annotations.filter(a=>a.subtype==='Link');
      assert.equal(links.length,1);assert.equal(links[0].contents,'To the second page');assert.equal(links[0].destination.pageNumber,2);
    }
    assert.match(await evaluate(ui(status)+'.textContent'),/^1 \/ 2/u);
    await shot('pdf-L031-'+toolName);
  }
  await hit('return to reading',action('只读')+'.document-mode');
  await until(()=>evaluate('Boolean('+ui(stage(1)+' .pdf-internal-link')+')'),'show internal link in reading');
  await paperMouse(ctx,94,235);
  await until(()=>evaluate(ui(status)+'?.textContent.startsWith("2 / 2")'),'navigate only in reading');
  assert.equal(await cursor(ctx),0);
}
const marked='pdf-26-native-removal-and-revisions.pdf';
export const pdfLocalMarkedFixtures=[A,marked];
const tabClose='[data-view=document] .tab[data-active=true] .tab-close';
const closeDialog='dialog.editor-close-dialog[open] ';
async function closeCurrent(ctx,file,dirty=false) {
  await ctx.toggleMax(false);
  await ctx.hit('close '+file,tabClose);
  if(!dirty)await ctx.until(()=>ctx.evaluate('!'+ctx.ui('.tab button.title[aria-label='+JSON.stringify(file)+']')),'remove '+file);
}
async function refreshFiles(ctx){
  const {hit,evaluate,ui}=ctx;
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await hit('refresh the file tree','[role=menuitem][aria-label="刷新"]');
}
export async function checkPdfLocalMarkedDesktop(ctx){
  const {hit,until,evaluate,ui,shot,call,project,openOffice,savedChecklistSamples}=ctx;
  await editReady(ctx,A,1);
  const dialog='dialog.pdf-text-redaction[open] ';
  const fields=dialog+'input[type=checkbox]';
  const submit=dialog+action('下载脱敏副本');
  const show=async n=>{
    await hit('open redaction export',ribbon('导出脱敏副本')+':enabled');
    await until(()=>evaluate('Boolean('+ui(submit)+') && document.querySelectorAll('+JSON.stringify(fields)+').length==='+n),'mark count '+n);
  };
  const close=async()=>{
    await hit('cancel export',dialog+action('关闭'));
    await until(()=>evaluate('!'+ui(submit)),'no export');
  };
  await hit('enter protection with no marks',tab('保护'));
  await show(0);
  assert.ok(await evaluate(ui(submit)+'.disabled'));
  assert.match(await evaluate(ui(dialog.trim())+'.innerText'),/请先在 PDF 中标记/u);
  await shot('pdf-L133-unmarked');
  await close();
  assert.equal(await cursor(ctx),0);
  await closeCurrent(ctx,A);
  await openOffice(marked,page(1));
  const original=readFileSync(join(project,marked));
  await hit('fit marked content',action('适应整页'));
  if(await evaluate('Boolean('+ui(action('编辑')+'.document-mode')+')'))await hit('edit existing marks',action('编辑')+'.document-mode');
  await hit('inspect annotations visibility first',tab('批注'));
  await hit('temporarily hide ordinary comments',ribbon('隐藏批注'));
  const marks=()=>evaluate('document.querySelectorAll('+JSON.stringify(stage(1)+' .pdf-redaction-mark')+').length');
  await until(async()=>await marks()===3 && await evaluate('Boolean('+ui(ribbon('显示批注'))+')'),'pending marks remain visible');
  await hit('restore the other comments',ribbon('显示批注'));
  await until(()=>evaluate('Boolean('+ui(ribbon('隐藏批注'))+')'),'show review layer');
  await hit('enter protection on the marked file',tab('保护'));
  await show(4);
  const listing=()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(dialog+'label.pdf-clean-copy-option')+'),el=>[el.textContent,el.title])');
  const before=await listing();
  console.log('PDF-L133',before);
  assert.ok(before.every(([t,rect])=>/^第 [123] 页/u.test(t)&&rect.endsWith('pt')));
  await close();
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const firstMark=stage(1)+' .pdf-redaction-mark polygon';
  const at=await until(()=>evaluate(`(()=>{
    const mark=${ui(firstMark)};
    if(!mark)return;
    const b=mark.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
    if(!document.elementFromPoint(x,y)?.closest('.pdf-stage')) {mark.scrollIntoView({block:'center',behavior:'instant'});return}
    return {x,y};
  })()`),'target the real first redaction mark');
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  console.log('mark',at,await evaluate('[document.querySelector(".pdf-document")?.dataset.pdfTool,document.querySelector(".pdf-selection-status")?.textContent,document.querySelector(".pdf-context")?.innerText]'));
  await shot('pdf-L133-selected');
  await hit('preview the first mark',ribbon('预览遮盖外观')+':enabled');
  const display='dialog.pdf-redaction-preview[open] ';
  await until(()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(display+'img')+')).filter(im=>im.naturalWidth>0).length===2'),'both original and preview');
  assert.match(await evaluate(ui(display+'footer')+'.textContent'),/仍可读取/u);
  assert.notEqual(await evaluate(ui(display+'img[data-side=before]')+'.src'),await evaluate(ui(display+'img[data-side=preview]')+'.src'));
  const beforeExport=await ctx.host.runtime.dispatch('document.preview',{id:await ctx.activeDocument(),view:'search',query:'ARRAY SENSITIVE-26'});
  console.log('marked search and AST',beforeExport.content.matches.length,(await read(ctx)).map(t=>t.text).join(' / ').slice(0,245));
  const drawn=(await preview(ctx)).pages[0].textItems.map(i=>i.text);
  console.log('mark glyphs',drawn);
  assert.ok(beforeExport.content.matches.some(m=>m.page===1));
  assert.ok(drawn.includes('STRUCTURE ONLY SENSITIVE-26'));
  const decode=file=>execFileSync(testQpdf,['--warning-exit-0','--qdf','--object-streams=disable','--stream-data=uncompress',file,'-'],{maxBuffer:128*1024*1024});
  const reference=decode(join(project,marked));
  for(const expected of ['SECRET MID-26','ARRAY SENSITIVE-26','STRUCTURE ONLY SENSITIVE-26','TAGGED ALIAS SENSITIVE-26','RIGHT SURVIVES']){
    assert.ok(reference.includes(Buffer.from(expected)),expected+' in independently decoded original');
  }
  assert.ok((await read(ctx)).some(i=>i.text==='TAGGED ALIAS SENSITIVE-26'));
  await shot('pdf-L134-preview');
  await hit('return to marks',display+action('关闭预览'));
  await hit('remove one pending annotation',ribbon('撤回遮盖标记')+':enabled');
  await until(async()=>await marks()===2 && await cursor(ctx)===1,'withdraw once');
  await show(3);
  assert.deepEqual((await listing()).map(item=>item[1]),before.slice(1).map(item=>item[1]));
  await close();
  for(const [name,n,number] of [['撤销',0,3],['重做',1,2],['撤销',0,3]]){
    await historyStep(ctx,name,n);
    await until(async()=>await marks()===number,'mark history '+number);
  }
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await show(4);
  for(let i=0;i<4;i++){
    const check=dialog+'fieldset label:nth-of-type('+(i+1)+') input';
    if(await evaluate(ui(check)+'.checked')!==[0,1,3].includes(i))await hit('adjust mark '+i,check);
  }
  assert.equal(await evaluate('document.querySelectorAll('+JSON.stringify(fields+':checked')+').length'),3);
  await shot('pdf-L134-apply');
  await hit('write the selected redacted copy',submit+':enabled');
  const file=marked.replace('.pdf','-redacted.pdf'),path=join(project,file);
  await until(()=>existsSync(path)&&readFileSync(path).subarray(-120).includes(Buffer.from('%%EOF')),'real redacted output',30000);
  copyFileSync(path,join(savedChecklistSamples,file));
  assert.deepEqual(readFileSync(join(project,marked)),original);
  const oldId=await ctx.activeDocument();
  await closeCurrent(ctx,marked);
  await refreshFiles(ctx);
  await openOffice(file,page(1));
  const id=await ctx.activeDocument();
  assert.notEqual(id,oldId);
  await hit('verify the persisted rewrite',action('核验脱敏副本')+':enabled');
  await until(()=>evaluate('Boolean(document.querySelector(\'[data-pdf-copy-verification="verified"]\'))'),'confirm full rewrite and bytes');
  const search=async query=>(await ctx.host.runtime.dispatch('document.preview',{id,view:'search',query})).content.matches;
  const decoded=decode(path);
  assert.ok(decoded.includes(Buffer.from('RIGHT SURVIVES')));
  const raw=readFileSync(path);
  assert.equal((raw.toString('latin1').match(/startxref/gu)||[]).length,1);
  for(const secret of ['SECRET MID-26','ARRAY SENSITIVE-26','STRUCTURE ONLY SENSITIVE-26','TAGGED ALIAS SENSITIVE-26']){
    assert.equal((await search(secret)).length,0);
    for(const bytes of [Buffer.from(secret),Buffer.from(secret,'utf16le').swap16()]){
      for(const data of [raw,decoded]) {
        assert.equal(data.includes(bytes),false,secret);
        assert.equal(data.toString('latin1').toLowerCase().includes(bytes.toString('hex')),false,secret);
      }
    }
  }
  assert.ok((await search('RIGHT SURVIVES')).length);
  assert.ok((await read(ctx)).map(t=>t.text).join('').includes('RIGHT SURVIVES'));
  assert.deepEqual(readFileSync(join(project,marked)),original);
  console.log('PDF-L134',file,raw.length,'bytes, one revision, 4 absent, RIGHT SURVIVES');
  await shot('pdf-L134-reopened');
}
async function changeLocalWord(ctx,initial=0){
    const {evaluate,ui,call,until}=ctx;
    const text=async()=> (await read(ctx)).map(t=>t.text).join('');
    await openText(ctx,'BOLD ',1);
    const body=await evaluate(ui(input)+'.value');
    const offset=body.indexOf('BOLD');
    assert.ok(offset>=0);
    console.log('close entry',body,(await preview(ctx)).pages[0].textBlocks.map(b=>[b.text,b.canEditInlineRanges]));
    await evaluate(ui(input)+'.setSelectionRange('+offset+','+(offset+4)+')');
    await call('Input.insertText',{text:'RED'});
    await until(()=>evaluate('Boolean('+ui('.pdf-inline-page-preview')+')'),'render the live draft before applying');
    console.log('close draft',await evaluate(ui(input)+'.value'),await cursor(ctx));
    assert.equal(await evaluate(ui(input)+'.value'),body.replace('BOLD','RED'));
    await pointClick(ctx,bar+action('应用改字')+':enabled');
    await until(async()=> (await text()).includes('Plain RED Italic'),'apply the new word');
    await historyStep(ctx,'撤销',initial);
    assert.ok((await text()).includes('Plain BOLD Italic'));
    await historyStep(ctx,'重做',initial+1);
    assert.ok((await text()).includes('Plain RED Italic'));
}
export async function checkPdfLocalCloseDesktop(ctx){
  const {hit,ui,until,evaluate,project,shot,openOffice,savedChecklistSamples,valueOf}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A));
  const text=async()=> (await read(ctx)).map(t=>t.text).join('');
  const change=()=>changeLocalWord(ctx);
  const prompt=async()=>{
    await hit('close the modified page',tabClose);
    await until(()=>evaluate(ui(closeDialog.trim())+'?.textContent.includes('+JSON.stringify(A)+')'),'identify the edited file');
    const choices=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(closeDialog+'button')+'),button=>button.textContent)');
    assert.deepEqual(choices,['取消','放弃','保存副本并关闭','保存并关闭']);
    await shot('pdf-L140-confirm');
  };
  const gone=async()=>until(()=>evaluate('!'+ui('.tab button.title[aria-label='+JSON.stringify(A)+']')),'close the test tab');
  await change();
  await prompt();
  await hit('cancel',closeDialog+action('取消'));
  assert.ok((await text()).includes('Plain RED Italic'));
  await ctx.toggleMax(false);
  await prompt();
  await hit('discard',closeDialog+action('放弃'));
  await gone();
  assert.deepEqual(readFileSync(join(project,A)),original);
  await openOffice(A,page(1));
  if(await evaluate('Boolean('+ui(action('编辑')+'.document-mode')+')'))await hit('edit the file again',action('编辑')+'.document-mode');
  await hit('content',tab('编辑'));
  assert.ok((await text()).includes('Plain BOLD Italic'));
  await change();
  await ctx.toggleMax(false);
  await prompt();
  await hit('preserve original, save a separate copy',closeDialog+action('保存副本并关闭'));
  const picker='.path-picker[open] ';
  const out='pdf-L140-word-copy.pdf';
  const name=picker+'.path-picker-details input';
  await until(()=>evaluate('Boolean('+ui(name)+')'),'choose a copy name');
  await valueOf(name,out);
  await hit('save to the isolated workspace',picker+'.path-picker-accept:not(:disabled)');
  await until(()=>existsSync(join(project,out)),'write PDF copy');
  await gone();
  assert.deepEqual(readFileSync(join(project,A)),original);
  copyFileSync(join(project,out),join(savedChecklistSamples,out));
  await refreshFiles(ctx);
  await openOffice(out,page(1));
  assert.ok((await text()).includes('Plain RED Italic'));
  await shot('pdf-L140-copy');
}
async function gesture(ctx,from,to=from,drag=false) {
  const mouse=(type,p)=>ctx.call('Input.dispatchMouseEvent',{type,...p,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1});
  await ctx.call('Input.dispatchMouseEvent',{type:'mouseMoved',...from,buttons:0});
  await mouse('mousePressed',from);
  if(drag)await mouse('mouseMoved',to);
  await mouse('mouseReleased',to);
}
async function caretCenter(ctx,i){
  const {ui,evaluate,until}=ctx;
  await evaluate(ui(input)+'.setSelectionRange('+i+','+i+')');
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  return until(()=>evaluate(`(()=>{
    const line=document.querySelector('.pdf-inline-caret');
    if(!line)return;
    const b=line.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
    if(document.elementFromPoint(x,y)===${ui(input)})return {x,y};
  })()`),'locate the on-page caret at '+i);
}
export async function checkPdfLocalBoundaryDesktop(ctx) {
  const {hit,call,until,ui,evaluate,shot,project}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A));
  const formatted=async()=>{
    const row=(await preview(ctx)).pages[0].textItems.filter(item=>Math.abs(item.y-264)<.05);
    return row.flatMap(item=>[...item.text].map(ch=>[ch,item.fontName,item.fontSize,item.editorAppearance.color,item.editorAppearance.bold,item.editorAppearance.italic]));
  };
  const base=await formatted();
  const full=letters=>letters.map(x=>x[0]).join('');
  assert.equal(full(base),'Plain BOLD Italic');
  await gesture(ctx,await glyph(ctx,'BOLD ',1));
  await until(()=>evaluate('Boolean(document.querySelector(".pdf-text-block-transform")) && !'+ui(input)),'single click selects the text frame');
  await shot('pdf-L027-object');
  await openText(ctx,'BOLD ',1);
  const start=await caretCenter(ctx,6),end=await caretCenter(ctx,10);
  const bounds=()=>evaluate(ui(input)+'.getBoundingClientRect().toJSON()');
  const frame=await bounds();
  await gesture(ctx,start,end,true);
  await until(()=>evaluate(ui(input)+'.selectionStart===6 && '+ui(input)+'.selectionEnd===10'),'exact in-frame BOLD selection');
  assert.deepEqual(await bounds(),frame);
  await shot('pdf-L027-drag');
  await key(ctx,'Escape',27);
  const expected=base.slice();
  for(const [index,[offset,step,ch,run]] of [[5,1,'M',1],[6,-1,'N',0],[10,1,'Q',2],[11,-1,'R',1]].entries()) {
    const line=full(expected);
    const firstSpace=line.indexOf(' '),secondSpace=line.lastIndexOf(' ');
    const target=run===0?firstSpace:run===2?secondSpace+1:index===0?firstSpace+1:secondSpace;
    const sample=expected[target];
    const first=(await preview(ctx)).pages[0].textItems.find(item=>item.text.includes('BOLD'));
    await openText(ctx,first.text,1);
    assert.equal(await evaluate(ui(input)+'.value'),line);
    const location=await caretCenter(ctx,target-step);
    await gesture(ctx,location);
    await key(ctx,step>0?'ArrowRight':'ArrowLeft',step>0?39:37);
    const range=await until(async()=>{
      const caption=await evaluate(ui(input)+'.selectionStart==='+target+' && '+ui('.pdf-context-range')+'?.textContent');
      return caption && caption.includes(sample[2]+' pt') && caption;
    },'point '+offset+' and move to the style boundary');
    console.log('PDF-L039',target,ch,range);
    assert.ok(range.includes(sample[2]+' pt'));
    if(index===0)assert.match(range,/跟随移动.*Italic/u);
    await call('Input.insertText',{text:ch});
    expected.splice(target,0,[ch,...sample.slice(1)]);
    await until(()=>evaluate('Boolean('+ui('.pdf-inline-page-preview')+')'),'preview before committing '+ch);
    await shot('pdf-L039-'+index);
    await hit('apply '+ch,bar+action('应用改字')+':enabled');
    await until(async()=>await cursor(ctx)===index+1,'commit boundary insertion '+index);
    assert.deepEqual(await formatted(),expected);
    await historyStep(ctx,'撤销',index);
    assert.equal(full(await formatted()),line);
    await historyStep(ctx,'重做',index+1);
    assert.deepEqual(await formatted(),expected);
    const revision=(await preview(ctx)).astRevision.revision;
    await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.dataset.pdfRevision==="'+revision+'"'),'updated hit region '+index);
  }
  assert.deepEqual(readFileSync(join(project,A)),original);
  await saveCopy(ctx,A,'pdf-L039-spaces');
  assert.deepEqual(await formatted(),expected);
  assert.equal(full(expected).split(' ').length,3);
}
export {gesture,glyph,key,openText,historyStep,theme,waitPage};
export async function compactPdfEditor(ctx){
  const {resize,toggleMax,until,evaluate,ui}=ctx;
  const pane='[data-window="editor"] .document-pane';
  if(await evaluate('Math.abs('+ui(pane)+'?.getBoundingClientRect().width-416)<2'))return pane;
  await resize(1280,900);
  await toggleMax(false);
  await until(()=>evaluate('document.querySelector(".dock > .handle.right")!=null'),'restore side docks');
  const [from,to]=await until(()=>evaluate(`(()=>{
    const editor=${ui('[data-window="editor"]')}.getBoundingClientRect(),pane=${ui(pane)}.getBoundingClientRect();
    const divider=[...document.querySelectorAll('.dock > .handle.right')].find(node=>{
      const b=node.getBoundingClientRect();
      return Math.abs(b.right-editor.left)<12 && b.top<editor.bottom && b.bottom>editor.top;
    });
    if(!divider)return;
    const rect=divider.getBoundingClientRect(),p={x:rect.x+rect.width/2,y:(rect.top+rect.bottom)/2};
    if(document.elementFromPoint(p.x,p.y)===divider)return [p,{x:p.x+pane.width-416,y:p.y}];
  })()`),'resize real editor to 416px');
  await gesture(ctx,from,to,true);
  await until(()=>evaluate('Math.abs('+ui(pane)+'.getBoundingClientRect().width-416)<=25'),'compact PDF editor');
  return pane;
}
export async function checkPdfLocalContextDesktop(ctx){
  const {hit,until,ui,evaluate,shot,project,call,toggleMax,resize}=ctx;
  const source=readFileSync(join(project,A));
  await editReady(ctx,A,1);
  const title=async text=>until(()=>evaluate(ui(bar+'.pdf-context-title')+'?.textContent==='+JSON.stringify(text)),'show tool '+text);
  const position=()=>evaluate(`[${ui(status)}.textContent,${ui('.pdf-zoom-status')}.textContent,${ui('.pdf-document')}.scrollTop,${ui('.pdf-document')}.scrollLeft]`);
  const before=await position();
  const pickText=async(word,font)=>{
    await gesture(ctx,await glyph(ctx,word,2));
    await title('文字对象');
    assert.match(await evaluate(ui(bar+'.pdf-context-summary')+'.textContent'),font);
    assert.ok(await evaluate('!document.querySelector(".pdf-image-quick,.pdf-image-dimensions")'));
  };
  const pickImage=async()=>{
    await paperMouse(ctx,224,154);await title('图片编辑');
    assert.equal(await evaluate(ui(bar+'.pdf-image-dimensions input')+'.valueAsNumber'),230);
    assert.equal(await evaluate('Boolean('+ui(input)+'||'+ui('.pdf-text-block-transform')+')'),false);
  };
  await pickText('BOLD ',/23 pt.*#A3211A/u);
  await pickImage();
  await pickText('Italic',/17 pt.*#1F4A94/u);
  await openText(ctx,'Italic',3);
  await call('Input.insertText',{text:'K'});
  await title('文字编辑');
  await until(()=>evaluate('Boolean('+ui('.pdf-inline-page-preview')+' && '+ui(bar+action('应用改字'))+')'),'live preview with an apply action');
  await pointClick(ctx,bar+action('放弃改字'));
  await pickImage();
  await pointClick(ctx,'.pdf-image-quick '+action('裁剪'));
  await title('裁剪图片');
  await pointClick(ctx,bar+action('退出裁剪'));
  await title('图片编辑');
  assert.deepEqual(await position(),before);
  assert.equal(await cursor(ctx),0);
  await shot('pdf-L003-image');
  await pointClick(ctx,'.pdf-image-quick '+action('退出'));
  const pane=await compactPdfEditor(ctx);
  await evaluate(`[...document.querySelectorAll('${selector}')].find(node=>node.textContent==='BOLD ')?.scrollIntoView({block:'center',inline:'center'})`);
  const more=bar+action('更多当前工具');
  const controls=async(...items)=>{
    for(const selector of [bar+'.pdf-context-title',more,...items]){
      const fits=await evaluate(`(()=>{const e=${ui(selector)},b=e?.getBoundingClientRect(),p=${ui(pane)}.getBoundingClientRect();
        return !!b?.width && b.left>=p.left-.5 && b.right<=p.right+.5 && e.contains(document.elementFromPoint(b.x+b.width/2,b.y+b.height/2))})()`);
      assert.ok(fits,selector);
    }
  };
  await pickText('BOLD ',/23 pt/u);
  await controls(bar+action('退出工具'));
  await shot('pdf-L007-fit');
  await openText(ctx,'BOLD ',1).catch(async error=>{
    await shot('pdf-L007-missed');
    console.log('compact focus',await evaluate('[document.activeElement.outerHTML.slice(0,167),document.querySelector(".pdf-context")?.innerText]'));throw error;
  });
  await controls(bar+action('应用改字'),bar+action('放弃改字'));
  await pointClick(ctx,more);
  await until(()=>evaluate(ui(more)+'.getAttribute("aria-expanded")==="true"'),'expand current tool settings');
  await controls(bar+action('应用改字'),bar+action('放弃改字'));
  await shot('pdf-L007-narrow-draft');
  await key(ctx,'Escape',27);
  await until(()=>evaluate('document.activeElement==='+ui(input)),'return to the live text after closing more');
  await pointClick(ctx,bar+action('放弃改字'));
  await pickImage();
  await controls(bar+action('退出工具'));
  await pointClick(ctx,more);
  await controls(bar+action('应用尺寸'),bar+action('退出工具'));
  await shot('pdf-L007-narrow-image');
  await key(ctx,'Escape',27);
  await pointClick(ctx,'.pdf-image-quick '+action('裁剪'));
  await controls(bar+action('退出裁剪'));
  await pointClick(ctx,bar+action('退出裁剪'));
  await title('图片编辑');
  assert.deepEqual(readFileSync(join(project,A)),source);
}
async function paperDrag(ctx,left,top,right,bottom,w=510,h=380,n=1){
  const {ui,evaluate}=ctx;
  const b=await evaluate(ui(stage(n)+' .pdf-surface')+'.getBoundingClientRect().toJSON()');
  const at=(x,y)=>({x:b.left+b.width*x/w,y:b.top+b.height*(1-y/h)});
  await gesture(ctx,at(left,top),at(right,bottom),true);
}
async function waitPage(ctx,n=1){
  const revision=(await preview(ctx,n)).astRevision.revision;
  await ctx.until(()=>ctx.evaluate(ctx.ui(stage(n)+' .pdf-surface')+'?.dataset.pdfRevision==="'+revision+'"'),'fresh page '+n+' revision '+revision);
}
async function placeReview(ctx,kind) {
  await ctx.hit('choose annotation tool',ribbon('在页上添加批注'));
  await ctx.hit('place '+kind,'[role=menuitemradio][aria-label='+JSON.stringify(kind)+']');
  await ctx.until(()=>ctx.evaluate(ctx.ui(bar+'.pdf-context-title')+'?.textContent==='+JSON.stringify(kind)),'announce '+kind);
}
export async function checkPdfLocalObjectsDesktop(ctx){
  const {ui,evaluate,hit,until,shot,call,project}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A));
  const commands=['Local body','Gate note','Box note'];
  const pointer=async(cursor)=>{
    await until(()=>evaluate('getComputedStyle('+ui(page(1))+').cursor==="'+cursor+'"'),'identify the '+cursor+' placement cursor');
  };
  const check=async n=>{
    await until(async()=>await cursor(ctx)===n,'history for '+n);
    await waitPage(ctx);
    const entries=(await annotations(ctx))??[];
    assert.deepEqual(entries.map(item=>[item.subtype,item.contents]),[['Text',commands[1]],['FreeText',commands[2]]].slice(0,Math.max(n-1,0)));
    const lines=await read(ctx);
    const commentText=lines.filter(t=>commands.slice(1).includes(t.text));
    for(const run of commentText){
      console.log('annotation origin',run.text,run.contentSource,run.editTarget?.nodeId);
      assert.match(run.contentSource?.kind??'',/annotation-appearance/u);
      assert.ok(!run.editTarget);
    }
    const body=lines.filter(t=>!t.contentSource?.kind?.includes('annotation-appearance')).map(i=>i.text);
    assert.equal(body.includes(commands[0]),n>0);
    assert.ok(!body.some(t=>commands.slice(1).includes(t)));
  };
  const roundTrip=async n=>{
    await check(n);
    await historyStep(ctx,'撤销',n-1);await check(n-1);
    await historyStep(ctx,'重做',n);await check(n);
  };
  await hit('add native text',ribbon('在页上添加文字'));
  await pointer('text');
  await paperMouse(ctx,301,250);
  await until(()=>evaluate('document.activeElement==='+ui(input)),'type real native text');
  await call('Input.insertText',{text:commands[0]});
  await hit('accept body text',bar+action('应用改字')+':enabled');
  await roundTrip(1);
  await openText(ctx,commands[0],1);await key(ctx,'Escape',27);
  const search=await ctx.host.runtime.dispatch('document.preview',{id:await ctx.activeDocument(),view:'search',query:commands[0]});
  assert.equal(search.content.matches.length,1);
  await hit('switch to annotations',tab('批注'));
  for(const cancel of [true,false]){
    await placeReview(ctx,'便笺');await pointer('copy');
    await paperMouse(ctx,320,300);
    const comment='.form-popover textarea[aria-label="内容"]';
    await until(()=>evaluate('document.activeElement==='+ui(comment)),'place a sticky comment');
    await call('Input.insertText',{text:commands[1]});
    if(cancel) {await key(ctx,'Escape',27);await check(1)}
    else await hit('write note','.form-popover button[type=submit]');
  }
  await roundTrip(2);
  for(const cancel of [true,false]){
    await placeReview(ctx,'文本框批注');await pointer('crosshair');
    await paperDrag(ctx,314,185,461,140);
    await until(()=>evaluate('document.activeElement==='+ui('.pdf-free-text-draft')),'type inside the new FreeText box');
    await call('Input.insertText',{text:commands[2]});
    if(cancel){await key(ctx,'Escape',27);await check(2)}
    else await hit('write the FreeText',action('完成批注编辑')+':enabled');
  }
  await roundTrip(3);
  await hit('inspect the two review entries',ribbon('批注列表'));
  await until(()=>evaluate('document.querySelectorAll(".pdf-review-row").length===2 && Boolean('+ui(cardFor(commands[1]))+' && '+ui(cardFor(commands[2]))+')'),'the two annotation types appear in the list');
  await shot('pdf-L071-two-comments');
  assert.deepEqual(readFileSync(join(project,A)),original);
  await saveCopy(ctx,A,'pdf-L071-three-types');
  const reopened=(await annotations(ctx)).map(item=>[item.subtype,item.contents]);
  assert.deepEqual(reopened,[['Text',commands[1]],['FreeText',commands[2]]]);
  assert.ok((await read(ctx)).some(t=>t.text===commands[0]));
  await shot('pdf-L071-reopened');
}
export const pdfLocalLayersFixtures=[H,A];
export async function checkPdfLocalLayersDesktop(ctx) {
  const {call,hit,ui,evaluate,until,resize,openOffice,shot,project,savedChecklistSamples}=ctx;
  await resize(1520,960);
  await owner(ctx);
  await openOffice(H,page(1));
  const original=readFileSync(join(project,H));
  const inspect='dialog.pdf-print-preview[open] ';
  const path=join(project,H.replace(/\.pdf$/u,'-print.pdf'));
  const {unlinkSync}=await import('node:fs');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  const ready=()=>until(()=>evaluate('Boolean('+ui(inspect+action('导出打印版 PDF')+':enabled')+' && '+ui(inspect+'[data-pdf-print-page="1"] img')+'?.naturalWidth)'),'printed sheet appeared');
  const close=async()=>{await hit('close preview',inspect+action('关闭'));await until(()=>evaluate('!'+ui(inspect.trim())),'close the preview')};
  const print=async(reading=false)=>{
    const control=(reading?'.document-reading-controls ':bar)+action('打印预览');
    await until(()=>evaluate('Boolean('+ui(control+':enabled')+')'),'print command ready');
    await pointClick(ctx,control);
    await ready();
    assert.ok(!existsSync(path));
  };
  async function write(label) {
    await ready();
    await hit('export test print '+label,inspect+action('导出打印版 PDF')+':enabled');
    await until(()=>existsSync(path)&&readFileSync(path).subarray(-120).includes(Buffer.from('%%EOF')),'persist physical print '+label,30000);
    const target=join(savedChecklistSamples,label+'.pdf');
    copyFileSync(path,target);unlinkSync(path);
    assert.match(execFileSync('pdfinfo',[target],{encoding:'utf8'}),/^Pages:\s+2$/mu);
    return execFileSync('pdftoppm',['-r','96','-png',target],{maxBuffer:16777216});
  }
  await print(true);
  const reference=await write('pdf-L139-both');
  await hit('exclude printable comments',inspect+'input[aria-label="打印批注"]');
  const forms=await write('pdf-L139-forms');
  await hit('exclude widgets',inspect+'input[aria-label="打印表单外观"]');
  const bare=await write('pdf-L139-neither');
  await hit('restore only comments',inspect+'input[aria-label="打印批注"]');
  const comments=await write('pdf-L139-comments');
  for(const [a,b] of [[reference,forms],[reference,comments],[bare,forms],[bare,comments]])assert.ok(!a.equals(b));
  await close();
  await hit('enter the actual editable file',action('编辑')+'.document-mode');
  await hit('open form tools',tab('填写并签名'));
  await setFormMode(ctx,true);
  const highlight=bar+action('高亮表单域');
  const paper=()=>evaluate(ui(page(1))+'.toDataURL()');
  const widget=stage(1)+' [data-pdf-form-highlight]';
  await waitPage(ctx);
  await until(()=>evaluate('Boolean('+ui(widget)+' && '+ui(page(1))+'?.width>400 && '+ui(stage(1)+' .pdf-text span')+')'),'field hints on the current paper');
  let lastRaster;
  const compare=await until(async()=>{const current=await paper(); if(current===lastRaster)return current;lastRaster=current},'stable original canvas before overlay toggles');
  for(const enabled of [true,false,true]){
    await hit('toggle highlight',highlight);
    await until(()=>evaluate('Boolean('+ui(widget)+'?.offsetWidth)==='+enabled),'independent highlight '+enabled);
    await until(async()=>await paper()===compare,'field hints leave canvas pixels intact');
  }
  const field=stage(1)+' .pdf-page-widget input[aria-label="Overlapping text field"]';
  await pointClick(ctx,field);
  const outline=()=>evaluate('getComputedStyle('+ui(field)+'.parentElement).outlineColor');
  const dark=await outline();
  await shot('pdf-L113-dark');
  await theme(ctx,true);
  await pointClick(ctx,field);
  assert.equal(await evaluate(ui(field)+'.value'),'Original');
  assert.notEqual(await outline(),dark);
  assert.ok(await paper()===compare);
  await shot('pdf-L113-light');
  await evaluate(ui(field)+'.select()');
  await call('Input.insertText',{text:'Blue proof'});
  await paperMouse(ctx,394,190);
  const entered=async value=>until(async()=>(await getField(ctx,'overlap')).value===value,'field appearance '+value);
  await entered('Blue proof');
  await waitPage(ctx);
  await print();
  const filled=await write('pdf-L113-light-filled');
  assert.ok(!filled.equals(reference));
  await close();
  await theme(ctx,false);
  await pointClick(ctx,field);
  assert.equal(await evaluate(ui(field)+'.value'),'Blue proof');
  await print();
  assert.ok((await write('pdf-L113-dark-filled')).equals(filled));
  await close();
  await historyStep(ctx,'撤销',0);await entered('Original');
  await historyStep(ctx,'重做',1);await entered('Blue proof');
  await historyStep(ctx,'撤销',0);await entered('Original');
  await waitPage(ctx);
  await theme(ctx,true);
  await hit('return to form tools',tab('填写并签名'));
  await setFormMode(ctx,false);
  await waitPage(ctx);
  await until(()=>evaluate('Boolean('+ui(stage(1)+' .pdf-text span')+' && '+ui(stage(1)+' .pdf-surface')+'?.offsetWidth>0)'),'visible form surface');
  await paperMouse(ctx,94,235);
  await shot('pdf-L113-select-for-print');
  await until(()=>evaluate('Boolean('+ui('.pdf-widget-transform-label')+')'),'design handles active');
  await print();
  assert.ok((await write('pdf-L139-design')).equals(reference));
  await close();
  await hit('review mode',tab('批注'));
  await hit('temporarily hide review marks',ribbon('隐藏批注'));
  await until(()=>evaluate('Boolean('+ui(ribbon('显示批注'))+')'),'hide square but retain widget');
  await waitPage(ctx);
  const fields=(await preview(ctx)).formFields;
  assert.equal(fields.find(item=>item.name==='overlap').value,'Original');
  await hit('show original review',ribbon('显示批注'));
  await until(()=>evaluate('Boolean('+ui(ribbon('隐藏批注'))+')'),'restore comments');
  await waitPage(ctx);
  await search(ctx,'Same place',1);
  await print();
  assert.ok((await write('pdf-L139-search')).equals(reference));
  await close();
  assert.equal(await cursor(ctx),0);
  assert.deepEqual(readFileSync(join(project,H)),original);
  await historyStep(ctx,'重做',1);
  await entered('Blue proof');
  await saveCopy(ctx,H,'pdf-L113-filled');
  await entered('Blue proof');
  await closeCurrent(ctx,H);
  await openOffice(A,page(1));
  if(await evaluate('Boolean('+ui(action('编辑')+'.document-mode')+')'))await hit('inspect a file with no form',action('编辑')+'.document-mode');
  await waitPage(ctx);
  assert.ok(await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(action('高亮表单域'))+')).every(b=>b.disabled || !b.getClientRects().length)'));
  await shot('pdf-L113-unavailable');
}
const mixedScan='pdf-ui-mixed-native-ocr-line-20261211.pdf';
export const pdfLocalRegionFixtures=[mixedScan];
export async function checkPdfLocalRegionDesktop(ctx){
  const {evaluate,hit,call,ui,shot,project,valueOf,until}=ctx;
  await editReady(ctx,mixedScan,1);
  let original=readFileSync(join(project,mixedScan));
  const panel='.pdf-ocr-panel ';
  const button=name=>panel+action(name)+':enabled';
  const line=panel+'[data-ocr-page="1"][data-ocr-status="done"] textarea';
  const recognize=async repeat=>{
    await hit('tools',tab('工具'));
    await hit('local OCR',ribbon('扫描识别'));
    const lang=panel+'select[aria-label="识别语言"]';
    await until(()=>evaluate('Boolean('+ui(lang+' option[value="en-US"]')+')'),'local OCR languages');
    await valueOf(lang,'en-US');
    await waitPage(ctx);
    await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.getBoundingClientRect().top >= 0'),'fit PDF for a fresh region');
    await pointClick(ctx,button('框选识别范围'));
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="ocr-area"'),'prioritize area over existing searchable text');
    await until(()=>evaluate(`(()=>{
      const s=${ui(stage(1)+' .pdf-surface')};
      if(!s)return false;
      const b=s.getBoundingClientRect(),p=[[16,257],[423,190]];
      return p.every(([x,y])=>s.closest('.pdf-stage').contains(document.elementFromPoint(b.left+b.width*x/430,b.top+b.height*(1-y/280))));
    })()`),'both corners of the OCR frame are on the live surface');
    await evaluate(`(()=>{
      window.ocrDragWitness=[];
      for(const type of ['pointerdown','pointerup','pointercancel','mousedown','mouseup'])window.addEventListener(type,e=>{
        window.ocrDragWitness.push([type,e.target.className?.toString(),e.clientX,e.clientY,e.target.closest('.pdf-stage')?.dataset.page]);
      },{capture:true,once:true});
    })()`);
    await paperDrag(ctx,16,257,423,190,430,280);
    console.log('drag',repeat,await evaluate('[window.ocrDragWitness,document.querySelector(".pdf-document")?.dataset.pdfDrawing,document.querySelector(".pdf-ocr-region")?.style.cssText]'));
    await shot('pdf-L128-drag-'+repeat);
    await hit('scan only the native/image pair',button('识别选区'));
    await until(()=>evaluate('Boolean('+ui(line)+')'),'one scanned result',60000);
    const items=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(line)+'),e=>e.value)');
    console.log('PDF-L128',repeat,items,await evaluate(ui(panel+'.pdf-ocr-page-source')+'.textContent'));
    assert.deepEqual(items,['SCANNED BRAVO']);
    assert.match(await evaluate(ui(panel+'.pdf-ocr-page-source')+'.textContent'),/已略过原生文字重叠/u);
    if(repeat)assert.match(await evaluate(ui(panel+'.pdf-ocr-overlap')+'?.textContent')||'',/重叠.*替换/u);
    await shot(repeat?'pdf-L128-overlap':'pdf-L128-area');
  };
  const written=async()=>{
    const runs=await read(ctx);
    return runs.filter(item=>item.text==='SCANNED BRAVO').length===1 && runs.filter(item=>item.text==='NATIVE ALPHA').length===1;
  };
  for(let n=1;n<=2;n++){
    const initial=await cursor(ctx);
    await recognize(n===2);
    await hit('write the confirmed search layer',button('写入可搜索文字层'));
    await until(async()=>await cursor(ctx)===initial+1 && await written(),'one native and one OCR line only');
    await historyStep(ctx,'撤销',initial);
    assert.equal(await written(),n===2);
    await historyStep(ctx,'重做',initial+1);
    assert.ok(await written());
    assert.deepEqual(readFileSync(join(project,mixedScan)),original);
    await saveCopy(ctx,mixedScan,'pdf-L128-'+n);
    original=readFileSync(join(project,mixedScan));
    assert.ok(await written());
    await search(ctx,'ALPHA SCANNED BRAVO',1);
    await until(()=>evaluate('getSelection().toString().includes("BRAVO")'),'select through OCR boundary');
    const copied=await evaluate(`(()=>{const data=new DataTransfer();document.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));return data.getData('text/plain')})()`);
    assert.equal(copied,'ALPHA SCANNED BRAVO');
    assert.ok(await evaluate('Boolean('+ui('.document-search-source[data-text-source="mixed"]:not([hidden])')+')'));
    await shot('pdf-L128-copy-'+n);
    if(n===1){
      await hit('close the search results','.pdf-results '+action('关闭查找结果'));
      await hit('fit the saved page before returning to OCR','.document-reading-controls '+action('适应整页'));
      await hit('re-edit the OCR copy',action('编辑')+'.document-mode');
      await hit('return to text targets',tab('编辑'));
    }
  }
}
export async function checkPdfLocalGridRouteDesktop(ctx){
  const {hit,evaluate,ui,until,shot,openOffice,project,resize,valueOf}=ctx;
  const before=readFileSync(join(project,E));
  await resize(1560,934);
  await owner(ctx);
  await openOffice(E,page(1));
  const location=n=>until(()=>evaluate(ui(status)+'?.textContent.startsWith("'+n+' / 6")'),'current page '+n);
  const top='.document-reading-controls ';
  if(await evaluate(ui('.office-nav')+'.hidden'))await hit('open reading sidebar',top+action('缩略图'));
  const nav=n=>'.office-nav [data-office-pdf-page="'+n+'"]';
  await pointClick(ctx,nav(2));await location(2);
  assert.ok(await evaluate('!'+ui('[data-pdf-organizing]')));
  const shape=()=>evaluate(ui(stage(2)+' .pdf-surface')+'.getBoundingClientRect().toJSON()');
  await waitPage(ctx,2);
  const start=await shape();
  await hit('rotate view only',top+action('顺时针旋转视图'));
  await until(async()=>{const x=await shape();return (x.width>x.height)!==(start.width>start.height)},'rotated reading view');
  assert.equal((await preview(ctx,2)).pageSizes[1].rotation??0,0);
  assert.equal(await cursor(ctx),0);
  await shot('pdf-L097-rotation-view');
  await hit('restore the view only',top+action('逆时针旋转视图'));
  await location(2);
  await hit('edit from page ii',action('编辑')+'.document-mode');
  const panes=['.office-nav','.office-properties'];
  const visible=selector=>evaluate('Boolean('+ui(selector)+'?.offsetWidth)');
  for (const show of [false,true]) {
    await hit('toggle navigation and inspector',tab('工具'));
    for(const [i,b] of ['导航窗格','属性窗格'].entries()){
      if(await visible(panes[i])!==show)await hit('toggle '+b,ribbon(b));
      await until(async()=>await visible(panes[i])===show,b+' visible '+show);
    }
    await hit('page tools',tab('页面'));
    const angle='select[aria-label="当前页角度"]';
    await until(()=>evaluate(ui(angle)+'?.selectedOptions[0]?.textContent==="当前页 0°"'),'label the current angle');
    await hit('one step to full page grid',ribbon('多列组织页面'));
    const range=grid+'input[aria-label="选择物理页码"]';
    await until(()=>evaluate(ui(range)+'?.value==="2"'),'start on ii');
    await valueOf(range,'1-2,5');
    for(const dir of ['左','右'])assert.ok(await visible(grid+action(dir+'旋所有选中页')));
    assert.equal(await evaluate(ui(angle)+'.selectedOptions[0].textContent'),'当前页 0°');
    const rows=await evaluate('Array.from(document.querySelectorAll("[data-pdf-grid] [data-office-pdf-page]"),e=>[e.querySelector("small").textContent,e.offsetLeft,e.offsetTop])');
    assert.deepEqual(rows.map(x=>x[0]),['i','ii','DIVIDER','CAL-8','CAL-9','CAL-10']);
    assert.ok(rows[0][1]!==rows[1][1] && rows[0][2]===rows[1][2]);
    await shot('pdf-L094-sidebar-'+show);
    if(show)await pointClick(ctx,card(3),0,2);
    else await pointClick(ctx,grid+action('退出页面网格'));
    await until(()=>evaluate('!'+ui('[data-pdf-grid]')),'exit the grid');
    await location(show?3:2);
    for(const pane of panes)assert.equal(await visible(pane),show);
  }
  await shot('pdf-L094-divider');
  await hit('re-enter organization on divider',ribbon('多列组织页面'));
  await until(()=>evaluate(ui(grid+'input[aria-label="选择物理页码"]')+'?.value==="3"'),'select only physical 3 after going back');
  await pointClick(ctx,grid+action('退出页面网格'));
  await location(3);
  assert.deepEqual(readFileSync(join(project,E)),before);
  assert.equal(await cursor(ctx),0);
}
export const pdfLocalPagerFixtures=[B,A];
export async function checkPdfLocalPagerDesktop(ctx){
  const {hit,evaluate,ui,openOffice,resize,until,project,valueOf,shot}=ctx;
  await resize(1490,930);await owner(ctx);
  const top='.document-reading-controls ';
  const pager=top+'input[type=number]';
  const at=async n=>until(()=>evaluate(ui(pager)+'?.value==="'+n+'" && '+ui(status)+'?.textContent.startsWith("'+n+' /")'),'at '+n);
  for(const file of [B,A]){
    const old=readFileSync(join(project,file));
    await openOffice(file,page(1));
    if(file===B){
      await valueOf(pager,'5');await at(5);
      await pointClick(ctx,top+action('末页'));await at(10);
      for(const name of ['末页','下一页'])assert.ok(await evaluate(ui(top+action(name))+'.disabled'));
      await shot('pdf-L010-last');
      await valueOf(pager,'5');await at(5);
      await pointClick(ctx,top+action('首页'));await at(1);
    }
    for(const name of file===A?['首页','上一页','下一页','末页']:['首页','上一页']){
      assert.ok(await evaluate(ui(top+action(name))+'.disabled'),name);
      await pointClick(ctx,top+action(name));await at(1);
    }
    assert.equal(await cursor(ctx),0);
    assert.deepEqual(readFileSync(join(project,file)),old);
    await shot('pdf-L010-'+(file===A?'sole':'first'));
    if(file===B)await closeCurrent(ctx,file);
  }
}
export async function checkPdfLocalReadingDesktop(ctx){
  const {hit,evaluate,ui,openOffice,resize,until,project,valueOf,shot}=ctx;
  const initial=readFileSync(join(project,E));
  await resize(1536,958);await owner(ctx);await openOffice(E,page(1));
  const top='.document-reading-controls ';
  const button=(name)=>top+action(name);
  const press=name=>pointClick(ctx,button(name));
  const pressed=(name,state=true)=>until(()=>evaluate(ui(button(name))+'?.getAttribute("aria-pressed")==="'+state+'"'),name+'='+state);
  const meter=top+'input[data-zoom]';
  const percent=()=>evaluate('parseFloat('+ui(meter)+'.value)');
  const zoom=async amount=>{
    amount=Number(amount.toFixed(2));
    await until(()=>evaluate(ui(meter)+'.value==="'+amount+'%" && '+ui('.pdf-zoom-status')+'.textContent==="'+amount+'%"'),'top and bottom zoom '+amount);
  };
  const toggled=async()=>{await press('缩略图');await evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))')};
  if(await evaluate(ui('.office-nav')+'.hidden'))await toggled();
  const goto=n=>valueOf(top+'input[type=number]',String(n));
  const current=n=>until(()=>evaluate(ui(status)+'?.textContent.startsWith("'+n+' / 6")'),'reading page '+n);
  await goto(3);await current(3);
  for(const invalid of [7,0,1.5]){
    await goto(invalid);await current(3);
    assert.equal(await evaluate(ui(top+'input[type=number]')+'.value'),'3');
    assert.match(await evaluate('document.querySelector("#notice").textContent'),/1 至 6/);
  }
  await valueOf(meter,'137.5%');await zoom(137.5);await current(3);
  await valueOf(meter,'-8%');await zoom(137.5);
  await shot('pdf-reading-fractional-percent');
  await press('适应整页');
  if(await evaluate(ui(button('连续滚动'))+'.getAttribute("aria-pressed")!=="true"'))await press('连续滚动');
  await pressed('连续滚动');
  await press('对页');
  await pressed('对页');await pressed('连续滚动');
  if(await evaluate(ui(button('独立封面'))+'.getAttribute("aria-pressed")==="true"'))await press('独立封面');
  const pair=async()=>{
    await current(3);
    await until(()=>evaluate('Boolean('+ui(stage(3)+' .pdf-text span')+' && '+ui(stage(4)+' .pdf-text span')+')'),'render both sides of the spread');
    const rects=await evaluate(`[3,4].map(n=>{const e=document.querySelector('.pdf-stage[data-page="'+n+'"] .pdf-surface'),b=e.getBoundingClientRect();return [b.left,b.right,b.width/b.height,e.innerText.slice(0,65)]})`);
    console.log('PDF-L012',rects);
    assert.ok(rects[0][1]<=rects[1][0]+1 && Math.abs(rects[0][2]-612/792)<.001 && Math.abs(rects[1][2]-540/726)<.001);
    return rects;
  };
  const before=await pair();
  await shot('pdf-L011-facing-scroll');
  await press('连续滚动');await pressed('连续滚动',false);await pressed('对页');
  await pair();
  await press('对页');await pressed('对页',false);await pressed('连续滚动',false);
  await press('对页');await pressed('对页');await pair();
  for(const type of ['keyDown','keyUp'])await ctx.call('Input.dispatchKeyEvent',{type,key:'f',code:'KeyF',windowsVirtualKeyCode:70,modifiers:process.platform==='darwin'?4:2});
  await until(()=>evaluate('document.activeElement==='+ui(queryField)),'show search beside the facing pages');
  await pair();
  await hit('close empty pane',panel+action('关闭查找结果'));
  await press('适应宽度');await pressed('适应宽度');
  await pair();await press('适应整页');await pressed('适应整页');
  const after=await pair();
  for(const i of [0,1])assert.ok(Math.abs(before[i][2]-after[i][2])<.002);
  await shot('pdf-L012-facing-fit');
  const title=await evaluate(ui(stage(3)+' .pdf-text span')+'.getBoundingClientRect().toJSON()');
  const view=await evaluate(ui('.pdf-document')+'.getBoundingClientRect().toJSON()');
  assert.ok(title.top>=view.top && title.bottom<=view.bottom);
  const right=stage(4)+' .pdf-text span';
  const needle=await evaluate(ui(right)+'.textContent');
  await doubleClick(ctx,await glyph(ctx,needle,1,right));
  const selected=await evaluate('getSelection().toString().trim()');
  assert.ok(selected && needle.includes(selected));
  await current(4);
  await shot('pdf-L012-right-word');
  await press('对页');await pressed('对页',false);
  await current(4);
  await shot('pdf-U01-023-right-active');
  await goto(3);await current(3);await press('适应宽度');
  const size=await percent();
  await toggled();await until(async()=>await percent()!==size,'recalculate fit at expanded width');
  await toggled();await zoom(size);
  await press('适应整页');
  const scale=await percent();
  await toggled();await pressed('适应整页');await toggled();await zoom(scale);
  await resize(1282,750);
  await until(async()=>await percent()!==scale,'fit to the new window');
  await resize(1536,958);await zoom(scale);
  const compact=ctx.visualWidth===416;
  const slider='.pdf-status-zoom-slider';
  assert.equal(await evaluate(ui(slider)+'.getBoundingClientRect().width>0'),!compact);
  await pointClick(ctx,compact?button('缩小'):action('减小 PDF 显示比例'));await zoom(Math.max(25,scale-10));
  if(compact){
    await valueOf(meter,'179%');await zoom(179);
  }else{
    const box=await evaluate(ui(slider)+'.getBoundingClientRect().toJSON()');
    await gesture(ctx,{x:box.left+box.width*.21,y:box.top+box.height/2},{x:box.left+box.width*.41,y:box.top+box.height/2},true);
  }
  const dragged=await percent();
  assert.ok(dragged>140 && dragged<220);
  await zoom(dragged);
  const divider=stage(3)+' .pdf-text span';
  await evaluate(ui(divider)+'.scrollIntoView({block:"nearest",inline:"center"})');
  await doubleClick(ctx,await glyph(ctx,'Divider',2,divider));
  assert.equal(await evaluate('getSelection().toString().trim()'),'Divider');
  const paperWidth=()=>evaluate(ui(stage(3)+' .pdf-surface')+'.getBoundingClientRect().width');
  const initialWidth=await paperWidth();
  await pointClick(ctx,meter);await evaluate(ui(meter)+'.select()');
  await ctx.call('Input.insertText',{text:'137.5%'});await key(ctx,'Enter',13);
  await zoom(137.5);await current(3);
  const afterWidth=await paperWidth();
  assert.ok(Math.abs(afterWidth-initialWidth*137.5/dragged)<1);
  const hitAfter=await glyph(ctx,'Divider',2,divider);
  await shot('pdf-reading-keyboard-anchor');
  console.log('PDF-U01-011/020',JSON.stringify({dragged,initialWidth,afterWidth,hitAfter,invalidPages:[7,0,1.5],retainedPage:3}));
  await pointClick(ctx,compact?button('放大'):action('增大 PDF 显示比例'));await zoom(147.5);
  await pointClick(ctx,'.pdf-zoom-status');await zoom(100);
  await valueOf(meter,'135%');await zoom(135);
  await pressed('适应整页',false);
  await toggled();await zoom(135);
  await resize(1350,815);await zoom(135);await toggled();await zoom(135);
  const thumb='.office-nav [data-office-pdf-page="4"]';
  const density='.pdf-thumbnail-size';
  const geometry=()=>evaluate(ui(thumb+' .office-pdf-thumbnail')+'.getBoundingClientRect().width');
  const large=await geometry();
  await evaluate(ui(density)+'.focus()');await key(ctx,'Home',36);
  const small=await geometry();
  assert.ok(small<large*.7);await zoom(135);
  await key(ctx,'End',35);await zoom(135);assert.equal(await geometry(),large);
  await evaluate(ui(thumb)+'.scrollIntoView({block:"center"})');
  await pointClick(ctx,thumb);await current(4);
  await zoom(135);
  assert.equal(await evaluate(ui(thumb)+'.getAttribute("aria-current")'),'page');
  console.log('PDF-L013/014/017',scale,dragged,small,large);
  await shot('pdf-L017-thumbnail');
  assert.equal(await cursor(ctx),0);
  assert.deepEqual(readFileSync(join(project,E)),initial);
}
export async function checkPdfLocalKeysDesktop(ctx){
  const {hit,ui,call,evaluate,until,project,shot}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A));
  const tap=async word=>gesture(ctx,await glyph(ctx,word,2));
  const press=async(name,value)=>{
    const b=bar+action(name);
    if(await evaluate(ui(b)+'.getAttribute("aria-pressed")!=="'+value+'"'))await pointClick(ctx,b);
    await until(()=>evaluate(ui(b)+'?.getAttribute("aria-pressed")==="'+value+'"'),name+' '+value);
  };
  const write=async()=>{for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'x',text:type==='keyDown'?'x':'',code:'KeyX',windowsVirtualKeyCode:88})};
  const focus=()=>until(()=>evaluate('document.activeElement==='+ui(input)),'input focus');
  const cancel=async()=>{
    await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(input)),'cancel the native draft');
    assert.equal(await cursor(ctx),0);
  };
  await press('文字边界',true);
  const line=()=>evaluate('getComputedStyle([...document.querySelectorAll("[data-pdf-inline-text-target]")].find(s=>s.textContent==="BOLD ")).outlineStyle');
  assert.equal(await line(),'dashed');
  await press('文字边界',false);
  assert.notEqual(await line(),'dashed');
  await tap('Italic');
  assert.ok(await evaluate('!!'+ui('.pdf-text-block-transform')));
  await shot('pdf-L029-boundary');
  await paperMouse(ctx,224,154);
  await until(()=>evaluate('!!'+ui('.pdf-image-quick')),'select image without candidate boundaries');
  await tap('Italic');
  assert.notEqual(await line(),'dashed');
  await press('键入即编辑',false);
  await write();
  assert.ok(await evaluate('!'+ui(input)));
  assert.equal(await cursor(ctx),0);
  await key(ctx,'F2',113);await focus();
  assert.equal(await evaluate(ui(input)+'.value'),'Plain BOLD Italic');
  await cancel();
  await tap('Italic');
  await press('键入即编辑',true);
  await write();await focus();
  const value=await evaluate(ui(input)+'.value');
  console.log('PDF-L028',value);
  assert.equal(value,'Plain BOLD Itxalic');
  await shot('pdf-L028-type');
  await cancel();
  await openText(ctx,'BOLD ',2);
  const old=await evaluate(ui(input)+'.value');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'f',code:'KeyF',windowsVirtualKeyCode:70,modifiers:process.platform==='darwin'?4:2});
  await until(()=>evaluate('document.activeElement==='+ui(queryField)),'search over existing body input');
  await write();assert.equal(await evaluate(ui(queryField)+'.value'),'x');
  await key(ctx,'Escape',27);await focus();
  assert.equal(await evaluate(ui(input)+'.value'),old);
  await call('Input.imeSetComposition',{text:'文',selectionStart:1,selectionEnd:1});
  await until(()=>evaluate(ui(input)+'.value.includes("文")'),'composing Chinese draft');
  await key(ctx,'Enter',13);
  assert.equal(await cursor(ctx),0);
  assert.equal(await evaluate(ui(input)+'.value.split("文").length'),2);
  await shot('pdf-L024-preedit');
  await call('Input.insertText',{text:'文'});
  await cancel();
  assert.deepEqual(readFileSync(join(project,A)),original);
}
export const pdfLocalToolsFixtures=[A,H];
export async function checkPdfLocalToolsDesktop(ctx){
  const {ui,evaluate,hit,until,project,shot,openOffice}=ctx;
  await editReady(ctx,A,1);
  let origin;
  const tools=async label=>{
    const hand=bar+action('手型工具'),arrow=bar+action('选择工具');
    const pos=await evaluate('['+ui(hand)+','+ui(arrow)+'].map(b=>Math.round(b.getBoundingClientRect().x))');
    console.log('PDF-L002',label,pos);
    if(!origin)origin=pos;
    else assert.deepEqual(pos,origin);
    await pointClick(ctx,hand);
    await until(()=>evaluate(ui(hand)+'.getAttribute("aria-pressed")==="true" && '+ui(arrow)+'.getAttribute("aria-pressed")==="false" && Boolean('+ui('.pdf-document[data-pdf-pan]:not([data-pdf-drawing])')+')'),'hand only in '+label);
    await pointClick(ctx,arrow);
    assert.ok(await evaluate(ui(arrow)+'.getAttribute("aria-pressed")==="true" && !'+ui('.pdf-document[data-pdf-pan],.pdf-document[data-pdf-drawing],.pdf-document[data-pdf-markup]')));
    assert.equal(await cursor(ctx),0);
    await shot('pdf-L002-'+label);
  };
  for(const t of ['开始','编辑','批注']){
    await hit('change command tab',tab(t));
    if(t==='批注')await placeReview(ctx,'便笺');
    await tools(t);
  }
  await hit('switch to editable content',tab('编辑'));
  await until(()=>evaluate('!!'+ui('.pdf-document[data-pdf-tool="content"]:not([data-pdf-pan])')),'active content mode');
  await paperMouse(ctx,224,154);
  await until(()=>evaluate('!!'+ui('.pdf-image-quick')),'image placement controls');
  await shot('pdf-L002-after-mode-switch');
  await hit('picture tools',tab('图片格式'));
  await tools('image');
  await closeCurrent(ctx,A);
  await openOffice(H,page(1));
  if(await evaluate('!!'+ui(action('编辑')+'.document-mode')))await hit('edit H',action('编辑')+'.document-mode');
  await hit('focus body tools on H',tab('编辑'));
  const toggle=bar+action('键入即编辑');
  if(await evaluate(ui(toggle)+'.getAttribute("aria-pressed")!=="true"'))await pointClick(ctx,toggle);
  await hit('fill and sign',tab('填写并签名'));
  await setFormMode(ctx,false);await tools('design');
  await setFormMode(ctx,true);
  const field=stage(1)+' .pdf-page-widget input[aria-label="Overlapping text field"]';
  await pointClick(ctx,field);
  await ctx.call('Input.insertText',{text:'x'});
  assert.ok(await evaluate(ui(field)+'.value.includes("x") && !'+ui(input)));
  await key(ctx,'Escape',27);
  await hit('annotate H',tab('批注'));
  await placeReview(ctx,'文本框批注');
  await paperDrag(ctx,210,180,390,132);
  await until(()=>evaluate('document.activeElement==='+ui('.pdf-free-text-draft')),'direct annotation editing');
  await ctx.call('Input.insertText',{text:'x'});
  assert.ok(await evaluate(ui('.pdf-free-text-draft')+'.value==="x" && !'+ui(input)));
  await key(ctx,'Escape',27);
  assert.equal(await cursor(ctx),0);
}
export async function checkPdfLocalReplaceDesktop(ctx) {
  const {ui,evaluate,hit,until,shot,valueOf,project}=ctx;
  await editReady(ctx,E,1);
  const original=readFileSync(join(project,E));
  await search(ctx,'page',3);
  await hit('require whole words',panel+action('全词匹配'));
  await until(()=>evaluate(ui(panel+action('全词匹配'))+'.getAttribute("aria-pressed")==="true" && '+ui(hits)+'.textContent==="1 / 3"'),'show active whole-word options');
  await hit('clear query',panel+action('清空查询'));
  await until(()=>evaluate('!document.querySelector(".pdf-result-row,.pdf-active-search,.pdf-find-navigation:not([hidden])") && '+ui(queryField)+'.value===""'),'clear all marks, count and controls');
  await shot('pdf-L021-cleared');
  await hit('reset word search',panel+action('全词匹配'));
  await search(ctx,'page',3);
  await pointClick(ctx,panel+action('预览文字替换'));
  const dialog='.pdf-find-replace[open] ';
  const match='.pdf-find-replace-match';
  await until(()=>evaluate('document.querySelectorAll("'+match+'").length===3'),'three native matches');
  await valueOf(dialog+'input[aria-label="替换为"]','pace');
  const captured=await evaluate('Array.from(document.querySelectorAll("'+match+'"),el=>[+el.dataset.page,el.textContent,el.querySelector("input").disabled])');
  console.log('PDF-L023',captured);
  assert.deepEqual(captured.map(x=>x[0]),[2,3,6]);
  for(const n of [1,3]){
    assert.match(captured[n-1][1],/page.*替换为 · pace/iu);
    await pointClick(ctx,dialog+'input[aria-label="确认第 '+n+' 项"]');
  }
  await until(()=>evaluate(ui(dialog+'[role=status]')+'.textContent.startsWith("2 / 3")'),'two confirmations');
  await shot('pdf-L023-confirm');
  const pages=async query=>(await ctx.host.runtime.dispatch('document.preview',{id:await ctx.activeDocument(),view:'search',query})).content.matches.map(m=>m.page??m.pageNumber);
  const check=async changed=>{
    assert.deepEqual(await pages('page'),changed?[3]:[2,3,6]);
    assert.deepEqual(await pages('pace'),changed?[2,6]:[]);
  };
  await pointClick(ctx,dialog+action('替换已确认项目')+':enabled');
  await until(async()=>await cursor(ctx)===1,'one replacement history');
  await check(true);
  await historyStep(ctx,'撤销',0);await check(false);
  await historyStep(ctx,'重做',1);await check(true);
  assert.deepEqual(readFileSync(join(project,E)),original);
  await saveCopy(ctx,E,'pdf-L023-confirmed');
  await check(true);
}
async function selectIndex(ctx,label) {
  await waitPage(ctx);
  await pointClick(ctx,ribbon('插入对象'));
  const item='.popup [role=menuitem][aria-label="'+label+'"],[role=menuitem][aria-label="'+label+'"]';
  const names=await ctx.until(()=>ctx.evaluate(`(()=>{
    const buttons=Array.from(document.querySelectorAll('[role=menuitem]'),e=>e.getAttribute("aria-label")??e.textContent);
    return buttons.length && buttons
  })()`),'native insert menu');
  console.log('PDF-L070',names);
  for(const name of ['文字','图片','形状','表格','图章','便笺和文本框','空白页','签名外观','数字签名'])
    assert.ok(names.some(s=>s.startsWith(name+' · ')),name);
  if(label.startsWith('文字')||label.startsWith('表格'))await ctx.shot('pdf-L070-index');
  await pointClick(ctx,item);
}
export async function checkPdfLocalTableDesktop(ctx){
  const {ui,evaluate,valueOf,hit,until,shot,project}=ctx;
  await editReady(ctx,A,1);
  const old=readFileSync(join(project,A));
  await hit('use home tools',tab('开始'));
  await selectIndex(ctx,'表格 · 正文文字和线条');
  const dialog='dialog.pdf-table-editor[open] ';
  const cell=name=>dialog+'input[aria-label="'+name+'"]';
  await until(()=>evaluate('Boolean('+ui(cell('单元格 1,1'))+')'),'first cell');
  assert.equal(await evaluate('document.querySelectorAll(".pdf-table-cells input").length'),6);
  await valueOf(cell('单元格 1,1'),'cancel');
  await pointClick(ctx,dialog+action('取消'));
  await until(()=>evaluate('!'+ui(dialog.trim())),'cancel the table');
  assert.equal(await cursor(ctx),0);
  await hit('table dialog from the edit tab',ribbon('插入表格'));
  await until(()=>evaluate('Boolean('+ui(cell('单元格 1,1'))+')'),'first table cell');
  const picker=dialog+'.pdf-table-size ';
  const matrix=picker+'.pdf-table-size-grid ';
  const tile=name=>matrix+action(name);
  const spot=name=>evaluate('(()=>{const b='+ui(tile(name))+'.getBoundingClientRect();return {x:b.left+b.width/2,y:b.top+b.height/2}})()');
  await valueOf(cell('行数'),'1');
  await valueOf(cell('列数'),'1');
  await pointClick(ctx,picker+'summary');
  const drag=async(type,pt)=>ctx.call('Input.dispatchMouseEvent',{type,...pt,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  const first=await spot('1 行 × 1 列'),last=await spot('2 行 × 3 列');
  await drag('mousePressed',first);
  await drag('mouseMoved',last);
  await until(()=>evaluate(ui(picker+'output')+'.textContent==="2 行 × 3 列"'),'preview the second row and third column').catch(async error=>{
    console.log('Table picker',first,last,await evaluate('document.elementFromPoint('+last.x+','+last.y+')?.outerHTML.slice(0,170)'));
    await shot('pdf-table-picker-failed');
    throw error;
  });
  assert.equal(await evaluate('document.querySelectorAll(".pdf-table-size-grid [data-selected]").length'),6);
  assert.equal(await evaluate('document.querySelectorAll(".pdf-table-cells input").length'),1);
  await shot('pdf-table-two-by-three');
  await drag('mouseReleased',last);
  await until(()=>evaluate('document.querySelectorAll(".pdf-table-cells input").length===6 && document.activeElement==='+ui(cell('单元格 1,1'))),'drag resolves the two-by-three table and focuses its first cell');
  const contents=['SUN','SEA','SKY'];
  for(const [label,v] of [['行数','2'],['列数','3'],['左侧 X（pt）','54'],['顶部 Y（pt）','127'],['列宽（pt）','67'],
      ['单元格 1,1',contents[0]],['单元格 1,3',contents[1]],['单元格 2,2',contents[2]]]){
    if(label.startsWith('单元格')){
      await pointClick(ctx,cell(label));
      await ctx.call('Input.insertText',{text:v});
    } else await valueOf(cell(label),v);
  }
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".pdf-table-cells input"),c=>c.value)'),['SUN','','SEA','','SKY','']);
  await pointClick(ctx,cell('单元格 2,3'));
  await key(ctx,'Tab',9);
  assert.equal(await evaluate('document.activeElement==='+ui(dialog+action('写入页面'))),true);
  assert.equal(await cursor(ctx),0);
  await shot('pdf-L072-grid');
  await pointClick(ctx,dialog+action('写入页面'));
  await until(()=>evaluate('!'+ui(dialog.trim())+' || '+ui('.pdf-table-error')+'?.textContent'),'apply table or explain');
  if(await evaluate('!!'+ui(dialog.trim())))throw Error(await evaluate(ui('.pdf-table-error')+'.textContent'));
  const check=async exists=>{
    const lines=await read(ctx);
    assert.deepEqual(lines.filter(t=>contents.includes(t.text)).map(t=>t.text),exists?contents:[]);
    assert.ok(!lines.some(t=>t.text==='cancel'));
    if(exists)assert.ok(lines.filter(t=>contents.includes(t.text)).every(t=>t.editTarget));
    assert.equal((await annotations(ctx))?.length??0,0);
  };
  await until(async()=>await cursor(ctx)===1,'one table history step');
  await check(true);
  await historyStep(ctx,'撤销',0);await check(false);
  await historyStep(ctx,'重做',1);await check(true);
  assert.deepEqual(old,readFileSync(join(project,A)));
  const target='pdf-L072-table';
  await saveCopy(ctx,A,target);await check(true);
  const evidence=execFileSync(process.env.MOKREW_PDF_PYTHON,['-c',`import sys,pikepdf
with pikepdf.open(sys.argv[1]) as doc:
 page=doc.pages[0]
 rects=[]
 path=[]
 for args,op in pikepdf.parse_content_stream(page):
  name=str(op)
  if name=="m":path=[tuple(map(float,args))]
  if name=="l":path.append(tuple(map(float,args)))
  if name=="f" and len(path)==4:
   (x,y),(x1,y1),(x2,y2),(x3,y3)=path
   assert x3==x and y1==y and x1==x2 and y2==y3
   rects.append([x,y,x1-x,y2-y])
   path=[]
 print(rects)
 assert sum(1 for x,y,w,h in rects if abs(x-54)<.01 and abs(w-201)<.01 and abs(h-.75)<.01)==3
 assert sum(1 for x,y,w,h in rects if abs(y-87)<.01 and abs(w-.75)<.01 and abs(h-40)<.01)==4`,join(ctx.savedChecklistSamples,target+'.pdf')],{encoding:'utf8'});
  console.log('PDF-L072 native rule rectangles',evidence);
  await shot('pdf-L072-reopened');
  await hit('re-edit saved page',action('编辑')+'.document-mode');
  await hit('use content tools',tab('编辑'));
  await openText(ctx,'SUN',1);
  assert.equal(await evaluate(ui(input)+'.value'),'SUN');
  assert.equal(await evaluate('document.querySelectorAll(".pdf-table-cells").length'),0);
  await shot('pdf-table-sun-native-text');
  await key(ctx,'Escape',27);
  await openText(ctx,'SEA',1);
  assert.equal(await evaluate(ui(input)+'.value'),'SEA');
  await key(ctx,'Escape',27);
}
const menuItem=name=>'[role=menuitem][aria-label="'+name+'"]';
export { expose as exposePdfRibbonCommand, search as searchPdfText, selectWidget, saveSettings };
async function expose(ctx,name){
  const {evaluate,ui,until}=ctx;
  const selector=action(name);
  const state=await until(()=>evaluate(`(()=>{
    const b=${ui(ribbon(name))},slot=b?.closest('.office-group-slot');
    return slot?{caption:b.closest('[role=group]').getAttribute('aria-label'),hidden:slot.inert,compact:slot.dataset.officeGroup==='compact'}:null;
  })()`),'locate ribbon command '+name);
  if(state.hidden){
    await pointClick(ctx,'.document-ribbon .office-group-overflow');
    await pointClick(ctx,menuItem(state.caption));
  } else if(state.compact)await pointClick(ctx,'.office-group-trigger[aria-label="'+state.caption+'"]');
  const control=(state.hidden||state.compact?'.office-group-popup ':'.document-ribbon ')+selector;
  await until(()=>evaluate('Boolean('+ui(control)+'?.offsetWidth)'),'real exposed command '+name);
  return control;
}
export async function checkPdfLocalSplitDesktop(ctx){
  const {hit,ui,until,evaluate,shot,project}=ctx;
  await editReady(ctx,A,1);
  const old=readFileSync(join(project,A));
  const tool=()=>evaluate('Object.assign({},document.querySelector(".pdf-document").dataset)');
  const closed=async()=>{
    await key(ctx,'Escape',27);
    if(await evaluate('Boolean(document.querySelector(".office-group-popup"))'))await key(ctx,'Escape',27);
  };
  for(const [command,arrow,entry,target] of [
    ['添加图片','更多图片插入方式','在页上放置图片','.path-picker[open]'],
    ['链接编辑模式','更多链接操作','在页上创建链接','.pdf-document[data-pdf-tool=link]'],
    ['插入矢量形状','更多正文形状','椭圆','.form-popover'],
    ['高亮','更多高亮方式','区域高亮','.pdf-document[data-pdf-markup=Highlight]'],
  ]){
    await hit('choose tab for '+command,tab(command==='高亮'?'批注':'编辑'));
    const before=await tool();
    const toggle=await expose(ctx,arrow);
    await pointClick(ctx,toggle);
    await until(()=>evaluate('Boolean('+ui(menuItem(entry))+')'),'show alternatives for '+command);
    assert.deepEqual(await tool(),before);
    await shot('pdf-L005-'+command);
    await closed();
    assert.deepEqual(await tool(),before);
    await pointClick(ctx,await expose(ctx,command));
    await until(()=>evaluate('Boolean('+ui(target)+')'),'primary action '+command);
    if(command==='链接编辑模式')await hit('leave link tool',bar+action('退出工具'));
    else await closed();
    if(await evaluate('Boolean(document.querySelector(".office-group-popup"))'))await key(ctx,'Escape',27);
    assert.equal(await cursor(ctx),0);
  }
  assert.deepEqual(readFileSync(join(project,A)),old);
}
export async function checkPdfLocalIndexDesktop(ctx){
  const {hit,ui,until,evaluate,shot,project}=ctx;
  await editReady(ctx,A,1);
  const old=readFileSync(join(project,A));
  for(const [name,target] of [
    ['文字 · 页面正文','[data-pdf-drawing=text-area]'],
    ['图片 · 页面正文','.path-picker[open]'],
    ['表格 · 正文文字和线条','.pdf-table-editor[open]'],
    ['形状 · 页面正文','.form-popover'],
    ['图章 · 批注','.pdf-stamp-gallery'],
    ['便笺和文本框 · 批注','[role=menuitemradio][aria-label="便笺"]'],
    ['空白页 · 页面结构','.pdf-page-import-preview[open]'],
    ['签名外观 · 页面正文',menuItem('输入签名外观')],
  ]){
    await hit('return to the home tab',tab('开始'));
    await selectIndex(ctx,name);
    await until(()=>evaluate('Boolean('+ui(target)+')'),'open the '+name+' workflow');
    await shot('pdf-L070-'+name.split(' ')[0]);
    await key(ctx,'Escape',27);
    if(await evaluate('!!document.querySelector(".office-group-popup")'))await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(target)),'dismiss the '+name+' workflow');
    assert.equal(await cursor(ctx),0);
  }
  assert.deepEqual(readFileSync(join(project,A)),old);
}
const F='pdf-57-canal-shared-image-occurrences.pdf';
const greenPic='picture-57-emerald-plum.png',waterPic='picture-57-clearwater.png';
export const pdfLocalPhotosFixtures=[F,greenPic,waterPic];
async function stateOfPhotos(ctx,n=1) {
  return (await preview(ctx,n)).pages[0].images.map(({name,transform,opacity,editableCrop,editablePlacement})=>({name,transform,opacity,editableCrop,editablePlacement}));
}
export async function checkPdfLocalRotateDesktop(ctx) {
  const {hit,evaluate,ui,until,valueOf,shot,project}=ctx;
  await editReady(ctx,F,1);
  const original=readFileSync(join(project,F));
  const baseline=await stateOfPhotos(ctx),other=await stateOfPhotos(ctx,2);
  const ready=async()=>{
    await waitPage(ctx);
    await until(()=>evaluate('!!'+ui('.pdf-image-transform polygon')),'current image frame');
  };
  const inspect=async(n,angle,alpha,flipped,reopened=false)=>{
    await until(async()=>await cursor(ctx)===n,'image edit '+n);
    const [im,copy]=await stateOfPhotos(ctx);
    const p=im.editablePlacement;
    console.log('PDF-L067',n,p,im.opacity);
    assert.equal(Math.round(p.rotation??0),angle);
    assert.ok(Math.abs((im.opacity??1)-alpha)<.001);
    assert.equal(Boolean(p.flipX),flipped);
    assert.deepEqual(copy,baseline[1]);
    assert.deepEqual(await stateOfPhotos(ctx,2),other);
    if(reopened)return;
    await ready();
    const summary=await until(()=>evaluate(ui(bar+'.pdf-context-summary')+'?.textContent'),'image rotation summary').catch(async error=>{
      await shot('pdf-L067-issue');throw error;
    });
    assert.ok(summary.includes(angle+'°') && summary.includes(Math.round(alpha*100)+'%') && summary.includes(flipped?'已水平翻转':'未翻转'),summary);
    const b=await evaluate(`(()=>{
      const rect=${ui('.pdf-image-transform polygon')}.getBoundingClientRect();
      const page=${ui(stage(1)+' .pdf-surface')}.getBoundingClientRect();
      return [rect.width/page.width*520,rect.height/page.height*370];
    })()`);
    assert.ok(Math.abs(b[0]-(angle?60:100))<2 && Math.abs(b[1]-(angle?100:60))<2,'rotated outline '+b);
    await shot('pdf-L067-state-'+n);
  };
  const picture=async name=>{
    await hit('picture tab',tab('图片格式'));
    await hit('change '+name,ribbon(name)+':enabled');
  };
  await paperMouse(ctx,95,216,1,520,370);
  await inspect(0,0,1,false);
  await picture('逆时针旋转图片');
  await inspect(1,90,1,false);
  await picture('图片不透明度');
  await valueOf('.form-popover input[aria-label="不透明度（%）"]','58');
  await hit('apply only the opacity','.form-popover button[type=submit]');
  await inspect(2,90,.58,false);
  await picture('水平翻转图片');
  await inspect(3,90,.58,true);
  for(const [n,dir] of [[2,'撤销'],[1,'撤销'],[0,'撤销'],[1,'重做'],[2,'重做'],[3,'重做']]){
    await historyStep(ctx,dir,n);
    await inspect(n,n?90:0,n>=2?.58:1,n===3);
  }
  assert.deepEqual(readFileSync(join(project,F)),original);
  await saveCopy(ctx,F,'pdf-L067-rotated');
  await inspect(0,90,.58,true,true);
}
async function choosePicture(ctx,name){
  const {hit,ui,until,evaluate,project}=ctx;
  const picker='.path-picker[open] ';
  await hit('choose '+name,picker+'.path-picker-row[data-path='+JSON.stringify(join(project,name))+']');
  await hit('confirm image',picker+action('确认')+':enabled');
  await until(()=>evaluate(ui('.pdf-image-replacement[open] img.pdf-image-replacement-preview:not([hidden])')+'?.naturalWidth>0'),'image rendered');
}
export async function checkPdfLocalSwapDesktop(ctx) {
  const {ui,hit,until,evaluate,valueOf,shot,project}=ctx;
  await editReady(ctx,F,1);
  const original=readFileSync(join(project,F));
  const base=await stateOfPhotos(ctx),other=await stateOfPhotos(ctx,2);
  const dialog='.pdf-image-replacement[open] ';
  const frame=dialog+'img.pdf-image-replacement-preview:not([hidden])';
  let n=0;
  for(const name of [greenPic,waterPic,greenPic]){
    await paperMouse(ctx,280,206,1,520,370);
    await pointClick(ctx,'.pdf-image-quick '+action('替换'));
    await choosePicture(ctx,name);
    const urls=[await evaluate(ui(frame)+'.src')];
    for (const fit of ['contain','cover']){
      await valueOf(dialog+'select[aria-label="替换适配"]',fit);
      urls.push(await until(()=>evaluate('!'+ui(dialog.trim())+'?.hasAttribute("aria-busy") && '+ui(frame)+'?.naturalWidth>0 && '+ui(frame)+'.src'),'preview '+fit));
      await shot('pdf-L068-'+n+'-'+fit);
    }
    console.log('PDF-L068',name,new Set(urls).size);
    // F is 100 × 60. The 100 × 60 source has the same aspect ratio, the 80 × 50 one does not.
    if(name===greenPic)assert.equal(new Set(urls).size,1);
    else assert.ok(urls[1]!==urls[2],'fit and fill should produce distinct preview pixels');
    if(++n<3){
      await hit('cancel replacement',dialog+action('取消'));
      await until(()=>evaluate('!'+ui(dialog.trim())),'close preview');
      assert.equal(await cursor(ctx),0);
      assert.deepEqual(await stateOfPhotos(ctx),base);
    } else await hit('apply one replacement',dialog+action('应用图片替换')+':enabled');
  }
  await until(async()=>await cursor(ctx)===1,'one replace transaction');
  const replaced=await stateOfPhotos(ctx);
  assert.notEqual(replaced[1].name,base[1].name);
  assert.deepEqual(replaced[0],base[0]);assert.deepEqual(await stateOfPhotos(ctx,2),other);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await stateOfPhotos(ctx),base);
  await historyStep(ctx,'重做',1);assert.deepEqual(await stateOfPhotos(ctx),replaced);
  assert.deepEqual(readFileSync(join(project,F)),original);
  await saveCopy(ctx,F,'pdf-L068-cover');
  assert.deepEqual(await stateOfPhotos(ctx),replaced);
  assert.deepEqual(await stateOfPhotos(ctx,2),other);
}
const reviewAuthor=list+'select[aria-label="筛选作者"]';
const sortComments=list+'select[aria-label="批注排序"]';
const filterComments=list+'input[aria-label="搜索批注"]';
const resetComments=list+action('清除批注筛选');
const pinCaption='Check gate clearance';
const squareCaption='Handoff outline';
const lastCaption='Check scale label';
async function reviewFilter(ctx,value){
  await pointClick(ctx,filterComments);
  await ctx.evaluate(ctx.ui(filterComments)+'.select()');
  await ctx.call('Input.insertText',{text:value});
}
export async function checkPdfLocalReviewScopeDesktop(ctx){
  const {hit,evaluate,ui,until,shot,project,valueOf}=ctx;
  await openReview(ctx);
  const source=readFileSync(join(project,C));
  const initial=await annotations(ctx);
  const expect=async(count,expanded)=>{
    for(const n of [1,2]){
      const label=await until(()=>evaluate(ui(reviewCount(n))+'?.textContent'),'page '+n+' counts');
      assert.ok(label.includes(count+' / 2'),label);
      assert.equal(await evaluate(ui(reviewCount(n))+'.getAttribute("aria-expanded")'),String(n===2||expanded));
    }
  };
  await expect(2,true);
  await hit('collapse page one',reviewCount(1));
  await expect(2,false);
  await valueOf(reviewAuthor,'Ada');
  await expect(1,false);
  assert.ok(await evaluate('!!'+ui(cardFor(two))+' && !'+ui(cardFor(squareCaption))));
  await shot('pdf-L086-ada');
  await hit('clear author, keep the open groups',resetComments);
  await expect(2,false);
  await hit('expand page one',reviewCount(1));
  await expect(2,true);
  const mark=async name=>{
    const row=list+cardFor(name);
    await evaluate(ui(row)+'.scrollIntoView({block:"nearest"})');
    await pointClick(ctx,row,process.platform==='darwin'?4:2);
    await until(()=>evaluate(ui(row)+'?.getAttribute("aria-pressed")==="true"'),'select '+name);
  };
  await mark(pinCaption);
  await mark(lastCaption);
  const selection=list+'.pdf-review-batch [role=status]';
  const get=()=>evaluate(ui(selection)+'?.textContent');
  await until(async()=> (await get())?.startsWith('2 '),'two editable choices');
  await valueOf(reviewAuthor,'Ada');
  const scope=await get();
  console.log('PDF-L091 scope',scope);
  assert.match(scope,/^1 .*显示 2 条，已选 2 条.*折叠的 1 条/u);
  await pointClick(ctx,list+action('删除选中批注')+':enabled');
  await until(()=>evaluate('!!'+ui(menuItem('删除 1 条批注'))),'only one in scope');
  assert.match(await evaluate(ui(menuItem('删除 1 条批注'))+'.closest(".menu").innerText'),/第 1 页/u);
  await shot('pdf-L091-excluded');
  await key(ctx,'Escape',27);
  await hit('bring back the selection',resetComments);
  assert.ok((await get()).startsWith('2 '));
  for(const name of [pinCaption,lastCaption])assert.equal(await evaluate(ui(list+cardFor(name))+'.getAttribute("aria-pressed")'),'true');
  await hit('clear both choices',list+action('清除批注多选'));
  await valueOf(reviewAuthor,'Ada');
  await reviewFilter(ctx,'not-an-annotation-1842');
  await until(()=>evaluate(ui(list+'.pdf-review-empty')+'?.textContent==="没有符合条件的批注"'),'explicit no matches');
  assert.equal(await evaluate(ui(reviewAuthor)+'.value'),'Ada');
  await shot('pdf-L090-filtered');
  await pointClick(ctx,resetComments);
  await expect(2,true);
  assert.equal(await cursor(ctx),0);
  assert.deepEqual(await annotations(ctx),initial);
  assert.deepEqual(readFileSync(join(project,C)),source);
}
export async function checkPdfLocalReviewEmptyDesktop(ctx){
  const {hit,evaluate,ui,until,shot}=ctx;
  await editReady(ctx,A,1);
  await hit('comment tab',tab('批注'));await hit('open the empty list',ribbon('批注列表'));
  await until(()=>evaluate(ui(list+'.pdf-review-empty')+'?.textContent==="当前文档没有可显示的批注"'),'explicit empty document');
  assert.ok(await evaluate(ui(list+action('删除选中批注'))+'.disabled'));
  await shot('pdf-L090-empty');
  assert.equal(await cursor(ctx),0);
}
export async function checkPdfLocalReviewTimeDesktop(ctx){
  const {hit,evaluate,ui,call,until,shot,project,valueOf}=ctx;
  await openReview(ctx);
  const original=readFileSync(join(project,C));
  const unknown=async()=>{
    const first=(await annotations(ctx)).filter(row=>row.contents!=='Local clock sample');
    assert.equal(first.length,4);
    for(const item of first)assert.ok(!item.modifiedAt && !item.createdAt);
  };
  await unknown();
  const rows=()=>evaluate('Array.from(document.querySelectorAll(".pdf-review-row"),b=>[b.getAttribute("aria-label"),b.querySelector(".muted")?.textContent])');
  const initial=await rows();
  for(const [,title] of initial)assert.doesNotMatch(title,/\d+[/年-]\d+/u);
  await valueOf(sortComments,'time');
  assert.deepEqual(await rows(),initial);
  await shot('pdf-L089-undated');
  await placeReview(ctx,'便笺');
  await paperMouse(ctx,410,478,1,612,792);
  const input='.form-popover textarea[aria-label="内容"]';
  await until(()=>evaluate('document.activeElement==='+ui(input)),'type a new note');
  await call('Input.insertText',{text:'Local clock sample'});
  await hit('submit one note','.form-popover button[type=submit]');
  await until(async()=>await cursor(ctx)===1,'one new note');
  await unknown();
  await historyStep(ctx,'撤销',0);await unknown();
  await historyStep(ctx,'重做',1);await unknown();
  assert.deepEqual(readFileSync(join(project,C)),original);
  await saveCopy(ctx,C,'pdf-L089-note');
  await unknown();
  await hit('re-enter review',action('编辑')+'.document-mode');
  await hit('show review',tab('批注'));await hit('restore review index',ribbon('批注列表'));
  await until(()=>evaluate('document.querySelectorAll(".pdf-review-row").length===5'),'five review items');
  await valueOf(sortComments,'time');
  const after=await rows();
  console.log('PDF-L089',after);
  assert.deepEqual(after.filter(([name])=>name!=='Local clock sample'),initial);
  await shot('pdf-L089-reopened');
}
export async function checkPdfLocalReviewFocusDesktop(ctx){
  const {hit,evaluate,ui,until,call,shot,project,valueOf}=ctx;
  await openReview(ctx);
  const source=readFileSync(join(project,C));
  const initial=await annotations(ctx);
  await valueOf(reviewAuthor,'Ada');
  await hit('select the first note',cardFor(pinCaption));
  const answer=list+'.pdf-card-reply';
  const startReply=async()=>{
    await until(()=>evaluate('!!'+ui(cardFor(pinCaption)+'[aria-current=true]')+' && !!'+ui(stage(1)+' .pdf-selected-annotation')),'select the note on the active sheet');
    await pointClick(ctx,answer);
  };
  await startReply();
  const body='dialog.pdf-review-reply[open] textarea';
  await until(()=>evaluate('document.activeElement==='+ui(body)),'focus on a new reply').catch(async err=>{
    await shot('pdf-L088-focus-issue');throw new Error(err.message+await evaluate('[document.activeElement.outerHTML.slice(0,130),!!'+ui(body)+']'));
  });
  await call('Input.insertText',{text:'Hold until clearance'});
  await pointClick(ctx,action('保留草稿并返回'));
  const request=await ctx.host.runtime.dispatch('document.preview',{id:await ctx.activeDocument(),view:'search',query:'lift'});
  assert.ok(request.content.matches.length);
  await search(ctx,'lift',request.content.matches.length);
  assert.equal(await evaluate(ui(reviewAuthor)+'.value'),'Ada');
  await shot('pdf-L088-ada-lift');
  await hit('clear the text only',panel+action('清空查询'));
  await hit('return to page one note',cardFor(pinCaption));
  await waitPage(ctx);
  await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.getBoundingClientRect().top>=0'),'page one');
  await paperMouse(ctx,440,395,1,612,792);
  await until(()=>evaluate('!!'+ui(list+'.pdf-review-excluded:not([hidden])')),'notice about the filtered square');
  assert.equal(await evaluate(ui(reviewAuthor)+'.value'),'Ada');
  await shot('pdf-L088-out-of-view');
  await hit('show the selected square',resetComments);
  await until(()=>evaluate('!!'+ui(cardFor(squareCaption)+'[aria-current=true]')),'filter reset on square');
  await hit('close search',panel+action('关闭查找结果'));
  await hit('original note',cardFor(pinCaption));await startReply();
  await until(()=>evaluate(ui(body)+'?.value==="Hold until clearance"'),'keep text while switching');
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  assert.equal(await evaluate('document.activeElement==='+ui(body)+'&&'+ui(body)+'?.value==="Hold until clearance"'),true);
  await hit('discard reply','dialog.pdf-review-reply[open] '+action('取消'));
  await until(()=>evaluate('!'+ui(body)),'discard the restored reply');
  await startReply();
  await until(()=>evaluate('document.activeElement==='+ui(body)+'&&'+ui(body)+'?.value===""'),'discarded reply stays empty');
  await hit('close empty reply','dialog.pdf-review-reply[open] '+action('取消'));
  assert.equal(await cursor(ctx),0);
  assert.deepEqual(await annotations(ctx),initial);
  assert.deepEqual(readFileSync(join(project,C)),source);
}
async function annotationText(ctx,value,selector='.form-popover input'){
  const {until,evaluate,ui,hit,call}=ctx;
  await until(()=>evaluate('!!'+ui(selector)),'annotation contents input');
  await pointClick(ctx,selector);
  await call('Input.insertText',{text:value});
  await hit('submit the annotation','.form-popover button[type=submit]');
}
async function readyStep(ctx,count){
  await ctx.until(async()=>await cursor(ctx)===count,'history at '+count);
  await waitPage(ctx);
}
const joinedPageText=async ctx=>(await read(ctx)).map(r=>r.text).join('');
export async function checkPdfLocalSuggestDesktop(ctx){
  const {hit,ui,evaluate,until,shot,project}=ctx;
  await openReview(ctx);
  const actual=readFileSync(join(project,C)),original=await joinedPageText(ctx),old=await annotations(ctx);
  await hit('restore selectable text scale','.pdf-zoom-status');
  await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="100%"'),'unscaled suggestion glyphs');
  assert.ok(original.includes('gate'));
  await dragLine(ctx,1,'gate');
  assert.equal(await evaluate('window.getSelection().toString()'),'gate');
  await hit('mark word as a replacement',ribbon('替换符')+':enabled');
  await annotationText(ctx,'dock');
  await readyStep(ctx,1);
  const verify=async()=>{
    const rows=await annotations(ctx);
    const caret=rows.find(i=>i.intent==='Replace'),line=rows.find(i=>i.intent==='StrikeOutTextEdit');
    assert.equal(caret?.subtype,'Caret');assert.equal(caret.contents,'dock');
    assert.equal(line?.subtype,'StrikeOut');assert.equal(line.replyType,'Group');
    assert.ok(caret.ref && line.inReplyToRef===caret.ref && line.quadPoints.length===8);
    assert.equal(rows.length,6);
    assert.equal(await joinedPageText(ctx),original);
    console.log('PDF-L081 group',caret.ref,line.inReplyToRef,caret.rect,line.quadPoints);
    return caret;
  };
  await verify();
  const card=list+'[data-excerpt="gate"]';
  await until(()=>evaluate(ui(card)+'?.textContent.includes("dock")'),'review card includes original text and suggestion');
  await shot('pdf-L081-gate-dock');
  await historyStep(ctx,'撤销',0);assert.deepEqual(await annotations(ctx),old);
  await historyStep(ctx,'重做',1);await verify();
  await hit('locate the replacement',card);
  await hit('delete the whole suggestion',ribbon('删除当前批注')+':enabled');
  await readyStep(ctx,2);
  assert.deepEqual(await annotations(ctx),old);
  await historyStep(ctx,'撤销',1);await verify();
  await historyStep(ctx,'重做',2);assert.deepEqual(await annotations(ctx),old);
  await waitPage(ctx);
  await hit('independent strikeout',ribbon('删除线'));
  await dragLine(ctx,1,'gate');await readyStep(ctx,3);
  const single=await annotations(ctx);
  assert.equal(single.length,5);assert.equal(single.filter(i=>i.subtype==='StrikeOut' && !i.inReplyToRef).length,1);
  await shot('pdf-L081-only-line');
  await historyStep(ctx,'撤销',2);await historyStep(ctx,'撤销',1);
  await verify();
  assert.deepEqual(readFileSync(join(project,C)),actual);
  await saveCopy(ctx,C,'pdf-L081-replace');
  await verify();
}
export async function checkPdfLocalCaretDesktop(ctx){
  const {ui,evaluate,hit,until,shot,project}=ctx;
  await editReady(ctx,A,1);
  const actual=readFileSync(join(project,A)),original=await joinedPageText(ctx);
  const place=async(x,y,text)=>{
    await hit('start a glyph caret',ribbon('插字符号'));
    await until(()=>evaluate('!!document.querySelector("[data-pdf-drawing=annotation-point]")'),'point placement');
    await paperMouse(ctx,x,y);
    if(text)await annotationText(ctx,text);
    else {
      await until(()=>evaluate('!!document.querySelector(".form-popover input")'),'cancel at a gap');
      await key(ctx,'Escape',27);
    }
  };
  await hit('comments',tab('批注'));
  await hit('show review cards',ribbon('批注列表'));
  await place(101,270);assert.equal(await cursor(ctx),0);
  await place(101,270,'strong');await readyStep(ctx,1);
  await place(346,114,'between');await readyStep(ctx,2);
  const verify=async n=>{
    const items=await annotations(ctx);
    console.log('PDF-L082',items.map(a=>[a.subtype,a.contents,a.rect]));
    assert.equal(items.length,n);
    for(const i of items) {
      assert.equal(i.subtype,'Caret');
      const [x,y,u,v]=i.rect,cx=(x+u)/2,cy=y+.78*(v-y);
      if(i.contents==='strong'){
        assert.ok(Math.abs(cx-100.02)<1 && Math.abs(cy-264)<1);
      } else {
        assert.equal(i.contents,'between');
        assert.ok(Math.abs((cx-306)*.515038-(cy-83)*.857167)<1);
        assert.ok(cx>333 && cx<357);
      }
    }
    assert.equal(await joinedPageText(ctx),original);
  };
  await verify(2);await shot('pdf-L082-pair');
  await historyStep(ctx,'撤销',1);await verify(1);
  await historyStep(ctx,'撤销',0);await verify(0);
  await historyStep(ctx,'重做',1);await historyStep(ctx,'重做',2);await verify(2);
  await hit('home tab navigation tools',tab('开始'));
  await hit('rotate only the view',ribbon('顺时针旋转视图'));
  await hit('return to comments',tab('批注'));
  await until(()=>evaluate('!!'+ui(cardFor('between'))),'retain review on rotation');
  for(const caption of ['between','strong']){
    await hit('locate '+caption,cardFor(caption));
    await until(()=>evaluate('!!'+ui(cardFor(caption)+'[aria-current=true]')+' && !!document.querySelector(".pdf-selected-annotation")'),'anchor after rotation');
    await shot('pdf-L082-turn-'+caption);
  }
  await hit('navigation tools',tab('开始'));
  await hit('restore the view',ribbon('逆时针旋转视图'));
  assert.deepEqual(readFileSync(join(project,A)),actual);
  await saveCopy(ctx,A,'pdf-L082-caret');
  await verify(2);
}
export async function checkPdfLocalCalloutDesktop(ctx){
  const {ui,evaluate,hit,until,shot,project}=ctx;
  await openReview(ctx);
  const actual=readFileSync(join(project,C)),initial=await annotations(ctx),original=await joinedPageText(ctx);
  if(ctx.visualWidth===416)await hit('hide the list to expose the callout area',ribbon('批注列表'));
  await hit('start callout',ribbon('指示批注'));
  const drawing=async mode=>until(()=>evaluate('!!document.querySelector("[data-pdf-drawing=annotation-'+mode+']")'),'placement of '+mode);
  await drawing('point');
  await evaluate(ui(stage(1)+' .pdf-surface')+'.scrollIntoView({block:"center",inline:"center"})');
  await until(()=>evaluate('(()=>{const p='+ui(stage(1)+' .pdf-surface')+',r=p?.getBoundingClientRect(); return r&&p.contains(document.elementFromPoint(r.x+r.width*400/612,r.y+r.height*(1-395/792)))})()'),'reachable callout point');
  await paperMouse(ctx,400,395,1,612,792);
  await drawing('area');
  await until(()=>evaluate('(()=>{const p='+ui(stage(1)+' .pdf-surface')+',r=p?.getBoundingClientRect();return r&&p.contains(document.elementFromPoint(r.x+r.width*200/612,r.y+r.height*(1-330/792)))})()'),'reachable callout box');
  await shot('pdf-callout-area-start');
  await paperDrag(ctx,200,330,330,288,612,792);
  await shot('pdf-callout-area-end');
  await annotationText(ctx,'Handoff here','.form-popover textarea');await readyStep(ctx,1);
  const verify=async()=>{
    const items=await annotations(ctx),item=items.find(i=>i.intent==='FreeTextCallout');
    console.log('PDF-L083',item);
    assert.equal(item?.subtype,'FreeText');assert.equal(item.contents,'Handoff here');
    assert.equal(item.callout.length,6);
    assert.ok(Math.hypot(item.callout[0]-400,item.callout[1]-395)<3);
    const [l,b,r,t]=item.calloutBox;
    assert.ok(Math.abs(item.callout[4]-r)<.01 && Math.abs(item.callout[5]-(b+t)/2)<.01);
    assert.ok(l<r && b<t && item.rect[2]>item.callout[0]);
    assert.deepEqual(items.filter(i=>i!==item),initial);
    const itemsText=await read(ctx);
    console.log('callout drawing item',JSON.stringify(itemsText.at(-1)).slice(0,400));
    // Drawing order contains the FreeText appearance as the final text run.
    assert.equal(itemsText.at(-1).text,'Handoff here');
    assert.equal(itemsText.slice(0,-1).map(r=>r.text).join(''),original);
    return {box:item.calloutBox,line:item.callout};
  };
  const before=await verify();await shot('pdf-L083-callout');
  if(!await evaluate('!!'+ui(cardFor('Handoff here'))))await hit('review the new callout',ribbon('批注列表'));
  await hit('select callout text',cardFor('Handoff here'));
  if(ctx.visualWidth===416)await hit('expose the callout box for dragging',ribbon('批注列表'));
  const frame='.pdf-annotation-transform[data-pdf-free-text] polygon';
  if(ctx.visualWidth===416) {
    await hit('separate callout edges from resize handles','.pdf-zoom-status');
    await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="100%"'),'actual size callout');
  }
  await evaluate(ui(frame)+'.scrollIntoView({block:"center",inline:"center"})');
  const start=await until(()=>evaluate(`(()=>{
    const frame=${ui(frame)}, b=frame?.getBoundingClientRect();
    if(!b?.width)return;
    const x=b.left+b.width*.3,y=b.top+1;
    return document.elementFromPoint(x,y)?.matches(".pdf-annotation-transform-hit")&&{x,y};
  })()`),'move the box edge without resizing');
  console.log('PDF-L083 drag',await evaluate('document.elementFromPoint('+start.x+','+start.y+')?.outerHTML.slice(0,155)'));
  await gesture(ctx,start,{x:start.x-28,y:start.y+39},true);
  await readyStep(ctx,2);
  const after=await verify();
  assert.deepEqual(after.line.slice(0,2),before.line.slice(0,2));
  assert.ok(after.box[0]<before.box[0]-10 && after.box[1]<before.box[1]-10);
  await shot('pdf-L083-moved');
  const dragHandle=async(selector,dx,dy,n)=>{
    const grip='.pdf-annotation-transform[data-pdf-free-text] '+selector;
    await until(()=>evaluate('!!'+ui(grip)),'show '+selector);
    await evaluate(ui(grip)+'.scrollIntoView({block:"center",inline:"center"})');
    const from=await until(()=>evaluate(`(()=>{
      const g=${ui(grip)},r=g?.getBoundingClientRect();if(!r?.width)return;
      const x=r.left+r.width/2,y=r.top+r.height/2;
      return g.contains(document.elementFromPoint(x,y))&&{x,y};
    })()`),'reach '+selector);
    await gesture(ctx,from,{x:from.x+dx,y:from.y+dy},true);
    await readyStep(ctx,n);
    return verify();
  };
  const angled=await dragHandle(action('移动引线折点'),19,-31,3);
  assert.deepEqual(angled.box,after.box);
  assert.deepEqual(angled.line.slice(0,2),after.line.slice(0,2));
  assert.ok(angled.line[2]>after.line[2]+4 && angled.line[3]>after.line[3]+8);
  await shot('pdf-callout-elbow');
  const resized=await dragHandle('[data-pdf-image-corner="0,0"]',-30,24,4);
  assert.deepEqual(resized.line.slice(0,4),angled.line.slice(0,4));
  assert.ok(resized.box[0]<angled.box[0]-5 && resized.box[1]<angled.box[1]-5);
  await shot('pdf-callout-separate-resize');
  await historyStep(ctx,'撤销',3);assert.deepEqual(await verify(),angled);
  await historyStep(ctx,'撤销',2);assert.deepEqual(await verify(),after);
  await historyStep(ctx,'撤销',1);assert.deepEqual(await verify(),before);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await annotations(ctx),initial);
  await historyStep(ctx,'重做',1);await historyStep(ctx,'重做',2);assert.deepEqual(await verify(),after);
  assert.deepEqual(readFileSync(join(project,C)),actual);
  await historyStep(ctx,'重做',3);assert.deepEqual(await verify(),angled);
  await historyStep(ctx,'重做',4);assert.deepEqual(await verify(),resized);
  await saveCopy(ctx,C,'pdf-L083-callout');assert.deepEqual(await verify(),resized);
  await shot('pdf-L083-reopened');
  console.log(execFileSync(process.env.MOKREW_PDF_PYTHON,['-c',`
import pikepdf as pdf,sys
with pdf.open(sys.argv[1]) as source, pdf.open(sys.argv[2]) as output:
 assert source.pages[0].Contents.read_bytes()==output.pages[0].Contents.read_bytes()
 mark=next(a for a in output.pages[0].Annots if a.get('/IT')==pdf.Name.FreeTextCallout)
 assert len(mark.CL)==6 and len(mark.RD)==4 and mark.LE==pdf.Name.OpenArrow
 stream=mark.AP.N.read_bytes()
 assert b'Handoff here' in stream and stream.count(b' l')>=4
 print('Unchanged page content, callout /CL, /RD and /LE with appearance',list(mark.CL))
`,join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pdf',C),join(project,C)],{encoding:'utf8'}));
}
export async function checkPdfLocalContinuousDesktop(ctx){
  const {hit,ui,evaluate,until,call,shot,project}=ctx;
  await openReview(ctx);
  const original=readFileSync(join(project,C)),old=await annotations(ctx),toggle=ribbon('连续批注');
  let count=0;
  const on=()=>evaluate(ui(toggle)+'?.getAttribute("aria-pressed")==="true"');
  const active=async tool=>{
    await until(()=>evaluate('!!'+ui('[data-pdf-'+tool+']')),'active '+tool);
    assert.ok(await on());
    await until(()=>evaluate(ui(bar+'.pdf-context-summary')+'?.textContent.includes("连续批注")'),'local repeat state');
  };
  const exit=async()=>{
    await key(ctx,'Escape',27);
    await until(()=>evaluate('!document.querySelector("[data-pdf-drawing],[data-pdf-markup]")'),'exit tool');
    await until(async()=>!(await on()),'switch returns to single use');
    assert.equal(await cursor(ctx),count);
    assert.equal((await annotations(ctx)).length,count+4);
  };
  for(const [tool,caption,subtype] of [['drawing=ink','墨迹批注','Ink'],['markup=Highlight','高亮','Highlight'],['drawing=annotation-area','矩形标注','Square']]){
    assert.equal(await on(),false);
    await hit('request repeat',toggle);await until(on,'continuous switch');
    if(subtype==='Square')await placeReview(ctx,caption);
    else await hit('start '+caption,ribbon(caption));
    await active(tool);
    for(const i of [0,1]){
      if(subtype==='Highlight')await dragLine(ctx,1,i?'gate':'label');
      else {
        const y=(subtype==='Ink'?300:226)-i*36;
        await paperDrag(ctx,190,y,270,y-24,612,792);
      }
      await readyStep(ctx,++count);
      await active(tool);
      const rows=await annotations(ctx);
      assert.equal(rows.length,count+4);
      assert.equal(rows.filter(r=>r.subtype===subtype).length,old.filter(r=>r.subtype===subtype).length+i+1);
    }
    await shot('pdf-L084-'+subtype);
    if (subtype==='Square'){
      const b=await evaluate(ui(stage(1)+' .pdf-surface')+'.getBoundingClientRect().toJSON()');
      for(const [type,p] of [['mousePressed',.47],['mouseMoved',.62]])await call('Input.dispatchMouseEvent',
        {type,x:b.left+b.width*p,y:b.top+b.height*p,buttons:1,button:'left',clickCount:1});
      await shot('pdf-L084-unfinished');
      await exit();
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',x:b.left+b.width*.62,y:b.top+b.height*.62,buttons:0,button:'left',clickCount:1});
    } else await exit();
  }
  const result=await annotations(ctx);
  for(let i=5;i>=0;i--)await historyStep(ctx,'撤销',i);
  assert.deepEqual(await annotations(ctx),old);
  for(let i=1;i<=6;i++)await historyStep(ctx,'重做',i);
  assert.deepEqual(await annotations(ctx),result);
  assert.deepEqual(readFileSync(join(project,C)),original);
  await saveCopy(ctx,C,'pdf-L084-repeat');assert.deepEqual(await annotations(ctx),result);
}
export const pdfLocalPinFixtures=[A,H,F,greenPic];
async function pinMenu(ctx,target,name){
  const {call,ui,evaluate,until}=ctx;
  const pos=await until(()=>evaluate(`(()=>{
    const el=${ui(target)};
    if(!el?.offsetWidth)return;
    el.scrollIntoView({block:'nearest'});
    const b=el.getBoundingClientRect();
    return {x:b.left+b.width/2,y:b.top+b.height/2};
  })()`),'pin target '+target);
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...pos,button:'right',
    buttons:type==='mousePressed'?2:0,clickCount:1});
  await pointClick(ctx,menuItem(name));
}
export async function checkPdfLocalPinDesktop(ctx){
  const {hit,ui,evaluate,until,shot,project,openOffice,host,activeDocument,workspace,toggleMax}=ctx;
  const files=[A,H,F],original=files.map(f=>readFileSync(join(project,f)));
  const pin='.office-pinned-actions '+action('替换图片');
  const enabled=async value=>{
    await until(()=>evaluate('!!'+ui(pin)+ ' && '+ui(pin)+'.disabled==='+!value),'pin enabled '+value);
    if(!value)assert.match(await evaluate(ui(pin)+'.title'),/选择一张|权限/u);
  };
  const pick=async()=>{
    await paperMouse(ctx,224,154);
    await until(()=>evaluate('Boolean('+ui('.pdf-image-quick')+')'),'image tools');
  };
  await editReady(ctx,A,1);
  await pick();
  await hit('use non-contextual edit commands',tab('编辑'));
  await pinMenu(ctx,await expose(ctx,'替换图片'),'固定到快捷工具栏');
  if(await evaluate('!!document.querySelector(".office-group-popup")'))await key(ctx,'Escape',27);
  await enabled(true);await shot('pdf-L006-pinned');
  await pointClick(ctx,pin);
  await choosePicture(ctx,greenPic);
  await hit('cancel first preview','.pdf-image-replacement[open] '+action('取消'));
  await gesture(ctx,await glyph(ctx,'Italic',1));
  await enabled(false);await shot('pdf-L006-on-text');
  await pick();await enabled(true);
  const protectedCopy='pdf-L006-no-image-replacement.pdf';
  const id=await activeDocument(),revision=(await host.runtime.dispatch('document.status',{id})).revision;
  await host.runtime.dispatch('document.pdfProtect',{id,revision,workspaceId:workspace.id,path:join(project,protectedCopy),
    method:'password',userPassword:'',ownerPassword:'local-replacement-witness',permissions:['copy','form','annotations'],encryptMetadata:true});
  assert.equal(await cursor(ctx),0);
  await closeCurrent(ctx,A);
  const enter=async f=>{
    await openOffice(f,page(1));
    if(await evaluate('!!'+ui(action('编辑')+'.document-mode')))await hit('enter '+f,action('编辑')+'.document-mode');
    await hit('show content commands',tab('编辑'));
  };
  await enter(H);
  await hit('form commands',tab('填写并签名'));await setFormMode(ctx,true);
  await pointClick(ctx,stage(1)+' .pdf-page-widget input[aria-label="Overlapping text field"]');
  await enabled(false);await shot('pdf-L006-widget');
  assert.equal(await cursor(ctx),0);await closeCurrent(ctx,H);
  await openOffice(protectedCopy,page(1));
  const access=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'security'})).content.access;
  assert.equal(access.modify,false);
  const edit=action('编辑')+'.document-mode';
  if (await evaluate(ui(edit)+'?.disabled'))assert.match(await evaluate(ui(edit)+'.title'),/未授权|权限/u);
  else {
    if(await evaluate('!!'+ui(edit)))await hit('enter restricted edit',edit);
    await enabled(false);assert.match(await evaluate(ui(pin)+'.title'),/权限/u);
  }
  await shot('pdf-L006-permission');await closeCurrent(ctx,protectedCopy);
  await enter(F);
  const base=await stateOfPhotos(ctx),next=await stateOfPhotos(ctx,2);
  for(const x of [82,282]){
    await paperMouse(ctx,x,207,1,520,370);await enabled(true);
    await pointClick(ctx,pin);await choosePicture(ctx,greenPic);
    const dialog='.pdf-image-replacement[open] ';
    if(x<100){
      await hit('cancel replacement of first occurrence',dialog+action('取消'));
      assert.equal(await cursor(ctx),0);
    } else await hit('replace the new occurrence',dialog+action('应用图片替换')+':enabled');
  }
  await readyStep(ctx,1);
  const replaced=await stateOfPhotos(ctx);
  assert.deepEqual(replaced[0],base[0]);assert.notEqual(replaced[1].name,base[1].name);
  assert.deepEqual(await stateOfPhotos(ctx,2),next);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await stateOfPhotos(ctx),base);
  await historyStep(ctx,'重做',1);assert.deepEqual(await stateOfPhotos(ctx),replaced);
  assert.deepEqual(files.map(f=>readFileSync(join(project,f))),original);
  await saveCopy(ctx,F,'pdf-L006-chosen-instance');
  assert.deepEqual(await stateOfPhotos(ctx),replaced);
  await closeCurrent(ctx,F);await enter(A);
  await hit('home navigation tools',tab('开始'));
  await hit('restore fit after switching back to A',ribbon('适应整页'));
  await hit('native body controls',tab('编辑'));
  await waitPage(ctx);
  await until(()=>evaluate('!!'+ui(selector)),'A text layer on return');
  await pick();await enabled(true);
  await pinMenu(ctx,pin,'从快捷工具栏移除');
  await until(()=>evaluate('!'+ui(pin)),'unpin replacement');
}
const styleSize=ribbon('选择字号');
const sizePopup='.pdf-text-style-menu ';
const textItems=async ctx=>(await preview(ctx)).pages[0].textItems;
async function testSizes(ctx,file) {
  const {hit,evaluate,ui,until,shot,call,project}=ctx;
  await editReady(ctx,file,1);
  const old=readFileSync(join(project,file));
  const original=await joinedPageText(ctx);
  const expected=async size=>until(()=>evaluate(ui(styleSize)+'?.getAttribute("aria-description")==="'+size+'"'),'display '+size+' pt');
  const open=async()=>{
    await hit('font size',styleSize+':enabled');
    await until(()=>evaluate('document.activeElement==='+ui(sizePopup+'[role=combobox]')),'font size input');
  };
  const enter=async value=>{
    await evaluate(ui(sizePopup+'input')+'.select()');
    await call('Input.insertText',{text:value});await key(ctx,'Enter',13);
  };
  const change=async(value,size,count)=>{
    await open();await enter(value);await readyStep(ctx,count);await expected(size);
  };
  if(file===A){
    await dragLine(ctx,1,'Italic');await expected(17);
    await dragLine(ctx,1,'BOLD');await expected(23);
    await open();await enter('0');
    await until(()=>evaluate(ui(sizePopup+'[role=status]')+'?.textContent.includes("300")'),'honest size bounds');
    assert.equal(await evaluate(ui(sizePopup+'input')+'.value'),'23');
    await shot('pdf-L048-size-limit');
    await enter('17 pt');await readyStep(ctx,1);await expected(17);
    await change('2',2,2);
    await hit('down to the size limit',ribbon('减小字号 1 pt')+':enabled');await readyStep(ctx,3);await expected(1);
    assert.ok(await evaluate('!!'+ui(ribbon('减小字号 1 pt')+':disabled')));
    assert.equal((await textItems(ctx)).find(i=>i.text==='BOLD').fontSize,1);
    await shot('pdf-size-1pt-lower-limit');
    await historyStep(ctx,'撤销',2);await expected(2);
    await historyStep(ctx,'重做',3);await expected(1);
    await historyStep(ctx,'撤销',2);await expected(2);
    await historyStep(ctx,'撤销',1);await expected(17);
    await hit('plus one',ribbon('增大字号 1 pt'));await readyStep(ctx,2);await expected(18);
    await hit('minus one',ribbon('减小字号 1 pt'));await readyStep(ctx,3);await expected(17);
    await historyStep(ctx,'撤销',2);await expected(18);
    await historyStep(ctx,'撤销',1);await expected(17);
    await historyStep(ctx,'撤销',0);await expected(23);
    await historyStep(ctx,'重做',1);await historyStep(ctx,'重做',2);await historyStep(ctx,'重做',3);await expected(17);
  } else {
    await dragLine(ctx,1,'Payment');await expected(20);
    await open();
    await until(()=>evaluate('Boolean('+ui(sizePopup+'[role=option][aria-label="小四 · 12 pt"]')+')'),'small four equals 12');
    await shot('pdf-L048-named-options');
    await enter('小四');await readyStep(ctx,1);await expected(12);
    await open();
    assert.equal(await evaluate(ui(sizePopup+'strong')+'.textContent'),'小四 · 12 pt');
    await shot('pdf-L048-small-four');await key(ctx,'Escape',27);
    await change('五号',10.5,2);
    await historyStep(ctx,'撤销',1);await expected(12);
    await historyStep(ctx,'重做',2);await expected(10.5);
    await historyStep(ctx,'撤销',1);await expected(12);
  }
  const verify=async()=>{
    assert.equal(await joinedPageText(ctx),original);
    assert.equal((await textItems(ctx)).find(i=>i.text===(file===A?'BOLD':'Payment')).fontSize,file===A?17:12);
  };
  await verify();assert.deepEqual(readFileSync(join(project,file)),old);
  await saveCopy(ctx,file,'pdf-L048-'+(file===A?'points':'named'));
  await verify();
}
export const checkPdfLocalSizeDesktop=ctx=>testSizes(ctx,A);
export const checkPdfLocalSizeHDesktop=ctx=>testSizes(ctx,H);
export async function checkPdfLocalDecorationDesktop(ctx){
  const {ui,call,hit,evaluate,until,shot,project}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A)),source=await joinedPageText(ctx);
  await openText(ctx,'BOLD ',1);
  await evaluate(ui(input)+'.setSelectionRange(6,10)');
  await call('Input.insertText',{text:'RED'});
  await until(()=>evaluate('!!'+ui('.pdf-inline-page-preview')),'RED live draft');
  await hit('commit RED',bar+action('应用改字')+':enabled');
  await readyStep(ctx,1);
  const same=async()=>assert.equal(await joinedPageText(ctx),source.replace('BOLD','RED'));
  await dragLine(ctx,1,'RED',0,2);
  const format=async (name,n,predicate,pressed=true)=>{
    const button=ribbon(name);
    await hit('apply '+name,button+':enabled');
    await readyStep(ctx,n);
    const runs=await textItems(ctx),run=runs.find(r=>r.text==='RE');
    const other=runs.find(r=>r.text.startsWith('D'));
    assert.ok(other && !other.editorAppearance.underline && !other.editorAppearance.strike && !other.editorAppearance.risePoints);
    console.log('PDF-L049',name,n,run?.editorAppearance);
    assert.ok(run && predicate(run.editorAppearance));
    await until(()=>evaluate(ui(button)+'?.getAttribute("aria-pressed")==="'+pressed+'"'),'appearance reflected '+name);
    await same();assert.equal((await annotations(ctx)).length,0);
  };
  await format('正文下划线',2,a=>a.underline && !a.strike);
  await format('正文删除线',3,a=>a.strike && a.underline);
  await format('上标',4,a=>a.risePoints>0 && a.strike && a.underline);
  await shot('pdf-L049-super');
  await format('下标',5,a=>a.risePoints<0 && a.strike && a.underline);
  await shot('pdf-L049-sub');
  await format('下标',6,a=>!a.risePoints && a.underline && a.strike,false);
  await hit('restore baseline and decorations',ribbon('清除文字直接式样')+':enabled');
  await readyStep(ctx,7);
  const baseline=async()=>{
    await same();
    const current=(await textItems(ctx)).find(r=>r.text==='RE');
    assert.ok(current && !current.editorAppearance.risePoints && !current.editorAppearance.underline && !current.editorAppearance.strike);
  };
  await baseline();
  await paperMouse(ctx,360,130);
  await dragLine(ctx,1,'RE');
  assert.equal(await cursor(ctx),7);
  await hit('explain body fill limit',ribbon('正文文字底色')+':enabled');
  await until(()=>evaluate('document.querySelector("#notice").textContent.includes("可靠保留底色")'),'inform of non-persistent fill');
  await shot('pdf-L050-unsupported-fill');
  assert.equal(await cursor(ctx),7);assert.equal((await annotations(ctx)).length,0);
  for(let n=6;n>=0;n--)await historyStep(ctx,'撤销',n);
  assert.equal(await joinedPageText(ctx),source);
  for(let n=1;n<=7;n++)await historyStep(ctx,'重做',n);
  await baseline();
  await hit('choose comments',tab('批注'));
  await hit('separate highlight',ribbon('高亮'));
  if(await evaluate('!!document.querySelector("[data-pdf-markup]")'))await dragLine(ctx,1,'RE');
  await readyStep(ctx,8);await baseline();
  const marked=await annotations(ctx);
  assert.equal(marked.length,1);assert.equal(marked[0].subtype,'Highlight');
  await shot('pdf-L050-annotation');
  await historyStep(ctx,'撤销',7);assert.equal((await annotations(ctx)).length,0);
  await historyStep(ctx,'重做',8);
  assert.deepEqual(readFileSync(join(project,A)),original);
  await saveCopy(ctx,A,'pdf-L049-L050-decoration');
  await baseline();assert.deepEqual(await annotations(ctx),marked);
}
export async function checkPdfLocalBrushDesktop(ctx){
  const {hit,ui,evaluate,until,shot,project}=ctx;
  await editReady(ctx,A,1);
  const source=readFileSync(join(project,A)),before=await joinedPageText(ctx);
  const painter=ribbon('连续格式刷');
  await dragLine(ctx,1,'BOLD');
  await hit('continuous brush on BOLD',painter+':enabled');
  const active=()=>until(()=>evaluate(ui(painter)+'?.getAttribute("aria-pressed")==="true" && !!'+ui('[data-pdf-format-brush]')+
    ' && '+ui('.pdf-selection-status')+'.textContent.includes("BOLD")'),'source, scope and escape shown');
  await active();
  await shot('pdf-L051-brush-sample');
  const painted=async count=>{
    assert.equal(await joinedPageText(ctx),before);
    const rows=(await textItems(ctx)).filter(i=>Math.abs(i.y-264)<1);
    console.log('PDF-L051',rows.map(i=>[i.text,i.fontSize,i.editorAppearance?.bold]));
    const letters=rows.flatMap(i=>Array.from(i.text,()=>i));
    for(const i of [0,1]){
      assert.equal(letters[i].editorAppearance.bold,i<count);
      assert.equal(letters[i].fontSize,i<count?23:20);
      if(i<count)assert.deepEqual(letters[i].editorAppearance.color,letters[6].editorAppearance.color);
    }
    assert.ok(!letters[2].editorAppearance.bold && letters.at(-1).editorAppearance.italic);
  };
  await dragLine(ctx,1,'Plain',0,1);await readyStep(ctx,1);
  await active();await painted(1);
  assert.equal(await evaluate('Boolean('+ui('.pdf-text-block-transform')+'?.offsetWidth)'),false);
  await dragLine(ctx,1,'lain',0,1);await readyStep(ctx,2);
  await active();await painted(2);
  await shot('pdf-L051-two-brush-strokes');await key(ctx,'Escape',27);
  await until(()=>evaluate('!'+ui('[data-pdf-format-brush]')+' && '+ui(painter)+'?.getAttribute("aria-pressed")!=="true"'),'exit brush');
  await dragLine(ctx,1,'Italic');
  assert.equal(await cursor(ctx),2);await painted(2);
  await historyStep(ctx,'撤销',1);await painted(1);
  await historyStep(ctx,'撤销',0);await painted(0);
  await historyStep(ctx,'重做',1);await historyStep(ctx,'重做',2);await painted(2);
  assert.deepEqual(readFileSync(join(project,A)),source);
  await saveCopy(ctx,A,'pdf-L051-two-letters');await painted(2);
}
const block87='pdf-87-text-block-input.pdf';
export const pdfLocalLayoutFixtures=[['pdf-87-native-replacement-font.pdf',block87]];
export async function checkPdfLocalLayoutDesktop(ctx){
  const {ui,hit,evaluate,valueOf,until,shot,project}=ctx;
  await editReady(ctx,block87,1);
  const original=readFileSync(join(project,block87));
  const items=async()=>(await textItems(ctx)).map(i=>({text:i.text,x:i.x,y:i.y,size:i.fontSize,spacing:i.editorAppearance?.spacing}));
  const initial=await items(),footer=initial.at(-1);
  await dragLine(ctx,1,'LEFT RED TIDE RIGHT');
  await hit('layout of just selected block',ribbon('原生文字块排版')+':enabled');
  const d='.pdf-text-block-layout[open] ',apply=d+action('应用排版');
  const set=(k,v)=>valueOf(d+'input[aria-label="'+k+'"]',String(v));
  const geometry=async(overflow=false)=>{
    await until(()=>evaluate(ui(d+'.pdf-text-block-boundary')+'?.hasAttribute("data-overflow")==='+overflow+' && '+
      ui(apply)+'?.disabled==='+overflow+' && !!'+ui(d+'.pdf-text-block-line')),'live layout with overflow '+overflow);
    return evaluate('Array.from(document.querySelectorAll(".pdf-text-block-line"),s=>({x:+s.dataset.lineX,y:+s.dataset.lineY,width:+s.dataset.lineWidth,text:s.textContent}))');
  };
  const phrase='NORTH DOCK EAST WEST SOUTH BAY';
  await until(()=>evaluate('!!'+ui(d+'textarea')),'text block inspector');
  await valueOf(d+'textarea',phrase);
  for(const [k,n] of [['块宽度（pt）',235],['块高度（pt）',135],['基线行距（pt）',30],['首行缩进（pt）',0]])await set(k,n);
  const choices=[];
  for(const name of ['居中','右对齐','两端对齐']){
    const cmd=d+'.pdf-paragraph-align '+action(name);
    await pointClick(ctx,cmd);
    const lines=await geometry();
    console.log('PDF-L052',name,lines);
    choices.push(lines);
    assert.equal(await evaluate(ui(cmd)+'.getAttribute("aria-pressed")'),'true');
    assert.ok(lines.length>1);
    for(const [i,o] of lines.entries()){
      if(name==='居中')assert.ok(Math.abs(2*o.x+o.width-235)<.05);
      if(name==='右对齐')assert.ok(Math.abs(o.x+o.width-235)<.05);
      if(name==='两端对齐' && i===0)assert.ok(o.x===0 && Math.abs(o.width-235)<.05);
    }
    await shot('pdf-L052-'+choices.length);
  }
  await set('首行缩进（pt）',17);
  const inset=await geometry();
  assert.equal(inset[0].x,17);assert.equal(inset[1].x,0);
  await set('基线行距（pt）',34);
  const spaced=await geometry();
  assert.equal(spaced[1].y,-34);assert.deepEqual(spaced.map(r=>r.x),inset.map(r=>r.x));
  await set('字距（pt）',1.25);
  const wider=await geometry();
  console.log('PDF-L053',spaced,wider);
  assert.equal(wider[1].y,-34);assert.equal(wider[0].x,17);
  await set('块高度（pt）',29);await geometry(true);
  await shot('pdf-L053-overflow');assert.equal(await cursor(ctx),0);
  await set('块高度（pt）',135);
  await set('首行缩进（pt）',0);
  const final=await geometry();
  assert.equal(final[0].x,0);assert.equal(final[1].y,-34);
  await shot('pdf-L053-ready');
  assert.deepEqual(await items(),initial);
  await hit('commit the last preview',apply+':enabled');await readyStep(ctx,1);
  const result=await items();
  console.log('PDF-L053 resulting items',result);
  assert.deepEqual(result.at(-1),footer);
  const changed=result.slice(0,-1);
  assert.equal(changed.map(o=>o.text).join('').replaceAll(' ',''),phrase.replaceAll(' ',''));
  for (const line of final){
    const runs=changed.filter(o=>Math.abs(o.y-145-line.y)<.01);
    assert.ok(runs.length && Math.abs(runs[0].x-36-line.x)<.01);
    assert.equal(runs.map(o=>o.text).join(''),line.text);
    assert.ok(runs.every(o=>o.size===27 && Math.abs(o.spacing-1.25)<.01));
  }
  await historyStep(ctx,'撤销',0);assert.deepEqual(await items(),initial);
  await historyStep(ctx,'重做',1);assert.deepEqual(await items(),result);
  assert.deepEqual(readFileSync(join(project,block87)),original);
  await saveCopy(ctx,block87,'pdf-L052-L053-layout');assert.deepEqual(await items(),result);
  await shot('pdf-L053-reopened');
}
export async function checkPdfLocalViewDesktop(ctx) {
  const {resize,openOffice,until,evaluate,ui,hit,shot,project}=ctx;
  const actual=readFileSync(join(project,E));
  await resize(1460,950);await owner(ctx);
  await openOffice(E,page(1));await waitPage(ctx);
  const shape=()=>evaluate(ui(stage(1)+' .pdf-surface')+'.getBoundingClientRect().toJSON()');
  const turns=async()=> (await preview(ctx)).pageSizes.map(i=>i.rotation??0);
  const permanent=await turns(),start=await shape();
  const button='.document-reading-controls '+action('顺时针旋转视图');
  await hit('temporary view rotation',button);
  await until(async()=>{const b=await shape();return (b.width>b.height)!==(start.width>start.height)},'view turn');
  assert.match(await evaluate(ui(button)+'.title'),/临时视图 90°.*关闭后复位/u);
  assert.deepEqual(await turns(),permanent);assert.equal(await cursor(ctx),0);
  await shot('pdf-L015-temporary');
  await closeCurrent(ctx,E);
  await openOffice(E,page(1));await waitPage(ctx);
  assert.match(await evaluate(ui(button)+'.title'),/临时视图 0°/u);
  const b=await shape();
  assert.equal(b.width>b.height,start.width>start.height);
  assert.deepEqual(await turns(),permanent);assert.equal(await cursor(ctx),0);
  assert.deepEqual(readFileSync(join(project,E)),actual);
  await shot('pdf-L015-reopened');
}
async function pickNative(ctx,name,extend=false){
  const p=await ctx.until(()=>ctx.evaluate(`(()=>{
    const span=[...document.querySelectorAll(".pdf-text span")].find(n=>n.textContent===${JSON.stringify(name)} && n.offsetWidth);
    if(!span)return;
    for(const idx of [1,3,6,9,16,23,28,36,42,50]){
      if(idx>=span.textContent.length)continue;
      const r=document.createRange();r.setStart(span.firstChild,idx);r.setEnd(span.firstChild,idx+1);
      const b=r.getBoundingClientRect(),x=b.left+b.width*.46,y=b.top+b.height*.55;
      if(span.contains(document.elementFromPoint(x,y)))return {x,y};
    }
  })()`),'target '+name).catch(async e=>{await ctx.shot('pdf-text-pick-failure');throw e});
  for (const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,...p,button:'left',clickCount:1,
    modifiers:extend?(process.platform==='darwin'?4:2):0,buttons:type==='mousePressed'?1:0});
}
const arrange='.pdf-text-group-tools ';
const handleOf=k=>'.pdf-text-block-transform [data-pdf-text-block-handle="'+k+'"]';
async function handleCenter(ctx,key){
  const node=ctx.ui(handleOf(key));
  return ctx.until(()=>ctx.evaluate(`(()=>{
    const el=${node};if(!el)return;
    const b=el.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
    return el.contains(document.elementFromPoint(x,y))&&{x,y};
  })()`),'usable '+key+' handle');
}
async function positions(ctx,words){
  const list=(await preview(ctx)).pages[0].textBlocks;
  return words.map(t=>{
    const item=list.find(i=>i.text===t);
    assert.ok(item,t);
    return {bounds:item.bounds,rotation:item.rotation,text:item.text};
  });
}
export async function checkPdfLocalArrangeDesktop(ctx) {
  const {evaluate,ui,until,project,shot}=ctx;
  await editReady(ctx,B,1);
  const old=readFileSync(join(project,B));
  const words=['Operations report','Record NB-001 belongs to the North Bay field series.','Verify that selecting this line uses the PDF text layer.'];
  const now=()=>positions(ctx,words);
  const initial=await now();
  let result;
  for(const [index,label] of ['文字块左对齐','文字块水平居中','文字块底部对齐','文字块垂直等距'].entries()){
    await waitPage(ctx);
    await pickNative(ctx,words[0]);await pickNative(ctx,words[1],true);
    const distribute=arrange+action('文字块垂直等距');
    await until(()=>evaluate(ui(distribute)+'?.disabled'),'disable distribution for two blocks');
    await pickNative(ctx,words[2],true);
    await until(()=>evaluate('!!'+ui(distribute+':enabled')),'three blocks selected');
    await shot('pdf-L059-'+index);
    await pointClick(ctx,arrange+action(label));await readyStep(ctx,1);
    result=await now();
    const boxes=result.map(r=>r.bounds);
    console.log('PDF-L059',label,boxes);
    assert.notDeepEqual(result,initial);
    if(index<3){
      const values=boxes.map(([x,y,r])=>[x,(x+r)/2,y][index]);
      assert.ok(Math.max(...values)-Math.min(...values)<.01);
    } else assert.ok(Math.abs(boxes[0][1]-boxes[1][3]-boxes[1][1]+boxes[2][3])<.01);
    await historyStep(ctx,'撤销',0);assert.deepEqual(await now(),initial);
    await historyStep(ctx,'重做',1);assert.deepEqual(await now(),result);
    if(index<3)await historyStep(ctx,'撤销',0);
  }
  assert.deepEqual(readFileSync(join(project,B)),old);
  await saveCopy(ctx,B,'pdf-L059-distribute');assert.deepEqual(await now(),result);
}
export async function checkPdfLocalAnglesDesktop(ctx){
  const {until,ui,evaluate,shot,project}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A)),words=['Turn type','Plain BOLD Italic'];
  const now=()=>positions(ctx,words);
  const before=await now();
  const select=async()=>{
    await gesture(ctx,await glyph(ctx,'BOLD ',2));
    await handleCenter(ctx,'move');
    console.log('primary selection',await evaluate('document.querySelector(".pdf-context")?.innerText'));
    const pt=await rotatedInk(ctx);
    for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,...pt,button:'left',clickCount:1,
      modifiers:process.platform==='darwin'?4:2,buttons:type==='mousePressed'?1:0});
    console.log('PDF-L060 selection',await evaluate('[document.querySelector(".pdf-selection-status").textContent,Array.from(document.querySelectorAll(".pdf-group-text-block"),f=>f.outerHTML.slice(0,300))]'));
    await shot('pdf-L060-selected');
    await until(()=>evaluate('document.querySelectorAll(".pdf-group-text-block:has(polygon)").length===2'),'horizontal and slanted inner outlines');
    const angles=await evaluate('Array.from(document.querySelectorAll(".pdf-group-text-block"),n=>[+n.dataset.blockAngle,n.querySelector("polygon").getAttribute("points")])');
    console.log('PDF-L060',angles);
    assert.deepEqual(angles.map(i=>Math.round(i[0])).sort((a,b)=>a-b),[0,31]);
    assert.ok(!await evaluate('!!'+ui(handleOf('rotate'))));
    assert.match(await evaluate(ui(arrange.trim())+'.getAttribute("aria-label")'),/需单选/u);
  };
  await select();await shot('pdf-L060-outline');
  const p=await handleCenter(ctx,'move');
  await gesture(ctx,p,{x:p.x+27,y:p.y-29},true);await readyStep(ctx,1);
  const result=await now();
  assert.notDeepEqual(result,before);
  for(let i=0;i<2;i++){
    const delta=idx=>result[idx].bounds[i]-before[idx].bounds[i];
    assert.ok(Math.abs(delta(0)-delta(1))<.001);
    assert.equal(result[i].rotation,before[i].rotation);
  }
  await key(ctx,'Escape',27);await waitPage(ctx);
  await gesture(ctx,await rotatedInk(ctx));await shot('pdf-L060-single');
  console.log('PDF-L060 single',await evaluate('document.querySelector(".pdf-selection-status").textContent'));
  await handleCenter(ctx,'rotate');
  assert.equal(await evaluate('!!'+ui(arrange.trim())),false);
  await doubleClick(ctx,await rotatedInk(ctx));
  await until(()=>evaluate('document.activeElement==='+ui(input)),'focus rotated line');
  await ctx.call('Input.insertText',{text:'Q'});await key(ctx,'Escape',27);
  assert.equal(await cursor(ctx),1);assert.deepEqual(await now(),result);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await now(),before);
  await historyStep(ctx,'重做',1);assert.deepEqual(await now(),result);
  assert.deepEqual(readFileSync(join(project,A)),original);
  await saveCopy(ctx,A,'pdf-L060-parallel');assert.deepEqual(await now(),result);
}
export async function checkPdfLocalEdgesDesktop(ctx){
  const {ui,evaluate,until,shot,project}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A));
  const now=async()=>{
    const page=(await preview(ctx)).pages[0];
    const bounds=page.textBlocks.find(t=>t.text==='Plain BOLD Italic')?.bounds;
    assert.ok(bounds);
    return {bounds,runs:page.textItems.filter(i=>['Plain ','BOLD ','Italic'].includes(i.text)).map(i=>[i.text,i.fontSize,i.width,i.x])};
  };
  const before=await now();await pickNative(ctx,'BOLD ');
  await handleCenter(ctx,'end');
  await dragLine(ctx,1,'BOLD');
  assert.equal(await evaluate('getSelection().toString()'),'BOLD');
  assert.deepEqual(await now(),before);
  await pickNative(ctx,'BOLD ');
  const edge=await until(()=>evaluate(`(()=>{
    const outline=document.querySelector('.pdf-text-block-transform-outline');
    if(!outline)return;
    const r=outline.getBoundingClientRect();
    const x=r.left+r.width*.25,y=r.bottom+1;
    return document.elementFromPoint(x,y)?.matches('.pdf-text-block-edge')&&{x,y};
  })()`),'real outline');
  await gesture(ctx,edge,{x:edge.x+35,y:edge.y},true);await readyStep(ctx,1);
  const moved=await now();
  console.log('PDF-L058',before,moved);
  assert.ok(moved.bounds[0]>before.bounds[0]+8);
  assert.deepEqual(moved.runs.map(r=>r.slice(0,3)),before.runs.map(r=>r.slice(0,3)));
  await pickNative(ctx,'BOLD ');
  const side=await handleCenter(ctx,'end');
  await gesture(ctx,side,{x:side.x+47,y:side.y},true);await readyStep(ctx,2);
  const wider=await now();assert.ok(wider.bounds[2]>moved.bounds[2]+10);
  assert.equal(wider.bounds[0],moved.bounds[0]);
  assert.deepEqual(wider.runs,moved.runs);await shot('pdf-L058-edge-drag');
  await historyStep(ctx,'撤销',1);assert.deepEqual(await now(),moved);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await now(),before);
  await historyStep(ctx,'重做',1);await historyStep(ctx,'重做',2);assert.deepEqual(await now(),wider);
  assert.deepEqual(readFileSync(join(project,A)),original);
  await saveCopy(ctx,A,'pdf-L058-resize');assert.deepEqual(await now(),wider);
}
export async function checkPdfLocalBoxDesktop(ctx){
  const {evaluate,ui,call,until,shot,hit,project}=ctx;
  await editReady(ctx,B,1);
  const original=readFileSync(join(project,B));
  const lines=['Placed native text','Here is line two'],text=lines.join('\n');
  await hit('draw a text box',ribbon('在页上添加文字'));
  await until(()=>evaluate('!!document.querySelector("[data-pdf-drawing=text-area]")'),'box placement');
  await paperDrag(ctx,126,494,204,401,612,792);
  await until(()=>evaluate('document.activeElement==='+ui(input)),'focus inside the drawn box');
  await call('Input.insertText',{text});
  await until(()=>evaluate('!!'+ui('.pdf-inline-page-preview')),'preview constrained lines');
  await shot('pdf-L056-narrow');
  await hit('commit narrow text',bar+action('应用改字')+':enabled');
  await readyStep(ctx,1);
  const state=async()=>{
    const p=(await preview(ctx)).pages[0];
    const block=p.textBlocks.find(b=>b.text===text);
    console.log('PDF-L056 blocks',p.textBlocks.slice(-1).map(b=>[b.text,b.bounds,b.lineHeight]));
    assert.ok(block&&block.hasExplicitWidth);
    const runs=p.textItems.filter(r=>r.textBlockId===block.id);
    assert.equal(runs.map(r=>r.text).join('').replaceAll(' ',''),lines.join('').replaceAll(' ',''));
    assert.ok(runs.every(r=>Math.abs(r.x-126)<2 && r.fontSize===12 && Math.abs(r.transform[0]-r.transform[3])<.001));
    return {width:block.bounds[2]-block.bounds[0],x:block.bounds[0],spacing:block.lineHeight,lines:runs.map(r=>[r.text,r.y])};
  };
  const base=await state();assert.ok(base.lines.length>2 && Math.abs(base.width-78)<3);
  await pickNative(ctx,base.lines[0][0]);
  const side=await handleCenter(ctx,'end');
  const w=await evaluate(ui(stage(1)+' .pdf-surface')+'.getBoundingClientRect().width');
  await gesture(ctx,side,{x:side.x+80*w/612,y:side.y},true);
  await readyStep(ctx,2);
  const changed=await state();
  assert.equal(changed.x,base.x);assert.equal(changed.spacing,base.spacing);
  assert.ok(changed.width>base.width+70);
  assert.deepEqual(changed.lines.map(r=>r[0]),lines);
  await shot('pdf-L056-wider');
  await historyStep(ctx,'撤销',1);assert.deepEqual(await state(),base);
  await historyStep(ctx,'撤销',0);assert.ok(!(await joinedPageText(ctx)).includes('Placed native'));
  await historyStep(ctx,'重做',1);await historyStep(ctx,'重做',2);assert.deepEqual(await state(),changed);
  assert.deepEqual(readFileSync(join(project,B)),original);
  await saveCopy(ctx,B,'pdf-L056-line-width');assert.deepEqual(await state(),changed);
}
export async function checkPdfLocalSymbolsDesktop(ctx){
  const {ui,hit,until,evaluate,shot,project}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A)),prior=await joinedPageText(ctx);
  await openText(ctx,'BOLD ',1);
  const draft=await evaluate(ui(input)+'.value');
  const dialog='.pdf-symbol-dialog[open] ';
  const show=async()=>{
    await evaluate(ui(input)+'.setSelectionRange(3,3)');
    await hit('insert symbol at the caret',bar+action('插入符号'));
    await until(()=>evaluate('!!'+ui(dialog.trim())),'symbol picker');
  };
  await show();
  await pointClick(ctx,dialog+action('☃'));
  await until(()=>evaluate(ui(dialog+'[role=status]')+'?.textContent.includes("U+2603") && '+ui(dialog+action('插入符号'))+'.disabled'),'symbol not encoded');
  await shot('pdf-L054-unavailable');
  await key(ctx,'Escape',27);
  await until(()=>evaluate('document.activeElement==='+ui(input)+' && '+ui(input)+'.selectionStart===3'),'return to caret');
  assert.equal(await evaluate(ui(input)+'.value'),draft);
  assert.equal(await cursor(ctx),0);
  await show();
  await pointClick(ctx,dialog+action('°'));
  await until(()=>evaluate(ui(dialog+'[role=status]')+'?.textContent.includes("可用") && !'+ui(dialog+action('插入符号'))+'.disabled'),'available degree mark');
  await pointClick(ctx,dialog+action('插入符号'));
  await until(()=>evaluate('document.activeElement==='+ui(input)+' && '+ui(input)+'.selectionStart===4 && !!'+ui('.pdf-inline-page-preview')),'only modify live draft');
  assert.equal(await evaluate(ui(input)+'.value'),'Pla°in BOLD Italic');
  await shot('pdf-L054-insert');
  await hit('commit degree',bar+action('应用改字')+':enabled');
  await readyStep(ctx,1);
  const after=prior.replace('Plain','Pla°in');
  assert.equal(await joinedPageText(ctx),after);
  await historyStep(ctx,'撤销',0);assert.equal(await joinedPageText(ctx),prior);
  await historyStep(ctx,'重做',1);assert.equal(await joinedPageText(ctx),after);
  assert.deepEqual(readFileSync(join(project,A)),original);
  await saveCopy(ctx,A,'pdf-L054-native-symbol');assert.equal(await joinedPageText(ctx),after);
}
export async function checkPdfLocalFontDesktop(ctx){
  const {evaluate,ui,hit,until,call,mediaFixture,project,shot}=ctx;
  const fonts=['HarborFixtureRestricted.ttf','HarborFixtureEditable.ttf'];
  for(const file of fonts)copyFileSync(join(mediaFixture,'__echoink_document_fixtures__','pdf','font-87',file),join(project,file));
  await editReady(ctx,block87,1);
  const original=readFileSync(join(project,block87)),prior=await joinedPageText(ctx);
  const current=prior.replace('RED TIDE','中文');
  const text='LEFT RED TIDE RIGHT',draft='LEFT 中文 RIGHT';
  await openText(ctx,text,6);
  await evaluate(ui(input)+'.setSelectionRange(5,13)');
  await call('Input.insertText',{text:'中文'});
  const button=bar+action('为草稿选择替换字体');
  const reason=await until(()=>evaluate(ui('.pdf-inline-text-error:not([hidden])')+'?.textContent'),'show real encoding issue');
  console.log('PDF-L044',reason);
  assert.match(reason,/U\+4E2D|编码|字形|缺字|字体|字符/u);
  await until(()=>evaluate(ui(bar+'.pdf-context-draft [role=alert]')+'?.textContent.includes("6–13")'),'original range 6 to 13');
  assert.ok(await evaluate(ui(bar+action('应用改字'))+'.disabled'));
  await shot('pdf-L044-kept');
  const picker='.path-picker[open] ',dialog='.pdf-embedded-font[open] ';
  for(const [n,name] of [fonts[0],fonts[1],fonts[1]].entries()){
    await hit('choose local replacement without leaving draft',button);
    await hit('choose '+name,picker+'.path-picker-row[data-path='+JSON.stringify(join(project,name))+']');
    await hit('open font preview',picker+action('确认')+':enabled');
    await until(()=>evaluate(ui(dialog+'textarea')+'?.value==="中文"'),'carry only the missing substring to font preview');
    const apply=dialog+action('应用替换字体');
    if(!n){
      assert.ok(await evaluate(ui(apply)+'.disabled'));
      assert.match(await evaluate(ui(dialog+'[role=status]')+'.textContent'),/禁止/u);
    } else await until(()=>evaluate('!!'+ui(apply+':enabled')),'embeddable preview fits');
    await shot('pdf-L044-preview-'+n);
    assert.equal(await joinedPageText(ctx),prior);
    if(n===2)await hit('write the missing characters',apply);
    else {
      await key(ctx,'Escape',27);
      await until(()=>evaluate('document.activeElement==='+ui(input)),'back to unmodified draft');
      assert.equal(await evaluate(ui(input)+'.value'),draft);assert.equal(await cursor(ctx),0);
    }
  }
  await readyStep(ctx,1);assert.equal(await joinedPageText(ctx),current);
  await historyStep(ctx,'撤销',0);assert.equal(await joinedPageText(ctx),prior);
  await historyStep(ctx,'重做',1);assert.equal(await joinedPageText(ctx),current);
  assert.deepEqual(readFileSync(join(project,block87)),original);
  await saveCopy(ctx,block87,'pdf-L044-embedded');assert.equal(await joinedPageText(ctx),current);
}
export async function checkPdfLocalLinesDesktop(ctx){
  const {ui,evaluate,call,hit,until,shot,project}=ctx;
  await editReady(ctx,A,1);
  const original=readFileSync(join(project,A));
  const snapshot=async()=>(await textItems(ctx)).map(r=>[r.text,r.x,r.y,r.fontSize,r.editorAppearance?.color]);
  const initial=await snapshot();
  const clipboard=spawn(process.env.MOKREW_PDF_MACOS_IME_HELPER,['--test-clipboard','la'],{stdio:['pipe','pipe','inherit']});
  const done=once(clipboard,'close'),lines=createInterface({input:clipboard.stdout})[Symbol.asyncIterator]();
  try{
    assert.equal((await lines.next()).value,'ready clipboard');
    await openText(ctx,'BOLD ',1);
    const select=(start,end)=>evaluate(ui(input)+'.setSelectionRange('+start+','+end+')');
    await select(1,3);await editCommand(ctx,'copy');clipboard.stdin.write('la\n');
    assert.equal((await lines.next()).value,'matched clipboard');
    await select(3,8);await key(ctx,'Backspace',8);
    assert.equal(await evaluate(ui(input)+'.value'),'PlaLD Italic');
    await editCommand(ctx,'paste');
    assert.equal(await evaluate(ui(input)+'.value'),'PlalaLD Italic');
    await select(5,5);
    await call('Input.insertText',{text:'\nHi\n'});
    const live=await until(()=>evaluate(ui('.pdf-inline-text-error:not([hidden])')+'?.textContent || ('+ui('.pdf-inline-page-preview')+' && "live")'),'live preview of three lines');
    console.log('PDF-L043 live',live,await evaluate(ui(input)+'.value'));
    assert.match(live,/与图片冲突/u);
    assert.ok(await evaluate(ui(bar+action('应用改字'))+'.disabled'));
    await shot('pdf-L043-collision');
    const offset=bar+'input[aria-label="整块上移（页面单位）"]';
    for(const value of [14,20,24,11]){
      await evaluate(ui(offset)+'.value="'+value+'";'+ui(offset)+'.dispatchEvent(new Event("input",{bubbles:true}))');
      const result=await until(()=>evaluate(ui('.pdf-inline-text-error:not([hidden])')+'?.textContent || ('+ui('.pdf-inline-page-preview')+' && "live")'),'new layout');
      console.log('PDF-L043 shifted',value,result);
      if(result==='live')break;
    }
    await until(()=>evaluate('!!'+ui('.pdf-inline-page-preview')+' && !'+ui(bar+action('应用改字'))+'.disabled'),'move the same draft upward and recheck clearance');
    assert.match(await evaluate(ui(bar+'.pdf-draft-lines')+'.textContent'),/手动换行 2 · 自动折行 0/u);
    await shot('pdf-L043-draft');assert.equal(await cursor(ctx),0);
    await hit('commit all three lines',bar+action('应用改字')+':enabled');
  } finally {
    clipboard.stdin.end('stop\n');await done;
  }
  await readyStep(ctx,1);
  const after=await snapshot();
  console.log('PDF-L043 results',after);
  const tail=after.find(i=>i[0]==='Italic');
  assert.deepEqual(tail.slice(3),initial.find(i=>i[0]==='Italic').slice(3));
  const second=after.find(i=>i[0]==='Hi'),first=after.find(i=>i[0].startsWith('Pla'));
  assert.ok(first[2]>second[2] && second[2]>tail[2]);
  assert.ok(tail[2]-.22*tail[3]>212 || tail[1]>262,'tail does not collide with the image');
  await historyStep(ctx,'撤销',0);assert.deepEqual(await snapshot(),initial);
  await historyStep(ctx,'重做',1);assert.deepEqual(await snapshot(),after);
  assert.deepEqual(readFileSync(join(project,A)),original);
  await saveCopy(ctx,A,'pdf-L043-breaks');assert.deepEqual(await snapshot(),after);
}
async function rotatedInk(ctx){
  return ctx.until(()=>ctx.evaluate(`(()=>{
    const span=[...document.querySelectorAll('.pdf-text span')].find(n=>n.textContent==='Turn type');
    if(!span)return;
    const c=span.closest('.pdf-stage').querySelector('canvas.pdf-page'),b=c.getBoundingClientRect();
    const area=span.getBoundingClientRect(),data=c.getContext('2d').getImageData(0,0,c.width,c.height).data;
    const dark=(x,y)=>{
      const k=4*(Math.floor((x-b.left)/b.width*c.width)+Math.floor((y-b.top)/b.height*c.height)*c.width);
      return data[k]<100&&data[k+1]<110&&data[k+2]<130;
    };
    for(let x=Math.round(area.x+area.width*.15);x<area.right;x++)for(let y=Math.ceil(area.top);y<area.bottom;y++){
      if(span.contains(document.elementFromPoint(x,y)) && dark(x,y) && dark(x-1,y) && dark(x+1,y) && dark(x,y+1) && dark(x,y-1))return {x,y};
    }
  })()`),'hit painted pixels inside a rotated glyph');
}
export async function checkPdfLocalLinkDesktop(ctx) {
  const {hit,evaluate,ui,until,shot,project,call}=ctx;
  await editReady(ctx,H,1);
  const old=readFileSync(join(project,H));
  const current=async()=>(await preview(ctx)).pages[0].annotations.find(a=>a.subtype==='Link');
  const fields=async()=>assert.equal((await getField(ctx,'overlap')).value,'Original');
  const prior=await current();
  await hit('activate explicit link mode',ribbon('链接编辑模式'));
  const first=()=>evaluate(ui(status)+'?.textContent.startsWith("1 / 2")');
  await until(()=>evaluate('!!'+ui('.pdf-document[data-pdf-tool=link]')),'link hit mode');
  await paperMouse(ctx,94,235);
  await until(()=>evaluate(ui(bar+'.pdf-context-summary')+'?.textContent.includes("目标第 2 页")'),'expose destination while editing');
  const frame=stage(1)+' .pdf-annotation-transform[data-pdf-link]';
  const grip=frame+' button[data-pdf-image-corner="1,0.5"]';
  const drag=async cancel=>{
    const p=await until(()=>evaluate(`(()=>{const n=${ui(grip)};if(!n)return;const b=n.getBoundingClientRect();return {x:b.left+b.width/2,y:b.top+b.height/2}})()`),'right grip');
    const scale=await evaluate(ui(stage(1)+' .pdf-surface')+'.getBoundingClientRect().width/510');
    const dest={x:p.x-70*scale,y:p.y};
    const mouse=(type,at)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
    await mouse('mousePressed',p);await mouse('mouseMoved',dest);
    await until(()=>evaluate('!!'+ui(frame+'[data-pdf-image-dragging]')),'show the new region');
    if(cancel) {await shot('pdf-L074-drag');await key(ctx,'Escape',27)}
    await mouse('mouseReleased',dest);
  };
  await drag(true);assert.equal(await cursor(ctx),0);assert.deepEqual(await current(),prior);
  await drag(false);await readyStep(ctx,1);assert.ok(await first());
  const after=await current();
  console.log('PDF-L074',prior.rect,after.rect,after.destination);
  assert.deepEqual(after.destination,prior.destination);assert.equal(after.destination.pageNumber,2);
  assert.ok(Math.abs(after.rect[2]-159)<3);await fields();
  await historyStep(ctx,'撤销',0);assert.deepEqual(await current(),prior);
  await historyStep(ctx,'重做',1);assert.deepEqual(await current(),after);await fields();
  assert.deepEqual(readFileSync(join(project,H)),old);
  await saveCopy(ctx,H,'pdf-L074-narrow-link');await fields();assert.deepEqual(await current(),after);
  await waitPage(ctx);await hit('fit new link', '.document-reading-controls '+action('适应整页'));
  await paperMouse(ctx,206,234);
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  assert.ok(await first());
  await paperMouse(ctx,95,234);
  await until(()=>evaluate(ui(status)+'?.textContent.startsWith("2 / 2")'),'follow only the saved link');
  await fields();await shot('pdf-L074-followed');
}
const prop=(label,tag='input')=>'.form-popover '+tag+'[aria-label='+JSON.stringify(label)+']';
const submitProperty=ctx=>ctx.hit('apply to chosen object','.form-popover button[type=submit]');
export async function checkPdfLocalRectangleDesktop(ctx){
  const {evaluate,ui,hit,until,project,shot,valueOf}=ctx;
  await editReady(ctx,C,1);
  const source=readFileSync(join(project,C)),initial=await annotations(ctx);
  const shapes=async()=>(await preview(ctx)).pages[0].pathHits.filter(p=>p.source.vectorLayer);
  const vectors=await shapes();
  await hit('insert native rectangle',ribbon('插入矢量形状')+':enabled');
  await until(()=>evaluate('!!'+ui(prop('形状','select'))),'native shape form');
  await valueOf(prop('形状','select'),'rectangle');
  for(const [label,value] of [['左侧 X（pt）',130],['底部 Y（pt）',225],['宽度（pt）',100],['高度（pt）',56]])await valueOf(prop(label),String(value));
  await submitProperty(ctx);await readyStep(ctx,1);
  assert.equal((await shapes()).length,vectors.length+1);assert.deepEqual(await annotations(ctx),initial);
  await paperMouse(ctx,167,245,1,612,792);
  await hit('select native border',ribbon('设置对象边框')+':enabled');
  await valueOf(prop('边框宽度（pt）'),'5');await valueOf(prop('边框色'),'#167f45');
  await valueOf(prop('线端','select'),'round');await valueOf(prop('线型','select'),'dashed');
  await submitProperty(ctx);await readyStep(ctx,2);
  const drawn=await shapes();
  const border=drawn.at(-1).stroke;
  assert.deepEqual([border.width,border.cap,border.dash],[5,'round',[6,3]]);
  await hit('switch to review',tab('批注'));
  await placeReview(ctx,'矩形标注');
  await paperDrag(ctx,298,286,395,224,612,792);await readyStep(ctx,3);
  await hit('selected rectangle properties',ribbon('编辑批注')+':enabled');
  await valueOf(prop('线宽'),'4');await valueOf(prop('边框样式','select'),'D');
  await submitProperty(ctx);await readyStep(ctx,4);
  const comments=await annotations(ctx);
  const marked=comments.find(r=>!initial.some(prior=>prior.id===r.id));
  assert.equal(comments.length,5);assert.equal(marked.subtype,'Square');
  assert.equal(marked.borderStyle.width,4);assert.equal(marked.borderStyle.style,'D');
  if(!await evaluate('!!'+ui(list.trim())))await hit('show annotation list',ribbon('批注列表'));
  await until(()=>evaluate('!!'+ui(list+'[data-pdf-review-annotation="'+marked.id+'"]')),'native square has a review entry');
  await shot('pdf-L073-both');
  await hit('hide review layer only',ribbon('隐藏批注'));
  await until(()=>evaluate('!!'+ui(ribbon('显示批注'))),'temporary hide');
  await waitPage(ctx);await shot('pdf-L073-body-only');
  await hit('select body vector',tab('编辑'));
  await paperMouse(ctx,166,250,1,612,792);
  await pointClick(ctx,(await expose(ctx,'对象层次'))+':enabled');
  await shot('pdf-L073-stacking');
  console.log('PDF-L073 menu',await evaluate('Array.from(document.querySelectorAll(".menu [aria-label]"),n=>n.getAttribute("aria-label"))'));
  await hit('move rectangle behind other content',menuItem('置于底层'));
  await readyStep(ctx,5);
  assert.deepEqual(await annotations(ctx),comments);
  const final=await shapes();
  assert.equal(final.length,drawn.length);
  for(let i=4;i>=0;i--)await historyStep(ctx,'撤销',i);
  assert.deepEqual(await annotations(ctx),initial);assert.deepEqual(await shapes(),vectors);
  for(let i=1;i<=5;i++)await historyStep(ctx,'重做',i);
  assert.deepEqual(await annotations(ctx),comments);
  assert.deepEqual(readFileSync(join(project,C)),source);
  await saveCopy(ctx,C,'pdf-L073-vectors');assert.deepEqual(await annotations(ctx),comments);
  assert.equal((await shapes()).length,final.length);
  assert.deepEqual((await shapes()).find(row=>row.stroke?.width===5)?.stroke,border);
}
async function dismissPageForm(ctx){
  await key(ctx,'Escape',27);
  await ctx.until(()=>ctx.evaluate('!document.querySelector(".form-popover")'),'close the page form without applying');
}
const thumbnail=n=>'.office-nav [data-office-pdf-page="'+n+'"]';
const orgButton=name=>'.pdf-organize-tools '+action(name);
async function choosePages(ctx,...numbers){
  for(const [index,n] of numbers.entries())await ctx.evaluate(ctx.ui(thumbnail(n))+
    '.dispatchEvent(new MouseEvent("click",{bubbles:true,metaKey:'+!!index+'}))');
  assert.deepEqual(await ctx.evaluate('Array.from(document.querySelectorAll(".office-nav [data-office-pdf-page][aria-pressed=true]"),node=>+node.dataset.officePdfPage)'),numbers);
}
export async function checkPdfLocalLastDesktop(ctx){
  const {hit,ui,evaluate,shot}=ctx;
  await editReady(ctx,A,1);
  await hit('page tools in one-page file',tab('页面'));
  const del=await expose(ctx,'删除页');
  assert.ok(await evaluate(ui(del)+'.disabled'));
  assert.match(await evaluate(ui(del)+'.title'),/保留一页/u);
  await key(ctx,'Escape',27);
  await hit('organize only page',orgButton('组织页面'));
  const button=ui(orgButton('删除选中页'));
  assert.ok(await evaluate(button+'.disabled'));
  assert.match(await evaluate(button+'.getAttribute("aria-description")'),/保留一页/u);
  assert.ok(await evaluate(ui(orgButton('按范围拆分'))+'.disabled'));
  await shot('pdf-L101-only-page');
  assert.equal(await cursor(ctx),0);assert.equal((await preview(ctx)).pageCount,1);
}
const importSource='pdf-49-canal-map-background-and-image-watermark.pdf';
export const pdfLocalRangesFixtures=[E,importSource];
export async function checkPdfLocalRangesDesktop(ctx){
  const {hit,ui,evaluate,until,project,shot,valueOf}=ctx;
  const original=readFileSync(join(project,E));
  await editReady(ctx,E,1);
  await hit('page tab',tab('页面'));
  await hit('activate selection',orgButton('组织页面'));
  await choosePages(ctx,1,2,5);
  for(const [cmd,range,val] of [['抽取选中页','抽取页码范围','1，2，5'],['按范围拆分','拆分范围（用分号分组）','1；2；5']]){
    await hit(cmd,orgButton(cmd));
    assert.equal(await evaluate(ui(prop(range))+'.value'),val);
    const labels=await evaluate(ui('.form-popover .pdf-range-summary')+'.textContent');
    for(const sample of ['1 · i','2 · ii','5 · CAL-9'])assert.ok(labels.includes(sample));
    console.log('PDF-L102',cmd,val,labels);
    await shot('pdf-L102-'+(val.includes('；')?'split':'extract'));
    await dismissPageForm(ctx);
  }
  await hit('replace a target with one source page',ribbon('用文件页面替换'));
  const picker='.path-picker[open] ';
  await hit('select actual PDF',picker+'.path-picker-row[data-path='+JSON.stringify(join(project,importSource))+']');
  await hit('confirm source file',picker+action('确认')+':enabled');
  const targets=prop('只替换一个目标页','select');
  await until(()=>evaluate('!!'+ui(targets)),'explicit replacement target');
  assert.deepEqual(await evaluate('Array.from('+ui(targets)+'.options,opt=>opt.textContent)'),['1 · i','2 · ii','5 · CAL-9']);
  await valueOf(targets,'5');
  await shot('pdf-L102-replace');await submitProperty(ctx);
  const dialog='.pdf-page-import-preview[open] ';
  await until(()=>evaluate(ui(dialog+'.pdf-import-placement')+'?.textContent.includes("5 · CAL-9")'),'inspect physical target 5');
  await hit('cancel replacement',dialog+action('取消'));
  await choosePages(ctx,1,2,3,4,5,6);
  assert.ok(await evaluate(ui(orgButton('删除选中页'))+'.disabled'));
  await choosePages(ctx,3,4);
  await hit('preview removing the target of a link',orgButton('删除选中页'));
  await until(()=>evaluate('!!'+ui('.pdf-delete-page-links')),'review inbound links');
  const summary=await evaluate(ui('.pdf-delete-pages-summary')+'.innerText');
  console.log('PDF-L101',summary);
  assert.match(summary,/DIVIDER/u);assert.match(summary,/CAL-8/u);assert.match(summary,/受影响的链接/u);
  await shot('pdf-L101-links');await key(ctx,'Escape',27);
  await choosePages(ctx,1,2);
  await hit('stitch mixed paper sizes',ribbon('拼接页面'));
  assert.equal(await evaluate(ui(prop('拼接页码范围'))+'.value'),'1，2');
  const stitch=await evaluate(ui('.form-popover .pdf-range-summary')+'.textContent');
  console.log('PDF-L107',stitch);
  assert.match(stitch,/一张新纸.*[1-9]\d+ × [1-9]\d+/u);
  assert.match(stitch,/追加多页.*页面尺寸/u);
  await shot('pdf-L107-stitch');await dismissPageForm(ctx);
  assert.equal(await cursor(ctx),0);assert.deepEqual(readFileSync(join(project,E)),original);
}
export async function checkPdfLocalCutDesktop(ctx){
  const {hit,valueOf,until,evaluate,ui,shot}=ctx;
  await editReady(ctx,E,4);
  await hit('use rotated CAL-8',thumbnail(4));
  await hit('page ribbon',tab('页面'));
  await hit('cut a single sheet',ribbon('分割当前页面'));
  const layout='.pdf-split-sheet';
  const cells=async()=>evaluate('Array.from(document.querySelectorAll(".pdf-split-grid div"),c=>[c.offsetLeft,c.offsetTop,c.innerText])');
  await until(()=>evaluate('!!'+ui(layout+' canvas')),'AST thumbnail in page split preview');
  assert.match(await evaluate(ui('.form-popover .pdf-range-summary')+'.textContent'),/CAL-8.*90°.*2 页/u);
  const across=await cells();
  assert.ok(across[1][0]>across[0][0] && across[0][1]===across[1][1]);
  await shot('pdf-L104-cut-x');
  await valueOf(prop('列数'),'1');await valueOf(prop('行数'),'2');
  const vertical=await cells();
  assert.ok(vertical[1][1]>vertical[0][1] && vertical[0][0]===vertical[1][0]);
  assert.deepEqual(vertical.map(c=>c[2]),['1','2']);
  await shot('pdf-L104-cut-y');
  await dismissPageForm(ctx);
  assert.equal((await preview(ctx)).pageCount,6);assert.equal(await cursor(ctx),0);
  console.log('PDF-L104',across,vertical);
}
export async function checkPdfLocalReverseDesktop(ctx){
  const {hit,until,evaluate,ui,shot,project,valueOf}=ctx;
  await editReady(ctx,E,1);const original=readFileSync(join(project,E));
  const state=async reversed=>{
    const all=await preview(ctx),labels=['i','ii','DIVIDER','CAL-8','CAL-9','CAL-10'];
    assert.deepEqual(all.pageLabels.map(p=>p.label),reversed?labels.reverse():labels);
    const origin=reversed?5:2,to=reversed?3:4;
    assert.equal(all.outline[0].pageNumber,to);
    assert.equal((await preview(ctx,to)).pages[0].rotation,90);
    assert.equal((await preview(ctx,origin)).pages[0].annotations.find(i=>i.subtype==='Link').destination.pageNumber,to);
  };
  await state(false);
  await hit('open pages',tab('页面'));
  await pointClick(ctx,await expose(ctx,'整本逆序'));
  const summary=await until(()=>evaluate(ui('.pdf-delete-pages-summary')+'?.innerText'),'before and after order');
  console.log('PDF-L106',summary);
  assert.match(summary,/新首页 6 · CAL-10.*新末页 1 · i/u);
  assert.match(summary,/5 → 3/u);
  await shot('pdf-L106-reverse');
  await hit('reverse native page tree once',menuItem('确认逆序'));await until(async()=>await cursor(ctx)===1,'reverse tree');
  await state(true);
  await historyStep(ctx,'撤销',0);await state(false);await historyStep(ctx,'重做',1);await state(true);
  assert.deepEqual(readFileSync(join(project,E)),original);await saveCopy(ctx,E,'pdf-L106-reversed');await state(true);
  await valueOf('.document-reading-controls input[aria-label="页码"]','5');
  await hit('follow Open Calibration',stage(5)+' .pdf-internal-link[aria-label$="3"]');
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.includes("3 / 6 · CAL-8")'),'CAL-8 on page 3');
  await shot('pdf-L106-reopened-link');
}
const activeDecor='.pdf-decoration-form ';
async function decorationPreview(ctx,n){
  const {valueOf,hit,until,ui,evaluate}=ctx;
  await valueOf(prop('预览页'),String(n));
  await hit('render the selected paper',activeDecor+action('预览实际页面'));
  const description=ui('.pdf-decoration-status'),picture=ui('.pdf-decoration-draft');
  const result=await until(()=>evaluate('!'+picture+'.hidden && '+picture+'.complete && '+picture+'.naturalWidth && '+description+'.textContent'),'page '+n+' real decoration thumbnail').catch(async err=>{throw new Error(err.message+' '+await evaluate(description+'?.textContent'))});
  console.log('PDF decoration',result);assert.ok(result.includes('第 '+n+' 页'));
  return result;
}
export async function checkPdfLocalLabelDraftsDesktop(ctx) {
  const {hit,valueOf,ui,evaluate,until,shot,project}=ctx;
  const id=await editReady(ctx,E,6);
  const status=()=>ctx.host.runtime.dispatch('document.status',{id});
  const labels=async()=> (await tool(ctx,'document_read',{id,pdf:{scope:'overview'}})).content.pages.map(page=>page.label);
  const bytes=readFileSync(join(project,E));
  const original=await labels();
  assert.equal(original[5],'CAL-10');
  const draft=async()=>{
    await hit('select last page',thumbnail(6));await hit('page tab',tab('页面'));
    await pointClick(ctx,await expose(ctx,'设置页标签'));
    await valueOf(prop('前缀'),'DRAFT-');await valueOf(prop('此页的起始编号'),'11');
    const info=ui('.form-popover .pdf-range-summary');
    await until(()=>evaluate(info+'?.textContent.includes("DRAFT-11")'),'draft on 6');
    assert.deepEqual(await labels(),original);
  };
  const prior=await status();
  await draft();assert.deepEqual(await status(),prior);
  await shot('pdf-label-private');
  await submitProperty(ctx);await until(async()=>await cursor(ctx)===1,'commit label');
  const published=await labels();
  assert.deepEqual(published,[...original.slice(0,5),'DRAFT-11']);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await labels(),original);
  await historyStep(ctx,'重做',1);assert.deepEqual(await labels(),published);
  await historyStep(ctx,'撤销',0);
  await draft();
  const revision=(await status()).revision;
  await tool(ctx,'document_edit',{id,revision,edit:{operation:'insertBlankPage',position:2,width:480,height:500}});
  const inserted=await labels(),newer=await status();
  assert.equal(inserted.length,7);assert.ok(!inserted.includes('DRAFT-11'));
  const submit='.form-popover button[type=submit]';
  if(await evaluate('!!'+ui(submit)+' && !'+ui(submit)+'.disabled'))await submitProperty(ctx);
  const message=()=>evaluate('[...document.querySelectorAll(".form-popover,#notice")].map(e=>e.innerText).join(" ")');
  await until(async()=>/重新.*预览/u.test(await message()),'rejected old page selection')
    .catch(async err=>{ throw new Error(err.message+' '+await message()) });
  await shot('pdf-label-stale');
  assert.deepEqual(await status(),newer);assert.deepEqual(await labels(),inserted);
  assert.deepEqual(readFileSync(join(project,E)),bytes);
  console.log('PDF-K00-006/007',JSON.stringify({original,published,inserted,revision,after:newer.revision,warning:await message()}));
}
export async function checkPdfLocalLabelsDesktop(ctx){
  const {hit,shot,valueOf,ui,evaluate,until,project}=ctx;
  await editReady(ctx,E,3);
  const original=readFileSync(join(project,E));
  const audit=async(tag='DIVIDER',numbered=false)=>{
    const snap=await preview(ctx,3);
    assert.equal(snap.pageLabels[2].label,tag);assert.equal(snap.pageLabels[3].label,'CAL-8');
    const added=snap.pages[0].textItems.filter(item=>item.text==='FOOT-67');
    assert.equal(added.length,numbered?1:0);
    return added.map(t=>[t.x,t.y,t.fontSize,t.color,t.text]);
  };
  await hit('select DIVIDER',thumbnail(3));await hit('page tab',tab('页面'));await audit();
  await pointClick(ctx,await expose(ctx,'插入页面编号'));
  await valueOf(prop('前缀'),'FOOT-');await valueOf(prop('从此编号开始'),'67');
  assert.ok((await decorationPreview(ctx,3)).includes('不改变页标签'));await shot('pdf-L108-footer');
  await hit('number one physical page',activeDecor+action('应用'));await until(async()=>await cursor(ctx)===1,'page number');
  const foot=await audit('DIVIDER',true);
  await historyStep(ctx,'撤销',0);await audit();
  await historyStep(ctx,'重做',1);await audit('DIVIDER',true);
  await hit('stay on the same page',thumbnail(3));await hit('switch to label settings',tab('页面'));
  await pointClick(ctx,await expose(ctx,'设置页标签'));
  await valueOf(prop('编号方式','select'),'D');await valueOf(prop('前缀'),'UNIT-');await valueOf(prop('此页的起始编号'),'23');
  const info=ui('.form-popover .pdf-range-summary');
  await until(()=>evaluate(info+'?.textContent.includes("UNIT-23")'),'label range draft')
    .catch(async err=>{throw new Error(err.message+' '+await evaluate(info+'?.textContent'))});
  assert.equal(await evaluate(info+'.textContent'),'3 · DIVIDER → UNIT-23');
  await shot('pdf-L108-label');
  await submitProperty(ctx);await until(async()=>await cursor(ctx)===2,'logical label');
  assert.deepEqual(await audit('UNIT-23',true),foot);
  await historyStep(ctx,'撤销',1);await audit('DIVIDER',true);
  await historyStep(ctx,'重做',2);await audit('UNIT-23',true);
  await pointClick(ctx,await expose(ctx,'生成链接目录'));
  assert.equal(await evaluate(ui(prop('插入前页码'))+'.value'),'1');
  await shot('pdf-L108-contents');await dismissPageForm(ctx);assert.equal(await cursor(ctx),2);
  assert.deepEqual(readFileSync(join(project,E)),original);await saveCopy(ctx,E,'pdf-L108-number-label');
  assert.deepEqual(await audit('UNIT-23',true),foot);
}
export async function checkPdfLocalWaterDesktop(ctx){
  const {hit,shot,valueOf,ui,evaluate,until,project}=ctx;
  await editReady(ctx,E,2);const original=readFileSync(join(project,E));
  await hit('work on mixed paper sizes',thumbnail(2));await hit('show pages',tab('页面'));
  const texts=()=>Promise.all([2,3,4].map(n=>read(ctx,n)));
  const before=await texts();
  for(const command of ['添加文字水印','添加页眉','背景颜色']){
    await pointClick(ctx,await expose(ctx,command));
    await valueOf(prop('起始页'),'2');await valueOf(prop('结束页'),'4');
    if(command==='背景颜色')await valueOf(prop('颜色'),'#eedabc');
    else {
      await valueOf(prop('文字'),'Local proof');
      await valueOf(prop('水平偏移（pt）'),'5');await valueOf(prop('旋转角度'),command==='添加页眉'?'0':'24');
    }
    const data=[];
    for(const n of [2,4,3]){
      const summary=await decorationPreview(ctx,n);data.push(summary);
      assert.ok(summary.includes(command==='背景颜色'?'正文下方':'正文上方'));
      if(command==='添加文字水印')assert.ok(summary.includes((n===4?'114':'24')+'°'));
      await shot('pdf-L109-'+command+'-'+n);
    }
    await valueOf(prop('预览页'),'5');
    await hit('preview an excluded page',activeDecor+action('预览实际页面'));
    await until(()=>evaluate(ui('.pdf-decoration-status')+'?.textContent.includes("应用范围内")'),'out-of-range notice');
    await dismissPageForm(ctx);
    assert.equal(await cursor(ctx),0);assert.deepEqual(await texts(),before);
  }
  assert.deepEqual(readFileSync(join(project,E)),original);
}
const fieldPanel='dialog.pdf-field-editor[open] ';
const fieldInput=(label,tag='input')=>fieldPanel+tag+'[aria-label="'+label+'"]';
const fieldButton=name=>fieldPanel+action(name);
const dateForm='pdf-ui-form-date-calculation-20261210.pdf';
export const pdfLocalValidationFixtures=[dateForm];
export const pdfLocalActionsFixtures=['pdf-89-native-form-destination.pdf'];
async function selectWidget(ctx,name,pointer='double'){
  const field=await getField(ctx,name),widget=field.widgets[0],n=widget.pageNumber;
  const {ui,call,evaluate,until}=ctx;
  const [x,y,u,v]=widget.rect;
  const {width,height,cropBox}= (await preview(ctx,n)).pages[0];
  const pt=await until(()=>evaluate(`(()=>{
    const box=${ui(stage(n)+' .pdf-surface')}?.getBoundingClientRect();if(!box?.width)return;
    return {x:box.left+box.width*${((x+u)/2-cropBox[0])/width},y:box.bottom-box.height*${((y+v)/2-cropBox[1])/height}};
  })()`),'field coordinates');
  const right=pointer==='right';
  for(let clickCount=1;clickCount<=(pointer==='double'?2:1);clickCount++){
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...pt,button:right?'right':'left',clickCount,buttons:type==='mousePressed'?(right?2:1):0});
  }
  if(right)await ctx.hit('same field in context menu',menuItem('字段属性'));
  if(pointer!=='single')await checkFieldTitle(ctx,name);
}
async function checkFieldTitle(ctx,name){
  await ctx.until(()=>ctx.evaluate(ctx.ui(fieldPanel+'h3')+'?.textContent.endsWith(" · '+name+'")'),'field dialog for '+name);
}
async function fieldReady(ctx,file=H,n=2){
  await editReady(ctx,file,n);
  await ctx.hit('forms tab',tab('填写并签名'));await setFormMode(ctx,false);
}
async function saveSettings(ctx,step){
  await ctx.hit('apply field edit',fieldButton('应用字段属性')+':enabled');
  await ctx.until(async()=>await cursor(ctx)===step,'commit field settings '+step).catch(async err=>{
    throw new Error(err.message+' '+await ctx.evaluate(ctx.ui(fieldPanel+'.pdf-field-feedback')+'?.textContent'));
  });
  await ctx.until(()=>ctx.evaluate('!'+ctx.ui(fieldPanel.trim())),'close properties');
}
export async function checkPdfLocalFieldDesktop(ctx){
  const {hit,valueOf,ui,evaluate,until,shot,project}=ctx;
  await fieldReady(ctx);
  const original=readFileSync(join(project,H));
  const selected='.pdf-widget-transform-label[data-field-name="next"]';
  assert.ok(await evaluate(ui(ribbon('字段属性'))+'.disabled'));
  await selectWidget(ctx,'next','single');
  await until(()=>evaluate('!!'+ui(selected)),'prior selection next');
  await selectWidget(ctx,'next');
  const inspect=()=>evaluate('Array.from(document.querySelectorAll("dialog.pdf-field-editor nav button"),node=>node.innerText)');
  assert.deepEqual(await inspect(),['常规','外观','选项','格式与验证','动作']);
  assert.equal(await evaluate(ui(fieldInput('提示文字'))+'.value'),'Second page field');
  assert.equal(await evaluate(ui(fieldInput('可见范围','select'))+'.value'),'4');
  assert.match(await evaluate(ui(fieldPanel+'fieldset')+'.innerText'),/控件方向 0°/u);
  await valueOf(fieldInput('字段名'),'overlap');
  assert.match(await evaluate(ui('.pdf-field-feedback')+'.textContent'),/同名/u);
  assert.ok(await evaluate(ui(fieldButton('应用字段属性'))+'.disabled'));
  await shot('pdf-L122-duplicate');await hit('cancel rename',fieldButton('关闭'));
  assert.ok(await evaluate('!!'+ui(selected)));
  await selectWidget(ctx,'next','right');await shot('pdf-L120-context');await hit('close',fieldButton('关闭'));
  await hit('via inspector',action('完整字段属性'));await checkFieldTitle(ctx,'next');await hit('close',fieldButton('关闭'));
  await hit('via ribbon',ribbon('字段属性')+':enabled');await checkFieldTitle(ctx,'next');
  await hit('empty actions',fieldButton('动作'));assert.match(await evaluate(ui(fieldPanel+'fieldset:not([hidden])')+'.innerText'),/没有动作/u);
  await hit('format rules',fieldButton('格式与验证'));
  assert.equal(await evaluate(ui(fieldInput('格式','select'))+'.value'),'none');
  assert.equal(await evaluate(ui(fieldInput('数值验证','select'))+'.value'),'off');
  assert.ok(await evaluate(ui(fieldInput('最小值'))+'.disabled'));
  await shot('pdf-L125-none');
  await hit('original appearance',fieldButton('外观'));
  const get=label=>evaluate(ui(fieldInput(label))+'.value');
  assert.equal(await get('字体'),'Helvetica');assert.equal(await get('字号（pt）'),'12');
  assert.match(await evaluate(ui(fieldPanel+'fieldset:not([hidden])')+'.innerText'),/小四/u);
  assert.equal(await get('文字颜色'),'#1a1a1a');assert.equal(await get('填充颜色'),'#ffffff');
  assert.equal(await get('边框颜色'),'#1a1a1a');assert.equal(await get('边框宽度（pt）'),'1');
  assert.equal(await evaluate(ui(fieldInput('边框线型','select'))+'.value'),'S');
  await shot('pdf-L121-before');await hit('close',fieldButton('关闭'));
  await paperMouse(ctx,320,140,1,510,380,2);
  await until(()=>evaluate(ui(ribbon('字段属性'))+'?.disabled'),'disable properties with no active field');
  await selectWidget(ctx,'next');
  await valueOf(fieldInput('提示文字'),'Local amount');await pointClick(ctx,fieldInput('必填'));
  await pointClick(ctx,fieldInput('只读'));await valueOf(fieldInput('可见范围','select'),'0');
  await hit('appearance',fieldButton('外观'));
  for(const [label,value] of [['文字颜色','#007722'],['边框颜色','#2233ee'],['填充颜色','#ffedbb'],['边框宽度（pt）','2']])await valueOf(fieldInput(label),value);
  await valueOf(fieldInput('边框线型','select'),'D');
  await saveSettings(ctx,1);
  const verify=async()=>{
    const f=await getField(ctx,'next'),w=f.widgets[0];
    console.log('PDF-L121',f.flags,w.flags,w.appearanceCharacteristics,w.borderStyle,f.defaultAppearance);
    assert.deepEqual([f.value,f.defaultValue,f.alternateName,f.flags,w.flags],['Next value','Next value','Local amount',3,0]);
    assert.equal(w.borderStyle.width,2);assert.equal(w.borderStyle.style,'D');
    assert.deepEqual(w.appearanceCharacteristics.backgroundColor.map(n=>Math.round(n*255)),[255,237,187]);
    assert.deepEqual(w.appearanceCharacteristics.borderColor.map(n=>Math.round(n*255)),[34,51,238]);
  };
  await verify();await setFormMode(ctx,true);
  await until(()=>evaluate(ui('input[aria-label="Local amount"]')+'?.disabled'),'locked in fill mode');
  await shot('pdf-L122-readonly');
  await historyStep(ctx,'撤销',0);assert.equal((await getField(ctx,'next')).flags,0);
  await historyStep(ctx,'重做',1);await verify();assert.deepEqual(readFileSync(join(project,H)),original);
  await saveCopy(ctx,H,'pdf-L121-style');await verify();
  await valueOf('.document-reading-controls input[aria-label="页码"]','2');
  await waitPage(ctx,2);await shot('pdf-L121-reopened');
}
export async function checkPdfLocalLimitsDesktop(ctx){
  const {hit,evaluate,ui,until,shot,call}=ctx;
  await fieldReady(ctx);await selectWidget(ctx,'next');
  await hit('inspect options',fieldButton('选项'));
  assert.equal(await evaluate(ui(fieldInput('文字对齐','select'))+'.value'),'0');
  assert.equal(await evaluate(ui(fieldInput('多行'))+'.checked'),false);
  assert.equal(await evaluate(ui(fieldInput('字符上限'))+'.value'),'40');
  assert.equal(await evaluate(ui(fieldInput('默认显示'))+'.value'),'Next value');
  await shot('pdf-L123-options');await hit('close',fieldButton('关闭'));
  await setFormMode(ctx,true);
  const next=stage(2)+' .pdf-page-widget input[aria-label="Second page field"]';
  await pointClick(ctx,next,0,2);
  assert.equal(await evaluate('document.activeElement==='+ui(next)+' && !'+ui(fieldPanel.trim())),true);
  await evaluate(ui(next)+'.select()');
  await call('Input.insertText',{text:'1234567890'.repeat(4)});await call('Input.insertText',{text:'X'});
  assert.equal(await evaluate(ui(next)+'.value.length'),40);
  assert.match(await evaluate(ui(next)+'.closest(".pdf-page-widget").innerText'),/第 41 个/u);
  await shot('pdf-L123-41');
  await paperMouse(ctx,320,140,1,510,380,2);
  await until(async()=>await cursor(ctx)===1,'40 characters');
  const check=async expected=>{
    const f=await getField(ctx,'next');
    assert.equal(f.value,expected);assert.equal(f.defaultValue,'Next value');
  };
  await check('1234567890'.repeat(4));
  await until(()=>evaluate(ui(next)+'?.value.length===40 && '+ui(ribbon('重置表单'))+'?.disabled===false'),'show committed value before reset');
  await pointClick(ctx,await expose(ctx,'重置表单'));
  await shot('pdf-L123-reset-invoked');
  await until(async()=>await cursor(ctx)===2,'reset this form');await check('Next value');
  await historyStep(ctx,'撤销',1);await check('1234567890'.repeat(4));
  await historyStep(ctx,'撤销',0);await check('Next value');
  await historyStep(ctx,'重做',1);await historyStep(ctx,'重做',2);await check('Next value');
  await saveCopy(ctx,H,'pdf-L123-reset');await check('Next value');
}
export async function checkPdfLocalValidationDesktop(ctx){
  const {hit,evaluate,ui,valueOf,shot}=ctx;
  await fieldReady(ctx,dateForm,1);await selectWidget(ctx,'units_a');
  await hit('numeric rule',fieldButton('格式与验证'));
  await valueOf(fieldInput('格式','select'),'number');
  await valueOf(fieldInput('数值验证','select'),'bounds');
  await valueOf(fieldInput('最小值'),'8');await valueOf(fieldInput('最大值'),'4');
  assert.match(await evaluate(ui('.pdf-field-feedback')+'.innerText'),/最小值/u);
  assert.ok(await evaluate(ui(fieldButton('应用字段属性'))+'.disabled'));
  await shot('pdf-L125-inverted');
  await valueOf(fieldInput('最小值'),'1');await saveSettings(ctx,1);
  const check=async()=>{
    const f=await getField(ctx,'units_a');
    assert.deepEqual(f.numberRule.range,{min:1,max:4});assert.equal(f.numberRule.format.precision,2);
    assert.equal(f.value,'2');assert.equal(f.defaultValue,'2');
  };
  await check();await selectWidget(ctx,'units_a');await hit('inspect again',fieldButton('格式与验证'));
  await valueOf(fieldInput('格式','select'),'none');
  assert.match(await evaluate(ui('.pdf-field-feedback')+'.innerText'),/清除数值规则/u);
  assert.ok(await evaluate(ui(fieldButton('应用字段属性'))+'.disabled'));
  await shot('pdf-L125-keep');await hit('cancel',fieldButton('关闭'));await check();
  await historyStep(ctx,'撤销',0);assert.equal((await getField(ctx,'units_a')).numberRule,undefined);
  await historyStep(ctx,'重做',1);await check();
  const actions=async()=>{const item=await getField(ctx,'units_a');return item.additionalActions??item.widgets[0].additionalActions};
  const original=await actions();
  await selectWidget(ctx,'units_a');await hit('inspect F/K/V declarations',fieldButton('动作'));
  const description=await evaluate(ui(fieldPanel+'fieldset:not([hidden])')+'.innerText');
  console.log('PDF-L124',description,original?.map(a=>a.event));
  for(const label of ['格式化','输入','验证','保留声明'])assert.ok(description.includes(label));
  assert.deepEqual(original.map(a=>a.event).sort(),['F','K','V']);
  await shot('pdf-L124-number');await hit('change ink only',fieldButton('外观'));
  await valueOf(fieldInput('文字颜色'),'#009933');await saveSettings(ctx,2);
  await check();assert.deepEqual(await actions(),original);
  await historyStep(ctx,'撤销',1);await check();assert.deepEqual(await actions(),original);
  await historyStep(ctx,'重做',2);await check();assert.deepEqual(await actions(),original);
  await saveCopy(ctx,dateForm,'pdf-L125-number');await check();assert.deepEqual(await actions(),original);
}
export async function checkPdfLocalActionsDesktop(ctx){
  const file=pdfLocalActionsFixtures[0];
  await fieldReady(ctx,file,1);
  const before=await getField(ctx,'Intake.Code');
  await selectWidget(ctx,'ClearCode');await ctx.hit('inspect ResetForm',fieldButton('动作'));
  const description=await ctx.evaluate(ctx.ui(fieldPanel+'fieldset:not([hidden])')+'.innerText');
  console.log('PDF-L124',description);
  assert.match(description,/激活/u);assert.match(description,/重置表单.*Intake.Code/u);
  await ctx.shot('pdf-L124-reset');await ctx.hit('close without executing',fieldButton('关闭'));
  assert.equal(await cursor(ctx),0);assert.deepEqual(await getField(ctx,'Intake.Code'),before);
}
const formTree='pdf-14-form-tree-and-validation.pdf';
export const pdfLocalDataFixtures=[formTree];
export const pdfLocalBatchFixtures=['pdf-59-canal-print-range-and-paper.pdf','pdf-77-calibrated-rectilinear-measurement.pdf'];
export async function checkPdfLocalBatchDesktop(ctx){
  const {hit,ui,until,evaluate,shot,project,valueOf}=ctx;
  const [first,second]=pdfLocalBatchFixtures;
  const original=readFileSync(join(project,first));
  await editReady(ctx,first,2);
  await hit('printing from Tools',tab('工具'));
  const position=()=>evaluate('[document.querySelector(".pdf-page-status").innerText,document.querySelector(".pdf-zoom-status").innerText,document.querySelector(".pdf-document").scrollTop]');
  const initial=await position();
  const dialog='dialog.pdf-print-preview[open] ';
  const queue=dialog+'.pdf-print-queue ';
  const ready=n=>until(()=>evaluate('document.querySelectorAll("dialog.pdf-print-preview[open] [data-pdf-print-job-page] img").length==='+n+' && !'+ui(dialog+action('打印'))+'?.disabled'),'preview '+n+' sheets');
  const seq=()=>evaluate('Array.from(document.querySelectorAll(".pdf-print-preview[open] [data-pdf-print-job-page]"),n=>[n.dataset.pdfPrintSourceName,n.dataset.pdfPrintPage])');
  await hit('batch queue',ribbon('批量打印'));
  await ready(3);
  await hit('append file',dialog+action('添加打印文件…'));
  const picker='.path-picker[open] ';
  await hit('choose actual second PDF',picker+'.path-picker-row[data-path='+JSON.stringify(join(project,second))+']');
  await hit('confirm second PDF',picker+action('确认')+':enabled');
  await ready(5);
  for(const file of [first,second]){
    await hit('edit range for '+file,queue+action(file));
    await valueOf(dialog+'input[aria-label="打印页码范围"]','2');
    await hit('scope to page 2',dialog+action('应用打印范围和设置'));await ready(file===first?3:2);
  }
  await hit('move second to front',queue+action('前移 · '+second));await ready(2);
  assert.deepEqual(await seq(),[[second,'2'],[first,'2']]);
  await shot('pdf-L137-ordered');
  await hit('remove moved PDF',queue+action('移除 · '+second));await ready(1);
  assert.deepEqual(await seq(),[[first,'2']]);await shot('pdf-L137-only-G');
  await hit('cancel without printing',dialog+action('关闭'));
  await until(()=>evaluate('!'+ui(dialog.trim())),'leave print preview');
  assert.deepEqual(await position(),initial);assert.deepEqual(readFileSync(join(project,first)),original);
}
export async function checkPdfLocalDataDesktop(ctx){
  const {hit,evaluate,ui,until,project,shot,call,savedChecklistSamples}=ctx;
  const {writeFileSync}=await import('node:fs');
  const original=readFileSync(join(project,formTree));
  const mix='pdf-l117-intake.xfdf';
  writeFileSync(join(project,mix),'<?xml version="1.0" encoding="UTF-8"?><xfdf xmlns="http://ns.adobe.com/xfdf/"><fields><field name="station"><value>TEST</value></field><field name="status"><value>UNLISTED</value></field><field name="external"><value>UNMAPPED</value></field></fields></xfdf>');
  await editReady(ctx,formTree,2);await hit('open form',tab('填写并签名'));await setFormMode(ctx,true);
  const memo=stage(2)+' .pdf-page-widget textarea';
  const field=()=>getField(ctx,'inspection.memo');
  const old=await field();
  await pointClick(ctx,memo);
  await evaluate(ui(memo)+'.select()');
  await call('Input.insertText',{text:'Final B7'});
  assert.equal(await evaluate('document.activeElement==='+ui(memo)),true);
  assert.equal((await field()).value,old.value);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:savedChecklistSamples});
  await hit('export with current field still focused',ribbon('导出表单数据'));
  const file=join(savedChecklistSamples,formTree.replace('.pdf','.xfdf'));
  await until(()=>existsSync(file),'download XFDF with unblurred final value');
  assert.match(readFileSync(file,'utf8'),/Final B7/u);
  assert.equal((await field()).value,'Final B7');
  await hit('import XFDF with mixed results',ribbon('导入表单数据'));
  const picker='.path-picker[open] ';
  await hit('choose the local invalid import',picker+'.path-picker-row[data-path='+JSON.stringify(join(project,mix))+']');
  await hit('confirm data',picker+action('确认')+':enabled');
  const dialog='.pdf-form-import[open] ';
  const table=await until(()=>evaluate(ui(dialog+'tbody')+'?.innerText'),'compare values before import');
  console.log('PDF-L117',table);
  for(const word of ['NB-032','TEST','UNLISTED','UNMAPPED','可导入','未找到字段','值无效'])assert.ok(table.includes(word));
  await shot('pdf-L117-preview');await hit('cancel data import',dialog+action('关闭'));
  assert.equal((await getField(ctx,'station')).value,'NB-032');
  assert.equal(await cursor(ctx),1);await historyStep(ctx,'撤销',0);assert.equal((await field()).value,old.value);
  await historyStep(ctx,'重做',1);assert.equal((await field()).value,'Final B7');
  assert.deepEqual(readFileSync(join(project,formTree)),original);
  await saveCopy(ctx,formTree,'pdf-L117-accepted');assert.equal((await field()).value,'Final B7');
}
async function placeFieldValue(ctx,x,y,date=false,n=1){
  const {hit,ui,evaluate,until}=ctx;
  const {width,height}= (await preview(ctx,n)).pages[0];
  await hit(date?'fill date':'fill text',ribbon(date?'填写日期':'按位置填写')+':enabled');
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="annotation-point"'),'pick one location');
  await paperMouse(ctx,x,y,1,width,height,n);
  await until(()=>evaluate('!!'+ui(prop(date?'本地日期':'填写文字'))),'preview destination and content');
}
const fillSummary=ctx=>ctx.evaluate(ctx.ui('.form-popover .pdf-range-summary')+'.innerText');
export async function checkPdfLocalDateDesktop(ctx){
  const {hit,shot,valueOf,ui,evaluate,project,until}=ctx;
  const original=readFileSync(join(project,H));
  await editReady(ctx,H,1);await hit('form tools',tab('填写并签名'));
  const before=await annotations(ctx),value=async()=>(await getField(ctx,'overlap')).value;
  const select=async()=>{
    await valueOf(prop('本地日期'),'2026-12-15');await valueOf(prop('日期格式','select'),'mm/dd/yyyy');
    assert.match(await fillSummary(ctx),/12\/15\/2026/u);
  };
  await placeFieldValue(ctx,112,228,true);await select();
  assert.match(await fillSummary(ctx),/写入字段 overlap/u);
  await shot('pdf-L114-field');await dismissPageForm(ctx);assert.equal(await value(),'Original');
  await placeFieldValue(ctx,112,228,true);await select();await submitProperty(ctx);await readyStep(ctx,1);
  assert.equal(await value(),'12/15/2026');assert.equal((await annotations(ctx)).length,before.length);
  await placeFieldValue(ctx,302,92,true);await select();
  assert.match(await fillSummary(ctx),/可移动的文字批注/u);
  assert.ok(await evaluate('!!'+ui(prop('写入位置','select'))));await shot('pdf-L114-note');
  await dismissPageForm(ctx);assert.equal(await cursor(ctx),1);
  assert.equal((await annotations(ctx)).length,before.length);
  await placeFieldValue(ctx,302,92,true);await select();await submitProperty(ctx);await readyStep(ctx,2);
  const note=async()=>assert.ok((await annotations(ctx)).some(item=>item.subtype==='FreeText' && item.contents==='12/15/2026'));
  await note();await historyStep(ctx,'撤销',1);assert.equal((await annotations(ctx)).length,before.length);
  await historyStep(ctx,'撤销',0);assert.equal(await value(),'Original');
  await historyStep(ctx,'重做',1);await historyStep(ctx,'重做',2);await note();
  assert.deepEqual(readFileSync(join(project,H)),original);
  await saveCopy(ctx,H,'pdf-L114-date');await note();assert.equal(await value(),'12/15/2026');
}
export async function checkPdfLocalPlaceBodyDesktop(ctx){
  await editReady(ctx,A,1);await ctx.hit('form tools',tab('填写并签名'));
  const before=await joinedPageText(ctx),notes=await annotations(ctx);
  await placeFieldValue(ctx,120,88);
  await ctx.valueOf(prop('填写文字'),'Free entry');await ctx.valueOf(prop('写入位置','select'),'content');
  assert.match(await fillSummary(ctx),/页面正文/u);
  await ctx.shot('pdf-L115-body');await submitProperty(ctx);await readyStep(ctx,1);
  assert.match(await joinedPageText(ctx),/Free entry/u);assert.deepEqual(await annotations(ctx),notes);
  await historyStep(ctx,'撤销',0);assert.equal(await joinedPageText(ctx),before);
  await historyStep(ctx,'重做',1);await saveCopy(ctx,A,'pdf-L115-body');
  assert.match(await joinedPageText(ctx),/Free entry/u);assert.deepEqual(await annotations(ctx),notes);
}
export async function checkPdfLocalPlaceFieldDesktop(ctx){
  await editReady(ctx,formTree,1);await ctx.hit('form tools',tab('填写并签名'));
  const value=async()=>(await getField(ctx,'station')).value;
  const [x,y,u,v]=(await getField(ctx,'station')).widgets[0].rect;
  const before=await joinedPageText(ctx),notes=(await annotations(ctx)).length;
  await placeFieldValue(ctx,(x+u)/2,(y+v)/2);
  assert.match(await fillSummary(ctx),/写入字段 station/u);
  assert.ok(!await ctx.evaluate('!!'+ctx.ui(prop('写入位置','select'))));
  await ctx.valueOf(prop('填写文字'),'QA-017');await ctx.shot('pdf-L115-field');await submitProperty(ctx);await readyStep(ctx,1);
  assert.equal(await value(),'QA-017');await historyStep(ctx,'撤销',0);assert.equal(await value(),'NB-032');
  await historyStep(ctx,'重做',1);await saveCopy(ctx,formTree,'pdf-L115-station');
  assert.equal(await value(),'QA-017');assert.equal(await joinedPageText(ctx),before.replace('NB-032','QA-017'));assert.equal((await annotations(ctx)).length,notes);
}
const scanOnly='pdf-05-image-only-ocr.pdf';
export const pdfLocalOcrFixtures=[scanOnly,A];
export async function checkPdfLocalOcrDesktop(ctx){
  const {openOffice,resize,ui,evaluate,until,hit,valueOf,shot,project}=ctx;
  const original=readFileSync(join(project,scanOnly));
  await resize(1500,940);await owner(ctx);await openOffice(scanOnly,page(1));
  await hit('fit scan',action('适应整页'));await hit('edit scan',action('编辑')+'.document-mode');
  await hit('edit tab',tab('编辑'));await waitPage(ctx);
  const id=await ctx.activeDocument();
  const readPage=async pdf=>(await tool(ctx,'document_read',{id,pdf:{page:1,...pdf}})).content;
  const inspect=async()=>{
    const {streams}=await readPage({scope:'page'});
    assert.ok(streams.length>0);
    const contents=[];
    for(const {objectNumber,generationNumber} of streams) {
      const data=await readPage({scope:'content-stream',objectNumber,generationNumber,limit:100});
      assert.ok(data.complete && data.nodes.length>0);
      contents.push(data.nodes);
    }
    return {streams,contents,status:await ctx.host.runtime.dispatch('document.status',{id})};
  };
  const prior=await inspect();
  const scan=bar+action('本机识别当前页'),region=bar+action('框选本机识别');
  const click=async times=>pointClick(ctx,stage(1)+' .pdf-surface',0,times);
  await click(1);
  await until(()=>evaluate(ui(scan)+'?.offsetWidth>0'),'local recognition near image selection');
  await shot('pdf-L127-single');await click(2);
  assert.ok(await evaluate(ui(region)+'.offsetWidth>0'));
  await shot('pdf-L127-double');
  await hit('arm a local region',region);
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="ocr-area"'),'offer region OCR');
  await key(ctx,'Escape',27);
  await hit('back to current page',scan);
  const p='.pdf-ocr-panel ',dialog='.pdf-ocr-compare[open] ';
  const lang=p+'select[aria-label="识别语言"]';
  await until(()=>evaluate('!!'+ui(lang+' option[value="en-US"]')),'local languages');await valueOf(lang,'en-US');
  await hit('recognize the scan',p+action('识别当前页')+':enabled');
  const text=p+'[data-ocr-page="1"][data-ocr-status="done"] textarea';
  await until(()=>evaluate('!!'+ui(text)),'recognize native scan',30000);
  const compare=p+action('预览两种写入效果')+':enabled';
  const raster=async()=>until(()=>evaluate('!'+ui(dialog+'img')+'?.hidden && '+ui(dialog+'img')+'?.naturalWidth && '+ui(dialog+'img')+'.src'),'actual OCR output preview')
    .catch(async err=>{throw new Error(err.message+' '+await evaluate(ui(dialog+'[role=status]')+'?.innerText'))});
  await hit('preview hidden OCR',compare);
  const hidden=await raster();await shot('pdf-L129-search');
  assert.match(await evaluate(ui(dialog+'p')+'.innerText'),/第 1 页.*保留原图/u);
  await hit('switch to editable text',dialog+action('可见正文'));
  const editable=await raster();assert.ok(hidden!==editable);
  assert.match(await evaluate(ui(dialog+'p')+'.innerText'),/第 1 页.*可再编辑/u);
  await shot('pdf-L129-visible');await hit('back to lines',dialog+action('返回更正'));
  await until(()=>evaluate('document.activeElement==='+ui(text)),'focus correction');
  await evaluate(ui(text)+'.value="Adjusted";'+ui(text)+'.dispatchEvent(new Event("input",{bubbles:true}))');
  await hit('preview revision',compare);await raster();
  await hit('recheck visible text',dialog+action('可见正文'));assert.ok(await raster()!==editable);
  await key(ctx,'Escape',27);assert.equal(await cursor(ctx),0);
  assert.equal((await preview(ctx)).pages[0].textItems.length,0);
  await until(()=>evaluate('!'+ui(dialog.trim())),'close recognition preview');
  const after=await inspect();
  assert.deepEqual(after,prior);
  console.log('PDF-K00-004',JSON.stringify({streams:after.streams,ops:after.contents.map(nodes=>nodes.length),
    revision:after.status.revision,cursor:after.status.cursor,dirty:after.status.dirty}));
  assert.deepEqual(readFileSync(join(project,scanOnly)),original);
  await closeCurrent(ctx,scanOnly);await openOffice(A,page(1));
  if(await evaluate('!!'+ui(action('编辑')+'.document-mode')))await hit('edit native',action('编辑')+'.document-mode');
  await hit('edit tab',tab('编辑'));await waitPage(ctx);
  await gesture(ctx,await glyph(ctx,'White native text',2));
  assert.equal(await evaluate(ui(scan)+'.hidden'),true);
  await openText(ctx,'White native text',2);
  await shot('pdf-L127-native');await key(ctx,'Escape',27);
}
export async function checkPdfLocalFieldPrintDesktop(ctx){
  await fieldReady(ctx);await selectWidget(ctx,'next');
  await ctx.valueOf(fieldInput('可见范围','select'),'0');await saveSettings(ctx,1);
  await historyStep(ctx,'撤销',0);await historyStep(ctx,'重做',1);
  await saveCopy(ctx,H,'pdf-L122-screen-only');
  const {call,project,savedChecklistSamples,hit,ui,until,evaluate}=ctx;
  const {unlinkSync}=await import('node:fs');
  const path=join(project,H.replace('.pdf','-print.pdf'));
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  const d='dialog.pdf-print-preview[open] ';
  await hit('print reopened form','.document-reading-controls '+action('打印预览'));
  const save=async label=>{
    await until(()=>evaluate('!!'+ui(d+action('导出打印版 PDF')+':enabled')+' && '+ui(d+'[data-pdf-print-page="2"] img')+'?.naturalWidth'),'print both sheets');
    await hit('issue '+label,d+action('导出打印版 PDF'));
    await until(()=>existsSync(path)&&readFileSync(path).subarray(-120).includes(Buffer.from('%%EOF')),'physical print file');
    const copy=join(savedChecklistSamples,label+'.pdf');
    copyFileSync(path,copy);unlinkSync(path);
    return [1,2].map(n=>execFileSync('pdftoppm',['-f',String(n),'-l',String(n),'-r','96','-png',copy]));
  };
  const shown=await save('pdf-L122-print-widgets');
  await hit('hide all widgets',d+'input[aria-label="打印表单外观"]');
  const hidden=await save('pdf-L122-print-none');
  assert.ok(!shown[0].equals(hidden[0]),'printed field on page one');
  assert.ok(shown[1].equals(hidden[1]),'page two field is screen only');
}
const metadataPdf='pdf-04-annotations-and-attachment.pdf';
export const pdfLocalProtectionFixtures=[metadataPdf];
export const pdfLocalResourcesFixtures=['pdf-51-harbor-tag-table-controls.pdf',metadataPdf];
export async function checkPdfLocalProtectionDesktop(ctx){
  const {ui,evaluate,hit,until,shot,project}=ctx;
  await editReady(ctx,metadataPdf,1);
  const original=readFileSync(join(project,metadataPdf));
  await hit('protection page',tab('保护'));
  await hit('compare four purposes',ribbon('保护任务说明'));
  const guide=await until(()=>evaluate(ui('.pdf-protection-guide')+'?.innerText'),'scope of each task');
  for(const word of ['权限','定稿','编辑','脱敏','清理','元数据'])assert.ok(guide.includes(word));
  await shot('pdf-L136-purposes');await key(ctx,'Escape',27);
  for(const [cmd,selector,suffix] of [
    ['PDF 保护设置','.pdf-protection-dialog[open]','protected'],
    ['导出脱敏副本','.pdf-text-redaction[open]','redacted'],
    ['生成清理副本','.pdf-clean-copy[open]','clean']
  ]){
    await hit(cmd,ribbon(cmd)+':enabled');
    const info=await until(()=>evaluate(ui(selector)+'?.innerText'),'show '+cmd);
    console.log('PDF-L136',cmd,info.slice(0,190));
    assert.ok(info.includes(metadataPdf.replace('.pdf','-'+suffix+'.pdf')));
    await shot('pdf-L136-'+suffix);
    await hit('cancel '+cmd,selector+' '+action('关闭'));
    await until(()=>evaluate('!'+ui(selector)),'dismiss '+cmd);
    assert.equal(await cursor(ctx),0);
  }
  assert.deepEqual(readFileSync(join(project,metadataPdf)),original);
}
export async function checkPdfLocalResourcesDesktop(ctx){
  const {ui,evaluate,until,hit,shot,project}=ctx;
  const file=pdfLocalResourcesFixtures[0];
  const original=readFileSync(join(project,file));
  await editReady(ctx,file,1);
  const initial=await preview(ctx);
  assert.ok(initial.formFields.length && initial.pages[0].images.length);
  await hit('tools',tab('工具'));
  await hit('add an attachment',ribbon('添加附件')+':enabled');
  const picker='.path-picker[open] ';
  await hit('attach test PDF',picker+'.path-picker-row[data-path='+JSON.stringify(join(project,metadataPdf))+']');
  await hit('confirm attachment',picker+action('确认')+':enabled');
  await readyStep(ctx,1);
  const check=async()=>{
    const data=await preview(ctx);
    assert.equal(data.attachments.length,1);
    assert.equal(data.formFields.length,initial.formFields.length);
    assert.equal(data.pages[0].images.length,initial.pages[0].images.length);
  };
  await check();await hit('image compression',ribbon('扫描校正'));
  assert.match(await evaluate(ui('.pdf-compress-purpose')+'.innerText'),/不降低像素尺寸.*有损.*无损/u);
  await ctx.valueOf('.pdf-scan-panel input[aria-label="JPEG 质量"]','80');
  await shot('pdf-L132-jpeg');
  await hit('conversion',tab('转换'));
  await hit('inspect unused resources',ribbon('清理未使用的资源'));
  const notice=await until(()=>evaluate('document.querySelector("dialog[data-pdf-resource-cleanup] .pdf-output-purpose")?.innerText'),'actual resource policy');
  assert.match(notice,/完整重写.*图片、附件和表单.*不降低图片分辨率.*原件保留/u);
  assert.ok(notice.includes('-resource-clean.pdf'));
  await shot('pdf-L132-compression');await key(ctx,'Escape',27);await check();
  await historyStep(ctx,'撤销',0);assert.equal((await preview(ctx)).attachments?.length??0,0);
  await historyStep(ctx,'重做',1);await check();assert.deepEqual(readFileSync(join(project,file)),original);
  await saveCopy(ctx,file,'pdf-L132-input');await check();
}
export async function checkPdfLocalExtractDesktop(ctx){
  const {ui,call,hit,evaluate,shot,until,savedChecklistSamples,project}=ctx;
  const original=readFileSync(join(project,A));
  await editReady(ctx,A,1);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:savedChecklistSamples});
  const file=async suffix=>{
    const dest=join(savedChecklistSamples,A.replace('.pdf',suffix));
    await until(()=>existsSync(dest)&&readFileSync(dest).length>0,'download '+suffix);
    return readFileSync(dest);
  };
  const dialog='.pdf-selection-output[open] ';
  await dragLine(ctx,1,'Italic');
  const pos=await glyph(ctx,'Italic',2);
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...pos,button:'right',clickCount:1,buttons:type==='mousePressed'?2:0});
  await until(()=>evaluate('!!'+ui(menuItem('复制'))),'copy selection command');
  await hit('only the selected original text',menuItem('提取所选文字'));
  assert.equal(await evaluate(ui(dialog+'pre')+'.textContent'),'Italic');await shot('pdf-L131-selection');
  await hit('save selection',dialog+action('下载所选内容'));assert.equal((await file('-selection.txt')).toString(),'Italic');
  await paperMouse(ctx,224,154);
  const bitmap=(await preview(ctx)).pages[0].images[0];
  await hit('picture tools after selected bitmap',tab('图片格式'));
  await hit('extract single bitmap',ribbon('提取选中原图')+':enabled');
  const projection=await until(()=>evaluate(ui(dialog+'img')+'?.naturalWidth && '+ui(dialog+'img')+'.src'),'inspect uncropped original');
  assert.match(await evaluate(ui(dialog+'header')+'.textContent'),/裁剪范围外/u);
  await shot('pdf-L069-original');await hit('download embedded image',dialog+action('下载所选内容'));
  const img=await file('-p1-original.png');
  assert.ok(img.equals(Buffer.from(projection.split(',')[1],'base64')));
  const dimensions=bytes=>[bytes.readUInt32BE(16),bytes.readUInt32BE(20)];
  assert.deepEqual(dimensions(img),[bitmap.intrinsicWidth,bitmap.intrinsicHeight]);
  await hit('render entire page',ribbon('导出当前整页图像'));
  const whole='dialog.pdf-image-output[open] ';
  const png=await until(()=>evaluate(ui(whole+'img')+'?.naturalWidth && '+ui(whole+'img')+'.src'),'render complete paper');
  await shot('pdf-L069-page');
  await hit('download page PNG',whole+action('导出 PNG')+':enabled');
  const output=await file('-1.png');
  assert.ok(output.equals(Buffer.from(png.split(',')[1],'base64')));
  console.log('PDF-L069',dimensions(img),dimensions(output));
  assert.notDeepEqual(dimensions(output),dimensions(img));
  const verify=await evaluate(`(async()=>{
    const image=new Image();image.src=${JSON.stringify(png)};await image.decode();
    const c=document.createElement('canvas');c.width=510;c.height=380;
    const g=c.getContext('2d');g.drawImage(image,0,0,510,380);
    const pixels=g.getImageData(80,90,110,37).data;
    let red=0;for(let i=0;i<pixels.length;i+=4)if(pixels[i]>128&&pixels[i+1]<95&&pixels[i+2]<95)red++;
    return red;
  })()`);
  assert.ok(verify>30,'full page includes red native text');
  await hit('conversion tools',tab('转换'));await hit('export all text',ribbon('导出全文纯文本'));
  const all=(await file('.txt')).toString();for(const word of ['Italic','White native text','Turn type','Unchanged footer'])assert.ok(all.includes(word));
  assert.equal(await cursor(ctx),0);assert.deepEqual(readFileSync(join(project,A)),original);
}
const skewedScan='pdf-21-scan-adjustments-and-export.pdf';
export const pdfLocalDeskewFixtures=[skewedScan,E];
export async function checkPdfLocalDeskewDesktop(ctx){
  const {hit,openOffice,project,evaluate,ui,valueOf,shot,until}=ctx;
  await ctx.resize(1480,940);await owner(ctx);
  for(const file of [skewedScan,E]){
    await openOffice(file,page(1));
    const original=readFileSync(join(project,file));
    if(await evaluate('!!'+ui(action('编辑')+'.document-mode')))await hit('edit',action('编辑')+'.document-mode');
    await hit('Tools',tab('工具'));await hit('scan correction',ribbon('扫描校正'));
    const p='.pdf-scan-panel ';
    assert.match(await evaluate(ui(p+'.pdf-scan-purpose')+'.innerText'),/纠偏.*永久.*临时.*原生文字/u);
    await valueOf(p+'input[aria-label="纠偏角度"]','1.5');
    await hit('preview 1.5 degrees',p+action('预览校正'));
    if(file===skewedScan){
      const images='dialog.pdf-scan-preview[open] img';
      await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(images)+').length===2 && Array.from(document.querySelectorAll('+JSON.stringify(images)+')).every(i=>i.naturalWidth)'),'actual before/after scan').catch(async err=>{throw new Error(err.message+' '+await evaluate(ui(p+'[role=status]')+'?.innerText'))});
      assert.ok(await evaluate(ui(images+'[data-side=before]')+'.src!=='+ui(images+'[data-side=after]')+'.src'));
      await shot('pdf-L110-scan');await hit('cancel scan',action('关闭预览'));
    }else{
      const message=await until(()=>evaluate(ui(p+'[role=status]')+'?.innerText'),'native text page rejection');
      console.log('PDF-L110',message);assert.match(message,/没有可单独校正的扫描图像.*原生文字/u);await shot('pdf-L110-text');
      assert.ok((await read(ctx)).length>0);
    }
    assert.equal(await cursor(ctx),0);assert.deepEqual(readFileSync(join(project,file)),original);
    if(file===skewedScan)await closeCurrent(ctx,file);
  }
}
export async function checkPdfLocalPlaybackDesktop(ctx) {
  const {hit,evaluate,ui,openOffice,resize,until,project,valueOf,shot}=ctx;
  const source=readFileSync(join(project,B));
  await resize(1540,980);await owner(ctx);await openOffice(B,page(1));
  const top='.document-reading-controls ';
  const control=name=>top+action(name);
  const field=top+'input[type=number]';
  if(await evaluate(ui(control('连续滚动'))+'.getAttribute("aria-pressed")!=="true"'))await hit('continuous',control('连续滚动'));
  await valueOf(top+'input[data-zoom]','125');
  await valueOf(field,'4');
  const view=()=>evaluate('({page:'+ui(field)+'.value,top:'+ui('.document-body')+'.scrollTop,zoom:'+ui(top+'input[data-zoom]')+'.value})');
  await until(async()=>{const v=await view();return v.page==='4'&&v.zoom==='125%'&&v.top>1500},'B page 4');
  const origin=await view();
  const back=async()=>until(async()=>{
    const v=await view();
    return v.page===origin.page && v.zoom===origin.zoom && Math.abs(v.top-origin.top)<3 && await evaluate('!document.fullscreenElement');
  },'page 4 original position').catch(async err=>{throw new Error(err.message+JSON.stringify([origin,await view()]))});
  for(const [name,description] of [['专注阅读','隐藏工具，手动翻页'],['自动滚动','保留工具，连续自动滚动'],['全屏放映','按页面停留时间']]){
    assert.ok((await evaluate(ui(control(name))+'.getAttribute("aria-description")')).includes(description));
    await pointClick(ctx,control(name));
    if(name==='专注阅读'){
      await until(()=>evaluate('!!document.querySelector(".document-body:fullscreen .pdf-exit-focus")'),'focused viewport');
      await evaluate('document.fullscreenElement.scrollBy(0,275)');
      await shot('pdf-L016-focus');
    }else if(name==='自动滚动'){
      await until(async()=>(await view()).top>origin.top+20,'reader moves automatically');
      await shot('pdf-L016-scroll');
    }else{
      await until(()=>evaluate('!!document.querySelector(\'.pdf-presentation:fullscreen .pdf-presentation-page[data-page="4"] canvas\')'),'real slide on page 4');
      await shot('pdf-L016-slide');
    }
    await key(ctx,'Escape',27);await back();
    assert.equal(await evaluate(ui(control('自动滚动'))+'.getAttribute("aria-pressed")'),'false');
  }
  assert.deepEqual(readFileSync(join(project,B)),source);assert.equal(await cursor(ctx),0);
}
export async function checkPdfRibbonCaptionsDesktop(ctx) {
  const {evaluate,ui,until,shot,project}=ctx;
  const original=readFileSync(join(project,A));
  await editReady(ctx,A,1);
  const before=await cursor(ctx);
  const opening=await evaluate('document.documentElement.dataset.theme');
  const inspect=async label=>{
    await pointClick(ctx,tab(label));
    await until(()=>evaluate('!!'+ui(tab(label)+'[aria-selected=true]')),'activate '+label);
    const row=await evaluate(`(async()=>{
      await document.fonts.ready;
      await new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(done)));
      const body=document.querySelector('.document-ribbon .office-ribbon-body:not([hidden])');
      const groups=[...body.querySelectorAll('.office-tool-group')];
      const controls=groups.flatMap(g=>[...g.querySelectorAll('button[data-office-command]')]);
      const rect=body.getBoundingClientRect();
      return {
        theme:document.documentElement.dataset.theme,width:rect.width,height:rect.height,
        names:groups.map(g=>g.getAttribute('role')==='group'&&g.getAttribute('aria-label')),
        captions:[...body.querySelectorAll('.office-group-caption')].map(n=>n.textContent),
        commands:controls.length, unnamed:controls.filter(b=>!b.getAttribute('aria-label')).length,
        insets:groups.filter(g=>!g.inert).map(g=>{
          const box=g.querySelector('.office-group-controls').getBoundingClientRect();
          return [box.top-rect.top,rect.bottom-box.bottom];
        }),
      };
    })()`);
    if(label==='开始'){
      const {nodes}=await ctx.call('Accessibility.getFullAXTree');
      const exposed=new Set(nodes.filter(n=>!n.ignored && n.role?.value==='group').map(n=>n.name?.value));
      row.accessibleGroups=row.names.filter(name=>exposed.has(name));
      assert.deepEqual(row.accessibleGroups,row.names);
    }
    console.log('PDF-UL01-009',label,JSON.stringify(row));
    if(['开始','编辑','图片格式'].includes(label))await shot('pdf-ribbon-'+row.theme+'-'+label);
    assert.ok(row.names.length && row.names.every(Boolean),label+' keeps accessible group names');
    assert.deepEqual(row.captions,[],label+' omits redundant group captions');
    assert.ok(row.commands>0 && !row.unnamed,label+' keeps named commands');
    assert.ok(row.insets.length && row.insets.every(([top,bottom])=>top>=0 && bottom>=0 && Math.abs(top-bottom)<=2),
      label+' leaves no empty caption row');
  };
  for(const mode of [opening,opening==='dark'?'light':'dark']){
    if(mode!==opening)await theme(ctx,mode==='light');
    for(const label of ['开始','页面','批注','工具','填写并签名','保护','转换','编辑'])await inspect(label);
    await paperMouse(ctx,224,154);
    await inspect('图片格式');
    assert.equal(await evaluate(ui(bar+'.pdf-image-dimensions input[aria-label="图片宽度（pt）"]')+'.valueAsNumber'),230);
  }
  await theme(ctx,opening==='light');
  assert.equal(await cursor(ctx),before);
  assert.deepEqual(readFileSync(join(project,A)),original);
}

export const pdfLocalTabsFixtures=[A,E];
export async function checkPdfLocalTabsDesktop(ctx) {
  const {hit,evaluate,ui,call,until,project,openOffice,shot,toggleMax}=ctx;
  const sourceA=readFileSync(join(project,A)),sourceE=readFileSync(join(project,E));
  const switchTo=async file=>{
    const node='.tab button.title[aria-label='+JSON.stringify(file)+']';
    await pointClick(ctx,node);
    await until(()=>evaluate(ui(node)+'.closest(".tab").dataset.active==="true" && !!document.querySelector(".pdf-document .pdf-surface")'),'switch to '+file);
    await waitPage(ctx,file===E?3:1);
  };
  const shortcut=async letter=>{
    await evaluate(ui('.pdf-document')+'.focus({preventScroll:true})');
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:letter,code:'Key'+letter.toUpperCase(),windowsVirtualKeyCode:letter.toUpperCase().charCodeAt(0),modifiers:process.platform==='darwin'?4:2});
  };
  const pin=panel+action('固定查找结果');
  const checkQuery=async (q,index,total,p)=>until(()=>evaluate(ui(queryField)+'?.value==='+JSON.stringify(q)+'&&'+ui(hits)+'?.textContent==="'+index+' / '+total+'" && !!'+ui(row(index)+'[aria-current][data-page="'+p+'"]')+' && !!'+ui(stage(p)+' .pdf-active-search i')),'restore search '+q+' on page '+p);
  const width=bar+'.pdf-image-dimensions input[aria-label="图片宽度（pt）"]';
  await editReady(ctx,A,1);await paperMouse(ctx,224,154);await hit('image format',tab('图片格式'));
  const selected=w=>until(()=>evaluate(ui(width)+'?.valueAsNumber==='+w+' && '+ui(tab('图片格式'))+'?.getAttribute("aria-selected")==="true"'),'selected picture and active format, '+w);
  await selected(230);
  await toggleMax(false);await openOffice(E,page(1));
  assert.equal(await evaluate('!!'+ui(width)+'||!!'+ui(queryField)),false);
  await search(ctx,'page',3);await hit('second E match',row(2));await checkHit(ctx,2,3,'DIVIDER',3,'page');
  if(await evaluate('!!'+ui(action('编辑')+'.document-mode')))await hit('edit E',action('编辑')+'.document-mode');await hit('E tools',tab('工具'));
  await checkQuery('page',2,3,3);
  await hit('thumbnails on the left',action('导航缩略图'));
  await checkQuery('page',2,3,3);
  assert.equal(await evaluate(ui(pin)+'.getAttribute("aria-pressed")'),'true');
  await paperMouse(ctx,364,102,1,612,792,3);
  await checkQuery('page',2,3,3);await hit('collapse E',action('折叠功能区'));
  await shot('pdf-L008-E');
  await switchTo(A);await waitPage(ctx);await shot('pdf-L008-return');
  console.log('tabs:A',await evaluate('[document.querySelector(".document-mode")?.outerHTML,document.querySelector(".document-ribbon [aria-selected=true]")?.textContent,document.querySelector(".pdf-context")?.innerText,document.querySelector(".tab[data-active=true]")?.innerText]'));
  await selected(230);
  assert.equal(await evaluate('!!'+ui(queryField)+'||!!'+ui('.pdf-active-search i')),false);
  await enterNumber(ctx,width,115);await pointClick(ctx,bar+action('应用尺寸')+':enabled');await readyStep(ctx,1);
  console.log('tabs after change',await evaluate('[document.querySelector(".document-ribbon [aria-selected=true]")?.textContent,document.querySelector(".pdf-context")?.innerText,'+ui(width)+'?.value]'));
  await shot('pdf-L008-A');await selected(115);
  await switchTo(E);await checkQuery('page',2,3,3);
  await hit('expand E',action('展开功能区'));
  assert.equal(await evaluate(ui(tab('工具'))+'.getAttribute("aria-selected")'),'true');
  await shortcut('z');await shortcut('s');assert.equal(await cursor(ctx),0);
  await switchTo(A);await selected(115);assert.equal(await cursor(ctx),1);
  assert.deepEqual(readFileSync(join(project,A)),sourceA);
  await shortcut('z');await readyStep(ctx,0);await historyStep(ctx,'重做',1);await waitPage(ctx);
  await shortcut('s');
  await until(()=>!readFileSync(join(project,A)).equals(sourceA),'Cmd+S only writes the active PDF');
  await until(()=>evaluate('!document.querySelector(".tab[data-active=true] .tab-dirty:not([hidden])")'),'saved A in active editor');await waitPage(ctx);
  await search(ctx,'Turn',1).catch(async err=>{await shot('pdf-L025-find-issue');throw new Error(err.message+await evaluate('[document.querySelector(".pdf-results")?.innerText,document.querySelector(".pdf-find-count")?.innerText,document.querySelector(".pdf-results input")?.value]'))});await checkQuery('Turn',1,1,1);
  await pointClick(ctx,pin);await paperMouse(ctx,345,266);
  await until(()=>evaluate(ui('.pdf-results')+'.hidden'),'unpin then click the paper');
  await switchTo(E);await checkQuery('page',2,3,3).catch(async error=>{await shot('pdf-L025-restore-issue');console.log('after E',await evaluate('[document.querySelector(".pdf-results")?.innerText,document.querySelector(".pdf-results input")?.value,document.querySelector(".pdf-results")?.hidden,document.querySelector(".pdf-page-status")?.textContent,document.querySelector(".pdf-find-count")?.textContent]'));throw error});
  assert.equal(await evaluate(ui(pin)+'.getAttribute("aria-pressed")'),'true');
  await shot('pdf-L025-E');
  await switchTo(A);assert.equal(await evaluate(ui('.pdf-results')+'.hidden'),true);
  await shortcut('f');await checkQuery('Turn',1,1,1);
  assert.equal(await evaluate(ui(pin)+'.getAttribute("aria-pressed")'),'false');
  await shot('pdf-L025-A');
  await hit('close A results',panel+action('关闭查找结果'));
  await switchTo(E);await checkQuery('page',2,3,3);
  assert.deepEqual(readFileSync(join(project,E)),sourceE);
  await switchTo(A);await ctx.reopenSavedOffice(A,page(1));
  assert.equal((await preview(ctx)).pages[0].images[0].editablePlacement.width,115);
}
export async function checkPdfLocalBoxToolsDesktop(ctx) {
  const {resize,hit,evaluate,ui,until,shot,call}=ctx;
  await editReady(ctx,A,1);
  const tools='.pdf-box-tools';
  const move=async(x,y)=>evaluate(`(async()=>{
    const v=${ui('.pdf-document')},b=${ui(stage(1))}.getBoundingClientRect(),r=v.getBoundingClientRect();
    v.scrollBy(b.left+b.width*${x/510}-r.left-r.width/2,b.top+b.height*${1-y/380}-r.top-r.height/2);
    await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
  })()`);
  const visible=()=>evaluate(`(()=>{
    const n=${ui(tools)},el=${ui(input)};if(!n||!el||getComputedStyle(n).visibility!=='visible')return;
    const b=n.getBoundingClientRect(),i=el.getBoundingClientRect(),v=${ui('.pdf-document')}.getBoundingClientRect();
    if(b.left<v.left||b.right>v.right||b.top<v.top||b.bottom>v.bottom||!el.contains(document.elementFromPoint(i.left+5,i.top+i.height/2)))return;
    if(b.bottom<=i.top)return 'above';if(b.top>=i.bottom)return 'below';
    if(b.left>i.right||b.right<i.left)return 'beside';
  })()`);
  for(const w of [1460,940]){
    await resize(w,890);
    await evaluate(ui('.pdf-status-zoom-slider')+'.value="200";'+ui('.pdf-status-zoom-slider')+'.dispatchEvent(new Event("input",{bubbles:true}))');
    await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="200%"'),'200%');
    for(const [edge,x,y] of [['top',230,376],['right',425,258],['bottom',180,37]]){
      await move(x,y);
      await hit('insert near '+edge,ribbon('在页上添加文字'));
      await paperDrag(ctx,x,y,x+80,y-32);
      await until(()=>evaluate('document.activeElement==='+ui(input)),'caret at '+edge);
      await call('Input.insertText',{text:'Box'});
      const placement=await until(visible,'toolbar beside caret '+edge);
      console.log('PDF-L061',w,edge,placement);
      if(edge==='top')assert.equal(placement,'below');
      if(edge==='bottom')assert.equal(placement,'above');
      await shot('pdf-L061-'+w+'-'+edge);
      if(edge==='top'){
        await move(x,5);await until(async()=>!await visible(),'hide old strip on scroll');await move(x,y);
        await until(visible,'return to visible box');
      }
      if(w===940&&edge==='bottom'){
        await pointClick(ctx,tools+' '+action('应用正文框'));await readyStep(ctx,1);
        await pickNative(ctx,'Box');await handleCenter(ctx,'rotate');
        await shot('pdf-L061-rotate');await historyStep(ctx,'撤销',0);await historyStep(ctx,'重做',1);
        await saveCopy(ctx,A,'pdf-L061-box');assert.ok((await joinedPageText(ctx)).includes('Box'));
      }else{
        if(edge==='right')await key(ctx,'Escape',27);else await pointClick(ctx,tools+' '+action('取消正文框'));
        assert.equal(await cursor(ctx),0);
      }
      assert.equal(await evaluate('!!'+ui(tools)),false);
    }
  }
}
export async function checkPdfLocalScaleDesktop(ctx) {
  const {hit,evaluate,ui,until,shot,call,valueOf}=ctx;
  await editReady(ctx,C,1);await hit('review',tab('批注'));
  const ratio=prop('每 72 个页面单位对应的长度');
  const chooseScale=async(v)=>{
    await hit('scale before drawing',ribbon('测量比例'));
    await valueOf(prop('单位'),'cm');await valueOf(ratio,v);await submitProperty(ctx);
    await until(()=>evaluate('!'+ui(ratio)),'saved scale');
  };
  const point=async (x,y)=>evaluate(`(()=>{
    const r=${ui(stage(1))}.getBoundingClientRect();
    return {x:r.left+r.width*${x/612},y:r.top+r.height*${1-y/792}};
  })()`);
  const hint='.pdf-sketch-hint:not([hidden])';
  const drawing=async(area,step)=>{
    await hit('pick measurement',ribbon(area?'面积测量':'距离测量'));
    const a=await point(185,350),b=await point(285,350);
    if(area)for(const p of [a,b,await point(285,430),await point(185,430)])await gesture(ctx,p);
    else await call('Input.dispatchMouseEvent',{type:'mousePressed',...a,buttons:1,button:'left',clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...area?a:b,buttons:area?0:1,button:'left'});
    const label=await until(()=>evaluate(ui(hint)+'?.innerText'),'live reading');
    console.log('PDF-L085',label);assert.ok(label.includes('72 页面单位 = 7.2 cm'));assert.equal(label.includes('cm²'),area);
    await shot('pdf-L085-'+step);
    if(area)await gesture(ctx,a);else await call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,buttons:0,button:'left',clickCount:1});
    await until(()=>evaluate(ui(ratio)+'?.value==="7.2"'),'active calibration');
    await submitProperty(ctx);await readyStep(ctx,step);
  };
  const values=async()=>(await preview(ctx)).pages[0].annotations.filter(a=>a.measurement?.unitPerPoint===.1).map(a=>[a.measurement.value,a.measurement.unit]);
  await chooseScale('7.2');await drawing(false,1);const line=await values();
  assert.equal(line.length,1);assert.equal(line[0][1],'cm');assert.ok(Math.abs(line[0][0]-10)<.2);
  await drawing(true,2);const both=await values();
  console.log('PDF-L085',both);assert.equal(both.length,2);assert.equal(both[1][1],'cm^2');assert.ok(Math.abs(both[1][0]-80)<2);
  await pointClick(ctx,'.pdf-zoom-status');await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="100%"'),'zoom to actual size');
  await chooseScale('12');assert.deepEqual(await values(),both);
  await historyStep(ctx,'撤销',1);assert.deepEqual(await values(),line);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await values(),[]);
  await historyStep(ctx,'重做',1);assert.deepEqual(await values(),line);
  await historyStep(ctx,'重做',2);assert.deepEqual(await values(),both);
  await saveCopy(ctx,C,'pdf-L085');assert.deepEqual(await values(),both);await shot('pdf-L085-reopen');
}
export const pdfLocalEraseFixtures=[A,C,greenPic];
export async function checkPdfLocalEraseDesktop(ctx) {
  const {evaluate,ui,hit,shot,until}=ctx;
  await editReady(ctx,A,1);
  const baseline=await joinedPageText(ctx),pictures=await stateOfPhotos(ctx);
  await hit('review',tab('批注'));
  const menu=()=>hit('ink or appearance',ribbon('墨迹橡皮擦'));
  for(const [x,y] of [[110,270],[224,154]]){
    await menu();
    assert.ok(await evaluate('!!'+ui(menuItem('彻底移除内容请用「保护」中的「导出脱敏副本」')+':disabled')));
    await hit('ink only',menuItem('擦除整条墨迹'));
    await paperDrag(ctx,x,y,x+8,y-2);
    await until(()=>evaluate('document.querySelector("#notice").textContent.includes("未碰到可擦除的墨迹")&&!document.querySelector(".pdf-ink-eraser-cursor")'),'reject direct erasure');
    await shot('pdf-L076-'+x);assert.equal(await cursor(ctx),0);
  }
  await menu();await shot('pdf-L076-scope');await hit('cover only',menuItem('涂白区域（仅遮盖）'));
  await paperDrag(ctx,65,299,198,247);await readyStep(ctx,1);
  const check=async()=>{
    const all=(await preview(ctx)).pages[0].annotations;
    console.log('PDF-L076',all.map(a=>[a.subtype,a.contents,a.color,a.rect]));
    const white=all.find(a=>a.subtype==='Square' && a.contents?.includes('底层内容仍可读取'));
    assert.ok(white);assert.deepEqual(white.color,[1,1,1]);
    assert.equal(await joinedPageText(ctx),baseline);assert.deepEqual(await stateOfPhotos(ctx),pictures);
    const count=await evaluate(`(()=>{
      const c=${ui(page(1))},g=c.getContext('2d'),p=g.getImageData(81*c.width/510,94*c.height/380,98*c.width/510,31*c.height/380).data;
      let red=0;for(let i=0;i<p.length;i+=4)if(p[i]>128&&p[i+1]<95&&p[i+2]<95)red++;return red;
    })()`);
    assert.equal(count,0);
  };
  await check();await shot('pdf-L076-covered');
  await historyStep(ctx,'撤销',0);await waitPage(ctx);assert.equal((await annotations(ctx)).length,0);
  await historyStep(ctx,'重做',1);await waitPage(ctx);await check();
  await hit('compare removal tools',tab('保护'));
  for(const name of ['标记待遮盖区域','预览遮盖外观','导出脱敏副本'])assert.ok(await evaluate('!!'+ui(ribbon(name))));
  await shot('pdf-L076-protection');await saveCopy(ctx,A,'pdf-L076-cosmetic');await waitPage(ctx);await check();
  await closeCurrent(ctx,A);await ctx.openOffice(C,page(1));
  await hit('fit C','.document-reading-controls '+action('适应整页'));
  await hit('edit C',action('编辑')+'.document-mode');await hit('C content',tab('编辑'));
  const originalText=await joinedPageText(ctx),base=await stateOfPhotos(ctx);
  await hit('add bitmap to C',ribbon('更多图片插入方式'));await hit('place bitmap',menuItem('在页上放置图片'));
  await hit('pick bitmap','.path-picker[open] .path-picker-row[data-path='+JSON.stringify(join(ctx.project,greenPic))+']');
  await hit('choose image','.path-picker[open] '+action('确认')+':enabled');
  await until(()=>evaluate('!!document.querySelector(\'[data-pdf-drawing="image-point"]\')'),'place bitmap on C');
  await waitPage(ctx);
  const place=await until(()=>evaluate(`(()=>{
    const paper=${ui(stage(1))},r=paper?.getBoundingClientRect();
    if(!r?.width)return;
    const x=r.left+r.width*350/612,y=r.top+r.height*(1-326/792);
    if(paper.contains(document.elementFromPoint(x,y)))return {x,y};
  })()`),'point on C for bitmap');
  await gesture(ctx,place);await readyStep(ctx,1).catch(async err=>{await shot('pdf-L076-C-issue');throw new Error(err.message+await evaluate('[document.querySelector("#notice").innerText,document.querySelector(".pdf-document").dataset.pdfDrawing]'))});
  const images=await stateOfPhotos(ctx);
  assert.equal(images.length,base.length+1);
  await hit('review C',tab('批注'));
  await menu();await shot('pdf-L076-C');await key(ctx,'Escape',27);
  for(const target of ['native','bitmap']){
    await menu();await hit('erase ink only',menuItem('局部擦除墨迹'));
    await until(()=>evaluate('!!document.querySelector(\'[data-pdf-drawing="ink-erase-path"]\')'),'ink eraser in C');
    if(target==='native'){
      const from=await evaluate(`(()=>{
        const r=[...document.querySelectorAll('.pdf-text span')].find(s=>s.textContent.includes('Record the gate identifier')).getBoundingClientRect();
        return {x:r.left+r.width/2,y:r.top+r.height/2};
      })()`);
      await gesture(ctx,from,{x:from.x+10,y:from.y},true);
    }else await paperDrag(ctx,393,290,426,284,612,792);
    await until(()=>evaluate('document.querySelector("#notice").textContent.includes("未碰到可擦除的墨迹")&&!document.querySelector(".pdf-ink-eraser-cursor")'),'C eraser feedback '+target);
    await shot('pdf-L076-C-'+target);
    assert.equal(await cursor(ctx),1);assert.equal(await joinedPageText(ctx),originalText);assert.deepEqual(await stateOfPhotos(ctx),images);
  }
  await historyStep(ctx,'撤销',0);assert.deepEqual(await stateOfPhotos(ctx),base);
  await historyStep(ctx,'重做',1);assert.deepEqual(await stateOfPhotos(ctx),images);
  await saveCopy(ctx,C,'pdf-L076-C');assert.deepEqual(await stateOfPhotos(ctx),images);assert.equal(await joinedPageText(ctx),originalText);
}
export async function checkPdfLocalExchangeDesktop(ctx){
  const {hit,call,ui,evaluate,until,shot,savedChecklistSamples,project}=ctx;
  const {renameSync}=await import('node:fs');
  const target='pdf-L092-target.pdf',original=readFileSync(join(project,C));
  copyFileSync(join(project,C),join(project,target));
  await openReview(ctx);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:savedChecklistSamples});
  await hit('choose second-page note',cardFor(two));
  await hit('write local reply',list+'.pdf-card-reply');
  const reply='Test local exchange';
  await until(()=>evaluate('document.activeElement==='+ui('dialog.pdf-review-reply[open] textarea')),'reply editor');
  await call('Input.insertText',{text:reply});await hit('post', 'dialog.pdf-review-reply[open] '+action('提交回复'));
  await until(async()=>await cursor(ctx)===1 && (await annotations(ctx)).length===5,'one new reply');
  await waitPage(ctx,2);
  await hit('select only the parent on p2',cardFor(two));
  await until(()=>evaluate('!!'+ui(cardFor(two)+'[aria-current=true]')+' && !!'+ui(stage(2)+' .pdf-selected-annotation')),'parent and active target on page 2');
  const dialog='.pdf-annotation-export[open] ';
  const download=async(name,file,count,replies)=>{
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
    await pointClick(ctx,await expose(ctx,'导出批注'));await hit(name,menuItem(name));
    const contents=await until(()=>evaluate(ui(dialog.trim())+'?.innerText'),'preview '+name);
    console.log('PDF-L092',contents);
    assert.ok(contents.includes('含 '+replies+' 条回复')&&contents.includes('Ada'));
    assert.equal(await evaluate('document.querySelectorAll(".pdf-annotation-export tbody tr").length'),count);
    await shot('pdf-L092-'+file);
    await hit('get XFDF',dialog+action('下载批注 XFDF'));
    const dest=join(savedChecklistSamples,C.replace('.pdf','-annotations.xfdf'));
    await until(()=>existsSync(dest)&&readFileSync(dest,'utf8').includes('</xfdf>'),'real XFDF');
    const path=join(savedChecklistSamples,file+'.xfdf');
    renameSync(dest,path);const xfdf=readFileSync(path,'utf8');
    assert.equal(xfdf.includes(reply),replies===1);
    assert.equal(xfdf.includes('Check gate clearance'),count===5);
    assert.equal(xfdf.includes('Check scale label'),count>1);
    assert.ok(xfdf.includes(two));
    if(replies)assert.match(xfdf,/inreplyto="mokrew-16-0"/u);
    return path;
  };
  await download('导出所选批注','one',1,0);
  await download('导出所选页面的批注','page',3,1);
  const data=await download('导出全部批注','all',5,1);
  const imported='pdf-L092-all.xfdf';copyFileSync(data,join(project,imported));
  await historyStep(ctx,'撤销',0);await historyStep(ctx,'重做',1);await saveCopy(ctx,C,'pdf-L092-source');
  assert.equal((await annotations(ctx)).length,5);await closeCurrent(ctx,C);await refreshFiles(ctx);
  await ctx.openOffice(target,page(1));await hit('edit target',action('编辑')+'.document-mode');await hit('review',tab('批注'));
  const preview='.pdf-annotation-import[open] ';
  const check=async()=>{
    const items=await annotations(ctx);assert.equal(items.length,5);
    assert.equal(items.find(a=>a.contents===reply).inReplyToRef,items.find(a=>a.contents===two).ref);
    assert.equal(items.find(a=>a.contents===two).title,'Ada');
  };
  for(const step of [1,2]){
    await hit('import into local copy',ribbon('导入批注'));
    await hit('pick all XFDF','.path-picker[open] .path-picker-row[data-path='+JSON.stringify(join(project,imported))+']');
    await hit('confirm file','.path-picker[open] '+action('确认')+':enabled');
    const result=await until(()=>evaluate(ui(preview+'tbody tr')+' && '+ui(preview.trim())+'.innerText'),'match existing by page and name');
    console.log('PDF-L092 import',result);assert.ok(result.includes('含 1 条回复'));
    assert.equal(await evaluate('document.querySelectorAll(".pdf-annotation-import [data-result=update]").length'),step===1?4:5);
    await shot('pdf-L092-import-'+step);
    await hit('apply scope',preview+action('导入选定页的批注')+':enabled');
    await until(()=>evaluate('!'+ui(preview.trim())),'finish import');
    await check();
  }
  const end=await cursor(ctx);
  for(let n=end-1;n>=0;n--)await historyStep(ctx,'撤销',n);
  assert.equal((await annotations(ctx)).length,4);
  for(let n=1;n<=end;n++)await historyStep(ctx,'重做',n);
  await check();assert.deepEqual(readFileSync(join(project,target)),original);
  await saveCopy(ctx,target,'pdf-L092-target');await check();await shot('pdf-L092-reopened');
}
export async function checkPdfLocalMixedArrangeDesktop(ctx){
  const {hit,ui,evaluate,shot,valueOf,until,project,call}=ctx;
  await editReady(ctx,F,1);
  const others=await stateOfPhotos(ctx,2),baseline=await stateOfPhotos(ctx);
  const shapes=async()=>(await preview(ctx)).pages[0].pathHits.filter(p=>p.source.vectorLayer);
  const snapshot=async()=>({paths:(await shapes()).map(r=>[r.points[1],r.points[2],r.source.groupId||0]),images:await stateOfPhotos(ctx)});
  const pick=async(x,y,toggle=false)=>{
    await waitPage(ctx);
    const b=await evaluate(ui(stage(1)+' .pdf-surface')+'.getBoundingClientRect().toJSON()');
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,x:b.left+b.width*x/520,y:b.top+b.height*(1-y/370),
      modifiers:toggle?4:0,clickCount:1,button:'left',buttons:type==='mousePressed'?1:0});
  };
  for(const [i,x,y] of [[1,40,40],[2,155,105]]){
    await hit('insert native rectangle',ribbon('插入矢量形状'));
    await valueOf(prop('形状','select'),'rectangle');await valueOf(prop('绘制方式','select'),'fill');
    for(const [label,v] of [['左侧 X（pt）',x],['底部 Y（pt）',y],['宽度（pt）',46],['高度（pt）',30]])await valueOf(prop(label),String(v));
    await submitProperty(ctx);await readyStep(ctx,i);
  }
  await hit('image choices',ribbon('更多图片插入方式'));await hit('place local picture',menuItem('在页上放置图片'));
  await hit('pick png','.path-picker[open] .path-picker-row[data-path='+JSON.stringify(join(project,greenPic))+']');
  await hit('confirm picture','.path-picker[open] '+action('确认')+':enabled');
  await until(()=>evaluate('!!document.querySelector(\'[data-pdf-drawing="image-point"]\')'),'place png');
  await pick(390,90);await readyStep(ctx,3);
  const initial=await snapshot(),last=initial.images.at(-1).editablePlacement;
  console.log('PDF-L075',initial.paths,last);
  assert.equal(initial.images.length,baseline.length+1);
  const group=async mixed=>{
    await pick(55,53);await pick(167,116,true);
    if(mixed)await pick(last.x+last.width/2,last.y+last.height/2,true);
    await until(()=>evaluate(ui('.pdf-selection-status')+'?.textContent==="已选 '+(mixed?3:2)+' 个对象"'),'select '+(mixed?'mixed':'shapes'));
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
    await pointClick(ctx,(await expose(ctx,'排列对象'))+':enabled');
    for(const op of ['组合图形','置于顶层'])assert.ok(await evaluate('!!'+ui(menuItem(op)+(mixed?':disabled':':enabled'))));
    assert.ok(await evaluate('!!'+ui(menuItem('左对齐')+':enabled')));
    if(mixed)assert.ok(await evaluate('!!'+ui(menuItem('组合、排序仅适用于同页独立矢量形状'))));
    await shot('pdf-L075-'+(mixed?'mixed':'shapes'));
  };
  await group(false);await hit('order shapes',menuItem('置于顶层'));await readyStep(ctx,4);
  await historyStep(ctx,'撤销',3);await waitPage(ctx);await historyStep(ctx,'重做',4);await waitPage(ctx);
  await group(false);await hit('group native shapes',menuItem('组合图形'));await readyStep(ctx,5);
  const grouped=await snapshot();assert.ok(grouped.paths.every(p=>p[2]!==0&&p[2]===grouped.paths[0][2]));
  await historyStep(ctx,'撤销',4);await historyStep(ctx,'重做',5);await waitPage(ctx);assert.deepEqual(await snapshot(),grouped);
  await historyStep(ctx,'撤销',4);await waitPage(ctx);
  const mixed=await snapshot();await group(true);
  await hit('align mixed',menuItem('左对齐'));await readyStep(ctx,5);const result=await snapshot();
  assert.ok(result.paths.every(p=>Math.abs(p[0]-40)<.05));
  assert.ok(Math.abs(result.images.at(-1).editablePlacement.x-40)<.05);
  assert.deepEqual(result.images.slice(0,-1),baseline);assert.deepEqual(await stateOfPhotos(ctx,2),others);
  await historyStep(ctx,'撤销',4);assert.deepEqual(await snapshot(),mixed);
  await historyStep(ctx,'重做',5);assert.deepEqual(await snapshot(),result);
  await saveCopy(ctx,F,'pdf-L075');assert.deepEqual(await snapshot(),result);
  assert.deepEqual(await stateOfPhotos(ctx,2),others);await shot('pdf-L075-reopen');
}

const protectedBatchFile='pdf-34-calibration-packet-protection.pdf';
export const pdfOfficeBatchFixtures=[E,A,protectedBatchFile];
export async function checkPdfOfficeBatchDesktop(ctx) {
  const {mkdirSync,chmodSync,writeFileSync,readdirSync}=await import('node:fs');
  const {unzipSync}=await import('fflate');
  const {hit,project,ui,until,evaluate,shot,savedChecklistSamples}=ctx;
  const locked=join(project,'unwritable'),output=join(project,'converted'),second=join(project,'other');
  for(const dir of [locked,output,second])mkdirSync(dir);
  copyFileSync(join(project,E),join(second,E));
  const source=new Map(pdfOfficeBatchFixtures.map(name=>[name,readFileSync(join(project,name))]));
  const id=await editReady(ctx,E,1);
  const status=()=>ctx.host.runtime.dispatch('document.status',{id});
  const before=await status();
  await hit('conversion tab',tab('转换'));
  await pointClick(ctx,await expose(ctx,'批量转换'));
  const root='.pdf-office-batch[open] ',picker='.path-picker[open] ';
  const at=(n,field)=>root+'li:nth-child('+n+') '+field;
  const fields=n=>at(n,'.pdf-office-batch-pages');
  const button=name=>root+action(name);
  const enter=async(selector,value)=>evaluate(`(()=>{const c=${ui(selector)};c.value=${JSON.stringify(value)};c.dispatchEvent(new Event('input',{bubbles:true}));c.dispatchEvent(new Event('change',{bubbles:true}))})()`);
  const read=selector=>evaluate(ui(selector)+'?.innerText');
  const ready=()=>until(()=>evaluate(ui(button('检查输出'))+'?.disabled===false'),'queue accepts review');
  const rowFor=path=>picker+'.path-picker-row[data-path='+JSON.stringify(path)+']';
  const add=async(name,dir)=>{
    await hit('open PDF picker',button('添加 PDF'));
    if(dir)await doubleClick(ctx,await until(()=>evaluate(`(()=>{const el=${ui(rowFor(dir))};if(!el)return;el.scrollIntoView();const r=el.getBoundingClientRect();return {x:r.left+18,y:r.top+r.height/2}})()`),'additional directory'));
    await hit('pick PDF '+name,rowFor(join(dir??project,name)));
    await hit('add file',picker+'.path-picker-accept:enabled');
    await until(()=>evaluate('!'+ui(picker.trim())),'picker dismissed');await ready();
  };
  const review=async()=>{
    await hit('review file names',button('检查输出'));await ready();
    console.log('PDF export review',await read(root+'.pdf-office-batch-files'));
  };
  const submit=async()=>{
    await hit('convert ready items',button('开始转换')+':enabled');await ready();
    console.log('PDF export results',await read(root+'.pdf-office-batch-files'));
  };
  await ready();
  const range=at(1,'input[aria-label="页码范围"]');
  await enter(range,'1,3,7');await enter(root+'input[aria-label="输出目录"]',output);
  await review();assert.equal(await evaluate(ui(button('开始转换'))+'.disabled'),true);
  await enter(range,'1,3,6');
  for(const fmt of ['docx','xlsx','pptx']) {
    await enter(root+'.pdf-compose-controls select',fmt);
    assert.equal(await read(fields(1)),'1 · i，3 · DIVIDER，6 · CAL-10');
  }
  await add(protectedBatchFile);await add(A);
  assert.match(await read(at(2,'.pdf-office-batch-state')),/口令|密码/u);
  await shot('pdf-batch-protected');
  const folder=root+'input[aria-label="输出目录"]';
  await enter(folder,locked);chmodSync(locked,0o500);
  try {
    await review();
    if(!await evaluate(ui(button('开始转换'))+'.disabled'))await submit();
    assert.deepEqual(readdirSync(locked),[]);
    assert.match(await read(at(1,'.pdf-office-batch-state')),/EACCES|权限|写入|拒绝/u);
  } finally { chmodSync(locked,0o700) }
  await shot('pdf-batch-denied');
  await hit('change output directory',button('选择目录'));
  await hit('pick output folder',rowFor(output));
  await hit('use folder',picker+'.path-picker-accept:enabled');
  await until(()=>evaluate(ui(folder)+'.value==='+JSON.stringify(output)),'new output folder');
  assert.equal(await evaluate(ui(range)+'.value'),'1,3,6');
  await review();await submit();
  const target=name=>join(output,name.replace(/\.pdf$/u,'.pptx'));
  function checkFile(path,slides) {
    const parts=unzipSync(readFileSync(path));
    assert.ok(parts['ppt/presentation.xml']);
    assert.equal(Object.keys(parts).filter(key=>/^ppt\/slides\/slide\d+\.xml$/u.test(key)).length,slides);
    copyFileSync(path,join(savedChecklistSamples,path.split('/').at(-1)));
  }
  checkFile(target(E),3);checkFile(target(A),1);
  const first=readFileSync(target(E));
  await add(E,second);
  const policy=at(4,'select');
  await enter(at(4,'input[aria-label="页码范围"]'),'6');
  await review();assert.match(await read(at(4,'.pdf-office-batch-state')),/改名.*\(2\)\.pptx/u);
  await enter(policy,'skip');await review();
  assert.match(await read(at(4,'.pdf-office-batch-state')),/跳过/u);
  await enter(policy,'replace');await review();
  assert.match(await read(at(4,'.pdf-office-batch-state')),/覆盖/u);
  const alternate=readFileSync(target(A));
  writeFileSync(target(E),alternate);
  await submit();assert.deepEqual(readFileSync(target(E)),alternate);
  assert.match(await read(at(4,'.pdf-office-batch-state')),/变更/u);
  writeFileSync(target(E),first);
  await enter(policy,'rename');await review();await submit();
  checkFile(target(E).replace('.pptx',' (2).pptx'),1);
  assert.deepEqual(readFileSync(target(E)),first);
  assert.equal(readdirSync(output).length,3);
  await shot('pdf-batch-independent-files');
  const successful=readdirSync(output).map(file=>[file,readFileSync(join(output,file))]);
  await hit('retry only locked PDF',at(2,action('重试此文件')));
  const unlock='.pdf-unlock-dialog[open] ';
  const attempt=async value=>{
    const selector=unlock+'input[type=password]';
    await until(()=>evaluate('!!'+ui(selector)),'unlock a single batch item');
    await enter(selector,value);await hit('open protected fixture',unlock+action('解锁')+':enabled');
  };
  await attempt('incorrect-credential');
  await until(()=>evaluate(ui(unlock+'[role=status]')+'?.textContent.includes("密码不正确")'),'reject wrong fixture password');
  await attempt('synthetic-owner-34');
  await until(()=>evaluate('!'+ui(unlock.trim())),'unlocked batch input');await ready();
  await enter(at(2,'input[aria-label="页码范围"]'),'1');
  await review();await submit();
  checkFile(target(protectedBatchFile),1);
  for(const [name,bytes] of successful)assert.deepEqual(readFileSync(join(output,name)),bytes);
  assert.equal(readdirSync(output).length,4);
  await shot('pdf-batch-retry');
  console.log('PDF-U09-020',JSON.stringify({unchanged:successful.length,added:protectedBatchFile}));
  for(const [file,bytes] of source)assert.deepEqual(readFileSync(join(project,file)),bytes);
  assert.deepEqual(await status(),before);
  await hit('close batch',button('关闭'));
  console.log('PDF-U09-016/017/018/019',readdirSync(output));
}

export const pdfRegionTextFixtures=[mixedScan,scanOnly];
export const checkPdfRegionTextDesktop=ctx=>regionReading(ctx,true);
export const checkPdfRestrictedRegionDesktop=ctx=>regionReading(ctx,false);
async function regionReading(ctx,checkClipboard) {
  const {evaluate,hit,ui,shot,project,until,host}=ctx;
  const pop='.pdf-region-text[open] ';
  const select=async (file,rect,dimensions)=>{
    const id=await ctx.activeDocument();
    const original=readFileSync(join(project,file));
    const state=()=>host.runtime.dispatch('document.status',{id});
    const before=await state(),tree=await read(ctx);
    await hit('open local tools',tab('工具'));
    await pointClick(ctx,await expose(ctx,'区域取字'));
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="ocr-area"'),'arm the region picker');
    const focus=()=>evaluate('({tag:document.activeElement.tagName,label:document.activeElement.getAttribute("aria-label"),cls:document.activeElement.className})');
    const trigger=await focus();
    await paperDrag(ctx,...rect,...dimensions);
    const ready=await until(()=>evaluate(ui(pop+'textarea:enabled')+'?.value || '+ui(pop+'[role=status]')+'?.innerText?.replace("正在读取选区…","")'),
      'read native characters and recognize only the selected scan',45000);
    console.log('PDF-U10-003',file,rect,ready,await evaluate(ui(pop+'[role=status]')+'?.textContent'));
    assert.ok(await evaluate(ui(pop+'textarea:enabled')+'?.value'));
    return {text:ready,async close(){
      await key(ctx,'Escape',27);
      await until(()=>evaluate('!'+ui(pop.trim())+' && !'+ui('.pdf-ocr-region')),'remove selection preview');
      if(!checkClipboard){
        const after=await focus();
        console.log('Region focus',trigger,after);
        assert.equal(after.tag,'BUTTON');
        assert.equal(after.label,trigger.label);
      }
      assert.deepEqual(await state(),before);
      assert.deepEqual(await read(ctx),tree);
      assert.deepEqual(readFileSync(join(project,file)),original);
    }};
  };
  await editReady(ctx,mixedScan,1);
  const mixed=await select(mixedScan,[16,257,423,190],[430,280]);
  assert.equal(mixed.text,'NATIVE ALPHA SCANNED BRAVO');
  await shot('pdf-extract-mixed');
  if(checkClipboard){
    const corrected='NATIVE ALPHA CORRECTED BRAVO';
    const pasteboard=spawn(process.env.MOKREW_PDF_MACOS_IME_HELPER,['--test-clipboard',corrected],{stdio:['pipe','pipe','inherit']});
    const done=once(pasteboard,'close'),lines=createInterface({input:pasteboard.stdout})[Symbol.asyncIterator]();
    try {
      assert.equal((await lines.next()).value,'ready clipboard');
      await evaluate(ui(pop+'textarea')+'.value='+JSON.stringify(corrected)+';'+ui(pop+'textarea')+'.dispatchEvent(new Event("input",{bubbles:true}))');
      await hit('copy corrected region',pop+action('复制文字'));
      await until(()=>evaluate(ui(pop+'[role=status]')+'?.innerText.includes("已复制")'),'copy on actual desktop');
      pasteboard.stdin.write(corrected+'\n');
      assert.equal((await lines.next()).value,'matched clipboard');
      await shot('pdf-extract-corrected');
    } finally {
      pasteboard.stdin.end('stop\n');
      assert.equal((await done)[0],0);
    }
  }
  await mixed.close();
  await closeCurrent(ctx,mixedScan);await ctx.openOffice(scanOnly,page(1));
  await hit('fit the whole scanned paper',action('适应整页'));
  if(await evaluate('!!'+ui(action('编辑')+'.document-mode')))await hit('edit',action('编辑')+'.document-mode');
  await waitPage(ctx);
  const id=await ctx.activeDocument();
  const {runs}=(await host.runtime.dispatch('document.preview',{id,view:'ocr',page:1,languages:[]})).content;
  assert.ok(runs.length>=2);
  const line=runs.find(({text,rect:[l,b,r,t]})=>text.length>=5 && l>4 && b>4 && t<788 && r<608);
  const [l,b,r,t]=line.rect;
  const scan=await select(scanOnly,[l-3,t+3,r+3,b-3],[612,792]);
  assert.equal(scan.text.trim(),line.text.trim());
  await shot('pdf-extract-scan-line');
  await scan.close();
}

export const pdfBatchOcrFixtures=[scanOnly,skewedScan,protectedBatchFile,mixedScan];
export async function checkPdfBatchOcrDesktop(ctx) {
  const {mkdirSync,readdirSync}=await import('node:fs');
  const {project,hit,ui,until,evaluate,shot,savedChecklistSamples}=ctx;
  const originals=new Map(pdfBatchOcrFixtures.map(file=>[file,readFileSync(join(project,file))]));
  const dir=join(project,'ocr-batch');
  mkdirSync(dir);
  const locations=[join(dir,'first'),join(dir,'scans'),join(dir,'mixed')];
  for(const name of locations)mkdirSync(name);
  await ctx.resize(1532,967);await owner(ctx);await ctx.openOffice(scanOnly,page(1));
  await hit('edit scan',action('编辑')+'.document-mode');
  const id=await ctx.activeDocument();
  const live=()=>ctx.host.runtime.dispatch('document.status',{id});
  const initial=await live();
  await hit('tools tab',tab('工具'));
  await pointClick(ctx,await expose(ctx,'批量识别文字'));
  const root='.pdf-office-batch[open] ',picker='.path-picker[open] ';
  const row=(index,selector)=>root+'li:nth-child('+index+') '+selector;
  const command=name=>root+action(name);
  const ready=()=>until(()=>evaluate(ui(command('检查输出'))+'?.disabled===false'),'OCR queue ready',120000);
  const enter=async(selector,value)=>evaluate(`(()=>{const c=${ui(selector)};c.value=${JSON.stringify(value)};c.dispatchEvent(new Event('input',{bubbles:true}));c.dispatchEvent(new Event('change',{bubbles:true}));return c.value})()`);
  await ready();
  for(const name of pdfBatchOcrFixtures.slice(1)) {
    await hit('add PDF',command('添加 PDF'));
    await hit('choose '+name,picker+'.path-picker-row[data-path='+JSON.stringify(join(project,name))+']');
    await hit('append to batch',picker+'.path-picker-accept:enabled');
    await until(()=>evaluate('!'+ui(picker.trim())),'return to queue');
    await ready();
  }
  const rows=[[1,scanOnly,'1,2','en-US'],[2,skewedScan,'1,3',''],[4,mixedScan,'1','en-US']];
  for(const [index,[i,file,pages,language]] of rows.entries()) {
    assert.equal(await enter(row(i,'input[aria-label="页码范围"]'),pages),pages);
    assert.equal(await enter(row(i,'select[aria-label="识别语言"]'),language),language);
    await enter(row(i,'input[aria-label="单独输出目录"]'),locations[index]);
  }
  assert.match(await evaluate(ui(row(3,'.pdf-office-batch-state'))+'.textContent'),/密码|口令/u);
  await hit('check OCR files',command('检查输出'));await ready();
  await shot('pdf-ocr-queue');
  await hit('write searchable copies',command('生成可搜索副本')+':enabled');
  const review='.pdf-ocr-review[open] ';
  const confirm=review+action('确认并继续');
  let reviewed=0;
  for(;;){
    await until(()=>evaluate('!!'+ui(review.trim())+'||'+ui(command('检查输出'))+'?.disabled===false'),'OCR review or finished queue',120000);
    if(!await evaluate('!!'+ui(review.trim())))break;
    assert.equal(await evaluate(ui(confirm)+'.disabled'),true);
    const count=await evaluate('document.querySelectorAll(".pdf-ocr-review[open] input[type=checkbox]").length');
    assert.ok(count>0);
    await until(()=>evaluate('Array.from(document.querySelectorAll(".pdf-ocr-review[open] img")).filter(img=>img.naturalWidth>10 && img.naturalHeight>4).length==='+count),'input proof');
    await shot('pdf-ocr-review-'+reviewed);
    for(let n=1;n<=count;n++)await hit('confirm digits',review+'.pdf-ocr-review-lines > div:nth-child('+n+') input[type=checkbox]');
    reviewed+=count;
    await hit('accept reviewed digits',confirm+':enabled');
    await until(()=>evaluate('!'+ui(review.trim())),'review closed');
  }
  await ready();
  console.log('PDF-U10-002 checked rows',reviewed);
  assert.ok(reviewed>0);
  console.log('PDF-U10-002 ocr-layer-copy',await evaluate('Array.from(document.querySelectorAll(".pdf-office-batch-state"),item=>item.innerText)'));
  await shot('pdf-ocr-copies');
  for(const [index,[i,file,pages]] of rows.entries()) {
    const name=file.replace('.pdf','-OCR.pdf');
    assert.deepEqual(readdirSync(locations[index]),[name]);
    const path=join(locations[index],name);
    const {id}=await tool(ctx,'document_open',{path});
    const report=[];
    const query=async pdf=>(await tool(ctx,'document_read',{id,pdf})).content;
    const overview=await query({scope:'overview'});
    assert.equal(overview.pageCount,file===mixedScan?1:3);
    for(let page=1;page<=overview.pageCount;page++){
      const items=(await query({scope:'text',page,order:'drawing'})).items;
      if(file===mixedScan)console.log('Mixed page',JSON.stringify(items.map(({source,text,x,y,width,height})=>[source,text,x,y,width,height])));
      const count=items.filter(item=>item.source==='ocr').length;
      report.push(count);
      assert.equal(count>0,pages.split(',').includes(String(page)));
      if(file===mixedScan){
        // The scanned second line repeats the first line's native phrase.
        assert.deepEqual(items.filter(item=>item.source==='native').map(item=>item.text),['NATIVE ALPHA','NATIVE END']);
        const scanned=items.filter(item=>item.source==='ocr');
        assert.equal(scanned.length,2);
        assert.ok(scanned.some(item=>item.text==='SCANNED BRAVO' && item.x>190 && item.y>190));
        assert.ok(scanned.some(item=>item.text==='NATIVE ALPHA' && item.x<50 && item.y>115 && item.y<145));
      }
    }
    console.log('PDF-U10-002 reopened',file,report);
    copyFileSync(path,join(savedChecklistSamples,name));
  }
  assert.deepEqual(await live(),initial);
  for(const [file,bytes] of originals)assert.deepEqual(readFileSync(join(project,file)),bytes);
  await hit('close batch',command('关闭'));
}

const editableScan='pdf-24-editable-scan-register.pdf';
export const pdfOcrCommitFixtures=[scanOnly];
export const pdfEditableLineFixtures=[editableScan];
export const checkPdfOcrCommitDesktop=ctx=>checkOcrConfirmation(ctx,false);
export const checkPdfEditableLineDesktop=ctx=>checkOcrConfirmation(ctx,true);

async function checkOcrConfirmation(ctx,editable){
  const {ui,evaluate,until,shot,resize,hit,openOffice,project,valueOf}=ctx;
  const file=editable?editableScan:scanOnly;
  const code=editable?'PDF-U10-005':'PDF-U10-001';
  const original=readFileSync(join(project,file));
  await resize(1630,1040);await owner(ctx);await openOffice(file,page(1));
  const fit=async()=>{
    await hit('fit scan','.document-reading-controls '+action('适应整页'));
    await waitPage(ctx);
  };
  await fit();
  await hit('edit scan',action('编辑')+'.document-mode');
  await hit('tools',tab('工具'));await hit('local OCR',ribbon('扫描识别'));
  const panel='.pdf-ocr-panel ';
  const button=name=>panel+action(name)+':enabled';
  const language=panel+'select[aria-label="识别语言"]';
  await until(()=>evaluate('!!'+ui(language+' option[value="en-US"]')),'English recognition');
  await valueOf(language,'en-US');
  await waitPage(ctx);
  const pixels=async()=>evaluate(`(()=>{
    const c=${ui(page(1))},ctx=c.getContext('2d');
    const color=ctx.getImageData(0,0,c.width,c.height).data;
    let inside=0,outside=0,ink=0;
    for(let y=0;y<c.height;y++)for(let x=0;x<c.width;x++){
      const p=4*(x+y*c.width),sample=color[p]+color[p+1]*257+color[p+2]*65537;
      const a=x/c.width*612,b=792-y/c.height*792;
      if(a>=30&&a<=274&&b>556&&b<600){inside=Math.imul(inside,31)+sample|0;if(color[p]<128)ink++}
      else outside=Math.imul(outside,31)+sample|0;
    }
    return {w:c.width,h:c.height,inside,outside,ink};
  })()`);
  const actualSize=async()=>{
    await pointClick(ctx,'.pdf-zoom-status');
    await until(()=>evaluate(ui('.pdf-zoom-status')+'.textContent==="100%"'),'100% zoom');
    await evaluate('new Promise(r=>setTimeout(()=>r(true),375))');
    await waitPage(ctx);
  };
  if(editable)await actualSize();
  const before=await pixels();
  if(editable) {
    await pointClick(ctx,button('框选识别范围'));
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="ocr-area"'),'start framing');
    await paperDrag(ctx,32,598,272,558,612,792);
    await until(()=>evaluate('!!'+ui('.pdf-ocr-region')),'bounded scan selection');
    await shot(code+'-selected');
  }
  await evaluate(`(()=>{
    window.ocrSteps=[];
    const panel=${ui(panel.trim())};
    const collect=()=>{const status=panel.querySelector('[data-ocr-page="1"]')?.dataset.ocrStatus;if(status)window.ocrSteps.push(status)};
    new MutationObserver(collect).observe(panel,{childList:true,subtree:true});
  })()`);
  await hit('start recognition',button(editable?'识别选区':'识别当前页'));
  const line=panel+'[data-ocr-page="1"][data-ocr-status="done"] textarea';
  await until(()=>evaluate('!!'+ui(line)),'first recognized line',60000);
  const lines=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(line)+'),entry=>entry.value)');
  const states=await evaluate('Array.from(new Set(window.ocrSteps))');
  console.log(code,'recognized',lines,states,before);
  assert.ok(states.includes('reading') && states.includes('done'));
  assert.match(await evaluate(ui(panel.trim())+'.innerText'),/已处理 1 \/ 1/u);
  if(editable) {
    assert.equal(lines.length,1);
    assert.match(lines[0],/EDITABLE beam ABC-24/i);
  } else assert.equal(lines[0],'North Bay scanned field log');
  const text=editable?lines[0].replace('ABC-24','ABC-27'):lines[0];
  if(editable) {
    assert.notEqual(text,lines[0]);
    await evaluate(ui(line)+'.value='+JSON.stringify(text)+';'+ui(line)+'.dispatchEvent(new Event("input",{bubbles:true}))');
  }
  const dialog='.pdf-ocr-compare[open] ';
  await hit('compare output',button('预览两种写入效果'));
  const rendered=()=>until(()=>evaluate('!'+ui(dialog+'img')+'?.hidden && '+ui(dialog+'img')+'?.naturalWidth>100'),'real preview');
  await rendered();
  if(editable){await hit('visible edit',dialog+action('可见正文'));await rendered()}
  await shot(code+'-preview');
  await hit('return to corrections',dialog+action('返回更正'));
  await until(()=>evaluate('!'+ui(dialog.trim())),'close preview');
  assert.equal(await cursor(ctx),0);
  const has=async()=> (await read(ctx)).filter(item=>item.text===text && item.source==='ocr').length;
  assert.equal(await has(),0);
  await hit('publish approved OCR',button(editable?'写为可编辑文字':'写入可搜索文字层'));
  await readyStep(ctx,1);assert.equal(await has(),1);
  await historyStep(ctx,'撤销',0);assert.equal(await has(),0);
  await historyStep(ctx,'重做',1);assert.equal(await has(),1);
  assert.deepEqual(readFileSync(join(project,file)),original);
  await saveCopy(ctx,file,code);
  await fit();assert.equal(await has(),1);
  const saved=readFileSync(join(project,file));
  assert.ok(!original.equals(saved));
  if(editable){
    const block=stage(1)+' [data-pdf-ocr-block]';
    await until(()=>evaluate(ui(block)+'?.textContent==='+JSON.stringify(text)),'recognized block after reopening');
    assert.equal((await read(ctx)).some(item=>item.text===lines[0]),false);
    await actualSize();await shot(code+'-reopened');
    const after=await pixels();
    console.log(code,'reopened',after);
    assert.equal(after.w,before.w);assert.equal(after.h,before.h);
    assert.equal(after.outside,before.outside);
    assert.notEqual(after.inside,before.inside);assert.ok(after.ink>100);
  } else {
    await search(ctx,text,1);
    await until(()=>evaluate('getSelection().toString()==='+JSON.stringify(text)),'selectable search hit');
    const copied=await evaluate(`(()=>{const data=new DataTransfer();document.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));return data.getData('text/plain')})()`);
    assert.equal(copied,text);await shot(code+'-selected');
  }
  console.log(code,'verified',text,saved.length);
}

const ticket1='pdf-core-mokrew-k222-public-invoice-122543cc1bad.pdf';
const ticket2='pdf-core-mokrew-k222-public-invoice2-beed7e9e2ebb.pdf';
const lowAmount='pdf-core-mokrew-k170-vision-anchors-20261214-9bd3.pdf';
export const publicSamples=[ticket1,ticket2];
export const confidenceSamples=[lowAmount];
export const checkPublicSamples=ctx=>checkRegionSources(ctx,false);
export const checkConfidence=ctx=>checkRegionSources(ctx,true);
async function checkRegionSources(ctx,amount){
  const {activeDocument,evaluate,hit,host,openOffice,project,resize,savedChecklistSamples:out,shot,ui,until,valueOf}=ctx;
  const {writeFileSync}=await import('node:fs');
  const dialog='.pdf-region-text[open] ';
  const note=dialog+'[data-low-confidence]';
  const native=process.env.MOKREW_PDF_NATIVE_REGION_COPY==='1';
  const seen=[];
  await resize(1460,980);
  await owner(ctx);
  for(const [i,file] of (amount?confidenceSamples:publicSamples).entries()){
    const n=amount?4:1;
    const data=readFileSync(join(project,file));
    await openOffice(file,page(1));
    if(n>1)await valueOf('.document-reading-controls:not([hidden]) input[type=number]',String(n));
    await hit('fit page',action('适应整页'));
    if(await evaluate('!!'+ui('button.document-mode[aria-label="编辑"]')))await hit('edit','button.document-mode[aria-label="编辑"]');
    await waitPage(ctx,n);
    const id=await activeDocument();
    const state=()=>host.runtime.dispatch('document.status',{id});
    const before=await state();
    if(!amount){
      await search(ctx,'增值税',1);
      assert.match(await evaluate(ui(row(1))+'.innerText'),/增值税/);
      await shot('public-search-'+i);
      await hit('dismiss results',panel+action('关闭查找结果'));
    }
    await hit('local tools',tab('工具'));
    await pointClick(ctx,await expose(ctx,'区域取字'));
    await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfDrawing==="ocr-area"'),'select part of the current PDF');
    const coordinates=amount?[3,213,357,3,360,216,4]:[80,656,513,347,595.3,841.9,1];
    await paperDrag(ctx,...coordinates);
    const text=await until(()=>evaluate(ui(dialog+'textarea:enabled')+'?.value'),'recognize selected image',45000)
      .catch(async e=>{throw new Error(e.message+' '+await evaluate(ui(dialog+'[role=status]')+'?.innerText'))});
    const warning=await evaluate(ui(note)+'?.textContent');
    const summary=await evaluate(ui(dialog+'[role=status]')+'.innerText');
    const item={file,coordinates,text,summary,warning,native};
    console.log(JSON.stringify(item));
    assert.match(summary,/图像识别 [1-9]/);
    seen.push(item);
    writeFileSync(join(out,'selected-regions.json'),JSON.stringify(seen,null,2));
    await shot('pdf-region-original-'+i);
    if(amount)assert.match(warning??'',/低置信度/);
    const copy=dialog+action('复制文字');
    if(native){
      const sample=text.split('\n').map(line=>line.trim()).find(line=>line.length>=4);
      assert.ok(sample);
      const keeper=spawn(process.env.MOKREW_PDF_MACOS_IME_HELPER,['--test-clipboard',sample],{stdio:['pipe','pipe','inherit']});
      const done=once(keeper,'close'),lines=createInterface({input:keeper.stdout})[Symbol.asyncIterator]();
      try{
        assert.equal((await lines.next()).value,'ready clipboard');
        await evaluate(ui(dialog+'textarea')+'.value='+JSON.stringify(sample)+';'+ui(dialog+'textarea')+'.dispatchEvent(new Event("input",{bubbles:true}))');
        await hit('copy one public sample line to the macOS pasteboard',copy);
        await until(()=>evaluate(ui(dialog+'[role=status]')+'?.innerText.includes("已复制")'),'copy region to macOS');
        keeper.stdin.write(sample+'\n');
        assert.equal((await lines.next()).value,'matched clipboard');
        console.log('matched clipboard',sample);
      }finally{
        keeper.stdin.end('stop\n');
        assert.equal((await done)[0],0);
      }
    }else{
      await evaluate('Object.defineProperty(navigator.clipboard,"writeText",{configurable:true,value:async value=>{window.regionTextCopy=value}})');
      try{
        await hit('copy entire text to isolated text sink',copy);
        await until(()=>evaluate('window.regionTextCopy==='+JSON.stringify(text)),'match complete PDF OCR text');
      }finally{await evaluate('delete navigator.clipboard.writeText;delete window.regionTextCopy')}
    }
    assert.equal(await evaluate(ui(note)+'?.textContent'),warning);
    await shot('pdf-region-copy-'+i);
    await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(dialog.trim())),'close region');
    assert.deepEqual(await state(),before);
    assert.deepEqual(readFileSync(join(project,file)),data);
    await closeCurrent(ctx,file);
    if(!amount&&!native&&i===0){
      const other='independent-sample-copy.pdf';
      copyFileSync(join(project,file),join(project,other));
      await refreshFiles(ctx);
      await openOffice(other,page(1));
      const otherId=await activeDocument();
      assert.notEqual(otherId,id);
      const rows=await read(ctx);
      assert.match(rows.map(r=>r.text).join(''),/增值税/);
      const initial=await host.runtime.dispatch('document.status',{id:otherId});
      await shot('pdf-duplicate-public-sample');
      await closeCurrent(ctx,other);
      assert.equal(initial.dirty,false);
      for(const f of [file,other])assert.deepEqual(readFileSync(join(project,f)),data);
    }
  }
}
export const pdfRevisionFiles=[A,E];
export async function checkRevisionCopy(ctx){
  const {activeDocument,host,hit,until,evaluate,ui,shot,valueOf,project,savedChecklistSamples}=ctx;
  const other=join(project,'other'),out='pdf-revision-copy.pdf',stale=join(project,'stale.pdf');
  mkdirSync(other,{recursive:true});
  copyFileSync(join(project,E),join(other,A));
  const original=readFileSync(join(project,A)),second=readFileSync(join(other,A));
  await editReady(ctx,A,1);
  const source=await activeDocument(),status=id=>host.runtime.dispatch('document.status',{id});
  const before=await status(source);
  await changeLocalWord(ctx);
  const edited=await status(source);
  assert.ok(edited.dirty&&edited.revision!==before.revision);
  await assert.rejects(host.runtime.dispatch('document.save',{id:source,path:stale,copy:'pdf-revision',revision:before.revision}),/修订/);
  assert.equal(existsSync(stale),false);
  await hit('file menu','.office-file-menu');
  await hit('copy current revision','[role=menuitem][aria-label="新建副本"]');
  const picker='.path-picker[open] ',notice=picker+'.path-picker-notice';
  const label=await until(()=>evaluate(ui(notice)+'?.textContent'),'copy source and revision are visible');
  assert.ok(label.includes(A)&&label.includes('当前修订 '+edited.revision+'（含未保存修改）'),label);
  async function save(path,name) {
    const field=picker+'.path-picker-toolbar input';
    const listing=ui(picker+'.path-picker-list[aria-busy=false]');
    // The first directory response sets the address. Type only after it has arrived.
    await until(()=>evaluate('Boolean('+listing+'&&'+ui(field)+'?.title)'),'initial copy directory');
    await valueOf(field,path);
    await evaluate(ui(field)+'.form.requestSubmit()');
    const value=JSON.stringify(path);
    await until(()=>evaluate('Boolean('+listing+'&&'+ui(field)+'?.title==='+value+'&&'+ui(field)+'?.value==='+value+')'),'choose destination')
      .catch(async error=>{
        console.log('destination',path,await evaluate('['+ui(field)+'?.value,'+ui(field)+'?.title,'+ui(picker+'.path-picker-error')+'?.textContent]'));
        throw error;
      });
    await valueOf(picker+'.path-picker-details input',name);
    await hit('save PDF copy',picker+'.path-picker-accept:not(:disabled)');
  }
  await save(other,A);
  await until(()=>evaluate(ui(picker+'.path-picker-error:not([hidden])')+'?.textContent.includes("另存目标已存在")'),'same name conflict');
  await shot('pdf-revision-conflict');
  assert.deepEqual(readFileSync(join(other,A)),second);
  await save(project,out);
  const title=name=>'.tab button.title[aria-label='+JSON.stringify(name)+']';
  await until(()=>evaluate('Boolean('+ui('.tab[data-active=true] '+title(out).slice(5))+'&&'+ui(title(A))+'&&'+ui(page(1))+')'),'both original and copy have a tab');
  const copy=await activeDocument();
  assert.notEqual(copy,source);
  assert.equal((await status(copy)).dirty,false);
  assert.equal((await status(source)).dirty,true);
  assert.equal((await status(source)).revision,edited.revision);
  await ctx.toggleMax(false);
  await shot('pdf-revision-tabs');
  copyFileSync(join(project,out),join(savedChecklistSamples,out));
  await refreshFiles(ctx);
  await ctx.reopenSavedOffice(out,page(1));
  assert.ok((await read(ctx)).map(t=>t.text).join('').includes('Plain RED Italic'));
  assert.deepEqual(readFileSync(join(project,A)),original);
  assert.deepEqual(readFileSync(join(other,A)),second);
  console.log('PDF revision copy',label,'stale rejected, independent tabs, reopened',out);
  await shot('pdf-revision-reopen');
}
export async function checkBrushItalic(ctx){
  const {hit,until,evaluate,ui,shot}=ctx;
  await editReady(ctx,A,1);
  const line=async()=>(await textItems(ctx)).filter(r=>Math.abs(r.y-264)<.01).map(r=>({
    text:r.text,x:r.x,y:r.y,size:r.fontSize,font:r.fontName,color:r.editorAppearance.color,italic:r.editorAppearance.italic,
  }));
  const before=await line();
  const verify=async()=>{
    const rows=await line(),first=rows[0];
    console.log('Italic to Plain',rows);
    assert.equal(rows.map(r=>r.text).join(''),'Plain BOLD Italic');
    assert.equal(first.text,'Plain');
    assert.equal(first.x,before[0].x);
    assert.deepEqual(rows.slice(-2),before.slice(-2));
    for(const k of ['italic','color','font','size'])assert.deepEqual(first[k],before.at(-1)[k]);
  };
  await dragLine(ctx,1,'Italic');
  await hit('pick up Italic',ribbon('吸取文字格式')+':enabled');
  await until(()=>evaluate(ui(ribbon('吸取文字格式'))+'?.getAttribute("aria-pressed")==="true"'),'capture Italic');
  await dragLine(ctx,1,'Plain');
  await hit('apply to Plain only',ribbon('刷入所选文字')+':enabled');
  await readyStep(ctx,1);
  await verify();
  await shot('pdf-style-italic-to-plain');
  await historyStep(ctx,'撤销',0);
  assert.deepEqual(await line(),before);
  await historyStep(ctx,'重做',1);
  await verify();
  await saveCopy(ctx,A,'pdf-style-italic-to-plain');
  await verify();
}
const blueprint49='surface-49-canal-blueprint.png',clearMark='signature-30-blue-review.png';
export const layerSamples=[importSource,blueprint49,clearMark],backgroundSamples=[A,blueprint49];
async function placeLayer(ctx,{name='背景图片',file=blueprint49,first=1,last=1,settings={},step,tag}){
  const {ui,evaluate,hit,until,project,valueOf,waitForForm,shot,savedChecklistSamples}=ctx;
  const panel='.form-popover ',picker='.path-picker[open] ';
  const field=label=>panel+'[aria-label="'+label+'"]';
  const submit=async()=>{
    await evaluate(ui(panel+'form')+'.requestSubmit()');
    await waitForForm();
  };
  await hit(name,ribbon(name)+':enabled');
  for(const [key,value] of Object.entries({'起始页':first,'结束页':last,...settings}))
    await valueOf(field(key),String(value));
  if(name!=='移除背景'){
    await submit();
    await hit('choose '+file,picker+'.path-picker-row[data-path='+JSON.stringify(join(project,file))+']');
    await hit('read source image',picker+action('确认')+':enabled');
    const draft=await until(()=>evaluate(ui('.pdf-decoration-draft:not([hidden])')+'?.naturalWidth && '+ui('.pdf-decoration-draft')+'.src'),'render actual page draft '+tag);
    const label=await evaluate(ui('.pdf-decoration-status')+'.textContent');
    assert.ok(label.includes(settings['图片层次']==='front'?'正文上方':'正文下方'),label);
    writeFileSync(join(savedChecklistSamples,tag+'.png'),Buffer.from(draft.split(',')[1],'base64'));
    await shot('pdf-'+tag+'-preview');
  }
  await submit();
  await readyStep(ctx,step);
  await historyStep(ctx,'撤销',step-1);
  await historyStep(ctx,'重做',step);
  await waitPage(ctx);
}
export async function backgroundSource(ctx){
  await editReady(ctx,A,1);
  await ctx.hit('page commands',tab('页面'));
  await placeLayer(ctx,{step:1,tag:'A-image-background'});
  await ctx.hit('edit original text',tab('编辑'));
  await changeLocalWord(ctx,1);
  await saveCopy(ctx,A,'pdf-A-background-red');
  assert.ok((await joinedPageText(ctx)).includes('Plain RED Italic'));
  await ctx.shot('pdf-A-background-edited');
}
async function surfaceLayer(ctx,layer){
  const tag='49-'+layer;
  await editReady(ctx,importSource,1);
  const old=await joinedPageText(ctx);
  await ctx.hit('page commands',tab('页面'));
  await placeLayer(ctx,{step:1,tag:tag+'-full',last:2});
  await placeLayer(ctx,{step:2,tag:tag+'-scaled',last:2,settings:{'缩放（%）':70,'水平偏移（pt）':12,'垂直偏移（pt）':-8}});
  await placeLayer(ctx,{step:3,tag,name:'图片水印',file:clearMark,settings:{'图片层次':layer,'水平位置（%）':30,'不透明度（%）':90,'垂直位置（%）':31}});
  await placeLayer(ctx,{step:4,tag:tag+'-remove',name:'移除背景',first:2,last:2});
  await saveCopy(ctx,importSource,'pdf-'+tag);
  assert.equal(await joinedPageText(ctx),old);
  await ctx.shot('pdf-'+tag+'-reopen');
}
export const surfaceFront=ctx=>surfaceLayer(ctx,'front');
export const surfaceBack=ctx=>surfaceLayer(ctx,'back');
const exchange19='pdf-19-annotation-exchange.pdf',xfdf19='pdf-19-review-exchange.xfdf';
export const authorExchangeFiles=[exchange19,xfdf19];
export async function checkAuthorExchange(ctx){
  const {ui,evaluate,until,project,call,hit,valueOf,shot,savedChecklistSamples}=ctx;
  const bad='19-broken-map.xfdf',copy='19-clean-target.pdf',returned='19-author.xfdf';
  const original=readFileSync(join(project,exchange19));
  copyFileSync(join(project,exchange19),join(project,copy));
  const source=readFileSync(join(project,xfdf19),'utf8');
  writeFileSync(join(project,bad),source.replaceAll('page="1"','page="28"')
    .replace('name="nd-underline"','name="nd-highlight"').replace('inreplyto="nd-anchor"','inreplyto="lost"'));
  await editReady(ctx,exchange19,1);
  await hit('annotation commands',tab('批注'));
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:savedChecklistSamples});
  const popup='.pdf-annotation-import[open] ',apply=popup+action('导入选定页的批注');
  const readFile=async name=>{
    await hit('import review',ribbon('导入批注'));
    await hit('select '+name,'.path-picker[open] .path-picker-row[data-path='+JSON.stringify(join(project,name))+']');
    await hit('read XFDF','.path-picker[open] '+action('确认')+':enabled');
    return until(()=>evaluate(ui(popup+'tbody tr')+'&&'+ui(popup.trim())+'.innerText'),'actual XFDF preview');
  };
  const invalid=await readFile(bad);
  for(const expected of ['同页名称不唯一','目标页不存在','无法定位上级批注'])assert.ok(invalid.includes(expected),invalid);
  assert.equal(await evaluate(ui(apply)+'.disabled'),true);
  await shot('pdf-xfdf-mapping-conflicts');
  await hit('cancel invalid file',popup+action('取消'));
  assert.equal(await cursor(ctx),0);
  assert.deepEqual(readFileSync(join(project,exchange19)),original);
  const importFile=async name=>{
    const summary=await readFile(name);
    assert.ok(summary.includes('nd-anchor')&&summary.includes('nd-reply'));
    await shot('pdf-xfdf-preview-'+name);
    await hit('import valid data',apply+':enabled');
    await readyStep(ctx,1);
    await historyStep(ctx,'撤销',0);
    assert.ok(!(await annotations(ctx)).some(a=>a.name==='nd-reply'));
    await historyStep(ctx,'重做',1);
    await waitPage(ctx);
  };
  await importFile(xfdf19);
  await hit('show comments',ribbon('批注列表'));
  await until(()=>evaluate('Boolean('+ui(reviewAuthor)+')'),'show review authors');
  await valueOf(reviewAuthor,'Ada Rivera');
  await until(()=>evaluate(ui(reviewAuthor)+'?.value==="Ada Rivera"'),'filter by author');
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  await pointClick(ctx,await expose(ctx,'导出批注'));
  console.log('author menu',await evaluate(ui(menuItem('导出筛选作者的讨论'))+'?.outerHTML'));
  await hit('export all discussions of the filtered author',menuItem('导出筛选作者的讨论'));
  const dialog='.pdf-annotation-export[open] ';
  const summary=await until(()=>evaluate(ui(dialog.trim())+'?.innerText'),'scope of the filtered export').catch(async cause=>{
    await shot('pdf-author-scope-error');
    throw new Error(cause.message+' '+await evaluate(ui('#notice')+'?.innerText'),{cause});
  });
  console.log('Filtered XFDF',summary);
  for(const expected of ['Ada Rivera','Omar Lee','完整讨论','nd-anchor','nd-stamp','nd-state','nd-reply'])assert.ok(summary.includes(expected),summary);
  for(const missing of ['nd-route','nd-highlight','nd-note-box'])assert.ok(!summary.includes(missing),summary);
  await shot('pdf-xfdf-author-threads');
  await hit('save the filtered XFDF',dialog+action('下载批注 XFDF'));
  const path=join(savedChecklistSamples,exchange19.replace('.pdf','-annotations.xfdf'));
  await until(()=>existsSync(path)&&readFileSync(path,'utf8').includes('</xfdf>'),'download XFDF to disk');
  copyFileSync(path,join(project,returned));
  await saveCopy(ctx,exchange19,'pdf-19-all-author-source');
  await closeCurrent(ctx,exchange19);
  await refreshFiles(ctx);
  await ctx.openOffice(copy,page(1));
  await hit('edit new copy',action('编辑')+'.document-mode');
  await hit('show review tools',tab('批注'));
  await importFile(returned);
  await saveCopy(ctx,copy,'pdf-19-Ada-threads');
  const items=await annotations(ctx);
  const named=name=>items.find(a=>a.name===name);
  assert.ok(named('nd-stamp'));
  assert.equal(named('nd-anchor').title,'Ada Rivera');
  assert.equal(named('nd-reply').title,'Omar Lee');
  assert.equal(named('nd-reply').inReplyToRef,named('nd-anchor').ref);
  assert.equal(named('nd-state').state,'Completed');
  assert.ok(!named('nd-route')&&!named('nd-note-box'));
  await shot('pdf-xfdf-filtered-reopen');
}

export const singleSharedImage=[F];
const placement=async ctx=>(await preview(ctx)).pages[0].images.map(image=>({
  matrix:image.transform.map(v=>Number(v.toFixed(4))),opacity:image.opacity??1,
}));
async function pickLayerImage(ctx,x,y,file){
  const [width,height]=file===A?[510,380]:[520,370];
  await paperMouse(ctx,x,y,1,width,height);
  await ctx.until(()=>ctx.evaluate('Boolean('+ctx.ui('.pdf-image-transform')+'&&'+ctx.ui(tab('图片格式'))+')'),'select an independent image occurrence');
  await ctx.hit('picture format',tab('图片格式'));
}
export async function checkPictureAxis(ctx){
  const {hit,shot}=ctx;
  await editReady(ctx,A,1);
  const before=await placement(ctx);
  const labels=async()=>(await textItems(ctx)).map(({text,x,y,rotation})=>({text,x,y,rotation}));
  const old=await labels();
  const verify=async matrix=>{
    const image=(await placement(ctx))[0];
    console.log('PDF local axes',image);
    assert.deepEqual(image.matrix,matrix);
    assert.deepEqual(await labels(),old);
  };
  const rotated=[0,230,-60,0,177,67],flipped=[0,-230,-60,0,177,297];
  await pickLayerImage(ctx,224,154,A);
  await hit('rotate before flipping',ribbon('逆时针旋转图片')+':enabled');
  await readyStep(ctx,1);await verify(rotated);
  await shot('pdf-axis-rotated');
  await pickLayerImage(ctx,145,120,A);
  await hit('flip local horizontal axis',ribbon('水平翻转图片')+':enabled');
  await readyStep(ctx,2);await verify(flipped);
  await shot('pdf-axis-flipped');
  await historyStep(ctx,'撤销',1);await verify(rotated);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await placement(ctx),before);
  await historyStep(ctx,'重做',1);await verify(rotated);
  await historyStep(ctx,'重做',2);await verify(flipped);
  await saveCopy(ctx,A,'pdf-local-axes');
  await verify(flipped);
  await shot('pdf-axis-reopen');
}
export async function checkPictureOpacity(ctx){
  const {hit,until,evaluate,ui,valueOf,shot,project}=ctx;
  await editReady(ctx,F,1);
  const old=await placement(ctx),source=readFileSync(join(project,F));
  const field=prop('不透明度（%）');
  const pick=async(x,value)=>{
    await pickLayerImage(ctx,x,210,F);
    await until(()=>evaluate(ui(bar+'.pdf-context-summary')+'?.textContent.includes("不透明度 '+value+'%")'),'reflect the selected image in the context bar');
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
    await hit('inspect image opacity',ribbon('图片不透明度')+':enabled');
    await until(()=>evaluate(ui(field)+'?.valueAsNumber==='+value),'image opacity '+value);
  };
  await pick(83,100);
  await valueOf(field,'40');
  await key(ctx,'Escape',27);
  assert.deepEqual(await placement(ctx),old);
  assert.equal(await cursor(ctx),0);
  assert.deepEqual(readFileSync(join(project,F)),source);
  await pick(83,100);
  await valueOf(field,'40');
  await submitProperty(ctx);
  await readyStep(ctx,1);
  const expected=old.map((item,i)=>i?item:{...item,opacity:.4});
  assert.deepEqual(await placement(ctx),expected);
  await pick(293,100);
  await shot('pdf-opacity-second-full');
  await valueOf(field,'20');
  await key(ctx,'Escape',27);
  await pick(83,40);
  await shot('pdf-opacity-first-40');
  await key(ctx,'Escape',27);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await placement(ctx),old);
  await historyStep(ctx,'重做',1);assert.deepEqual(await placement(ctx),expected);
  await saveCopy(ctx,F,'pdf-local-opacity');
  assert.deepEqual(await placement(ctx),expected);
  await shot('pdf-opacity-reopen');
}
export async function checkImageCenter(ctx){
  const {until,ui,evaluate,call,shot}=ctx;
  await editReady(ctx,F,1);
  const old=await placement(ctx);
  await paperMouse(ctx,85,210,1,520,370);
  await until(()=>evaluate('Boolean('+ui('.pdf-image-transform')+')'),'first image handles');
  const r=await evaluate(ui(stage(1)+' .pdf-surface')+'.getBoundingClientRect().toJSON()');
  const drag=(type,x)=>call('Input.dispatchMouseEvent',{type,x:r.left+r.width*x/520,y:r.top+r.height*(1-210/370),button:'left',
    buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1});
  await drag('mousePressed',85);
  await drag('mouseMoved',244);
  await until(()=>evaluate('Boolean('+ui('.pdf-alignment-guides line[x1="500"][x2="500"]')+')'),'snap on the page center');
  await shot('pdf-guide-page-center');
  await drag('mouseReleased',244);
  await until(()=>evaluate('!'+ui('.pdf-alignment-guides')),'clear alignment guide on release');
  await readyStep(ctx,1);
  const current=await placement(ctx);
  assert.equal(current[0].matrix[4]+current[0].matrix[0]/2,260);
  assert.deepEqual(current[1],old[1]);
  await shot('pdf-guide-released');
  await historyStep(ctx,'撤销',0);assert.deepEqual(await placement(ctx),old);
  await historyStep(ctx,'重做',1);assert.deepEqual(await placement(ctx),current);
  await saveCopy(ctx,F,'pdf-local-center');assert.deepEqual(await placement(ctx),current);
}
export async function checkInsertReview(ctx){
  const {ui,evaluate,hit,until,shot,project}=ctx;
  const original=readFileSync(join(project,A));
  await editReady(ctx,A,1);
  await hit('show insert group',tab('开始'));
  const state=()=>evaluate('Object.assign({},'+ui('.pdf-document')+'.dataset)');
  const initial=await state();
  await hit('insert a page object',ribbon('插入对象'));
  await hit('pick annotation from insertion menu',menuItem('便笺和文本框 · 批注'));
  await hit('arm rectangle','[role=menuitemradio][aria-label="矩形标注"]');
  await until(()=>evaluate(ui(bar+'.pdf-context-title')+'?.textContent==="矩形标注"'),'show chosen annotation tool');
  const active=await state();
  await shot('pdf-insert-annotation');
  await key(ctx,'Escape',27);
  await until(()=>evaluate('!'+ui('[data-pdf-drawing]')),'leave the active annotation');
  const after=await state();
  console.log('annotation insertion',initial,active,after);
  assert.equal(after.pdfTool,initial.pdfTool);
  assert.deepEqual(readFileSync(join(project,A)),original);
  assert.equal(await cursor(ctx),0);
  await shot('pdf-insert-annotation-escape');
}

export async function checkInlineRanges(ctx) {
  const {hit,ui,call,until,evaluate,shot}=ctx;
  await editReady(ctx,A,1);
  const old=await joinedPageText(ctx);
  await openText(ctx,'BOLD ',1);
  await evaluate(ui(input)+'.setSelectionRange(6,10)');
  await call('Input.insertText',{text:'H2O'});
  await until(()=>evaluate('!!'+ui('.pdf-inline-page-preview')),'H2O live draft');
  await hit('commit formula',bar+action('应用改字')+':enabled');
  await readyStep(ctx,1);
  const state=async()=>(await textItems(ctx)).map(({text,x,y,editorAppearance:a})=>[text,x,y,!!a?.underline,a?.risePoints??0]);
  const format=async(needle,start,end,name,n)=>{
    const before=await state();
    await paperMouse(ctx,350,150);
    await dragLine(ctx,1,needle,start,end);
    console.log('selection',needle,await evaluate('window.getSelection().toString()'));
    await hit(name,ribbon(name)+':enabled');
    await readyStep(ctx,n);
    const after=await state();
    console.log('range typography',name,after);
    assert.equal(await joinedPageText(ctx),old.replace('BOLD','H2O'));
    await historyStep(ctx,'撤销',n-1);await waitPage(ctx);assert.deepEqual(await state(),before);
    await historyStep(ctx,'重做',n);await waitPage(ctx);assert.deepEqual(await state(),after);
    return after;
  };
  const base=await state();
  const level=base.find(v=>v[0].startsWith('H2O'))[2];
  const lowered=await format('H2O',1,2,'下标',2);
  const two=lowered.find(v=>v[0]==='2');
  assert.ok(two[4]<0 && two[2]<level);
  assert.equal(lowered.find(v=>v[0].startsWith('O'))[2],level);
  await shot('pdf-chemical-subscript');
  const caret=async name=>{
    await paperMouse(ctx,350,150);
    await openText(ctx,name);
    assert.equal(await evaluate(ui(input)+'.value'),name);
    const point=await caretCenter(ctx,0);
    const y=await evaluate('(()=>{const p='+ui(page(1))+'.getBoundingClientRect();return (p.bottom-'+point.y+')*380/p.height})()');
    await key(ctx,'Escape',27);
    return y;
  };
  const low=await caret('2'),normal=await caret('H');
  console.log('formula caret',low,normal);
  assert.ok(Math.abs(normal-low-5.52)<.1);
  const raised=await format('Plain',4,5,'上标',3);
  const n=raised.find(v=>v[0]==='n');
  assert.ok(n[4]>0 && n[2]>level);
  assert.equal(raised.find(v=>v[0]==='H')[2],level);
  const final=await format('White native text',5,7,'正文下划线',4);
  assert.deepEqual(final.filter(v=>v[3]).map(v=>v[0]),[' n']);
  assert.equal((await annotations(ctx)).length,0);
  await shot('pdf-space-letter-underline');
  await saveCopy(ctx,A,'pdf-inline-ranges');
  assert.deepEqual(await state(),final);
}
export async function checkIncreaseLimit(ctx){
  const {hit,evaluate,ui,shot,until}=ctx;
  await editReady(ctx,A,1);
  const state=async()=>(await textItems(ctx)).map(({text,x,y,width,fontSize})=>[text,x,y,width,fontSize]);
  const original=await state();
  await dragLine(ctx,1,'BOLD');
  const step=async n=>{
    await until(()=>evaluate(ui(styleSize)+'?.getAttribute("aria-description")==="'+(22+n)+'"'),'ready for next size increment');
    await hit('grow selected glyphs',ribbon('增大字号 1 pt')+':enabled');
    await until(async()=>await cursor(ctx)===n||await evaluate('/相邻文字/.test(document.querySelector("#notice").textContent)'),'font step or collision report');
    const items=await state();
    console.log('increase',n,items.filter(v=>v[0].startsWith('B')||v[0]==='Italic'));
    await waitPage(ctx);
    return items;
  };
  const first=await step(1);
  assert.equal(first.find(v=>v[0]==='BOLD')[4],24);
  await step(2);
  await step(3);
  await until(()=>evaluate('/相邻文字/.test(document.querySelector("#notice").textContent)'),'explain insufficient space near the original glyphs');
  await shot('pdf-oversize-recover');
  const count=await cursor(ctx);
  assert.equal(count,2);
  const stable=await state();
  assert.deepEqual(stable.find(v=>v[0]==='Italic'),original.find(v=>v[0]==='Italic'));
  await historyStep(ctx,'撤销',1);assert.deepEqual(await state(),first);
  await historyStep(ctx,'重做',2);assert.deepEqual(await state(),stable);
  await saveCopy(ctx,A,'pdf-size-boundary');assert.deepEqual(await state(),stable);
}

export async function checkSecondIndent(ctx){
  const {hit,valueOf,ui,until,evaluate,shot}=ctx;
  await editReady(ctx,block87,1);
  const items=async()=>(await textItems(ctx)).map(i=>[i.text,i.x,i.y]);
  const initial=await items();
  await dragLine(ctx,1,'LEFT RED TIDE RIGHT');
  await hit('change second paragraph only',ribbon('原生文字块排版')+':enabled');
  const d='.pdf-text-block-layout[open] ',apply=d+action('应用排版');
  const set=(label,n)=>valueOf(d+'input[aria-label="'+label+'"]',String(n));
  const lines=()=>evaluate('Array.from(document.querySelectorAll(".pdf-text-block-line"),n=>[+n.dataset.paragraph,+n.dataset.lineX,+n.dataset.lineY,n.textContent])');
  await until(()=>evaluate('!!'+ui(d+'textarea')),'paragraph controls');
  await evaluate(ui(d+'textarea')+'.select()');
  await ctx.call('Input.insertText',{text:'LEFT RED\nNORTH DOCK EAST WEST'});
  await set('块宽度（pt）',235);await set('块高度（pt）',110);
  await set('基线行距（pt）',29);
  await set('设置第几段',2);await set('基线行距（pt）',29);await set('首行缩进（pt）',13);
  const result=await until(async()=>{
    const rows=await lines();
    return rows.some(r=>r[0]===1&&r[1]===13)&&rows;
  },'inset second paragraph',3500).catch(async err=>{
    await shot('pdf-indent-state');
    console.log('layout diagnostic',await lines(),await evaluate(ui('.pdf-text-block-layout')+'?.innerText'));
    throw err;
  });
  console.log('second paragraph layout',result);
  const second=result.findIndex(r=>r[0]===1);
  assert.ok(second>0&&second<result.length-1);
  assert.ok(result.every((row,index)=>row[1]===(index===second?13:0)));
  await shot('pdf-second-paragraph-only');
  await hit('apply paragraph indent',apply+':enabled');
  await readyStep(ctx,1).catch(async err=>{
    console.log('layout commit diagnostic',await evaluate('[document.querySelector(".pdf-text-block-layout")?.innerText,document.querySelector("#notice")?.innerText]'));
    throw err;
  });
  const final=await items();
  console.log('native layout',final);
  assert.ok(final.slice(0,result.length).every((row,index)=>Math.abs(row[1]-initial[0][1]-(index===second?13:0))<.01));
  assert.deepEqual(final.at(-1),initial.at(-1));
  await historyStep(ctx,'撤销',0);assert.deepEqual(await items(),initial);
  await historyStep(ctx,'重做',1);assert.deepEqual(await items(),final);
  await saveCopy(ctx,block87,'pdf-second-paragraph');assert.deepEqual(await items(),final);
}
export async function checkDraftOverflow(ctx){
  const {call,ui,hit,until,evaluate,shot}=ctx;
  await editReady(ctx,A,1);
  const original=await read(ctx);
  await openText(ctx,'BOLD ',1);
  await evaluate(ui(input)+'.setSelectionRange(6,10)');
  await ctx.valueOf(bar+'select[aria-label="文字排法"]','preserve-position');
  await evaluate(ui(input)+'.focus({preventScroll:true})');
  await call('Input.insertText',{text:'BOLD PLUS'});
  const error='.pdf-inline-text-error';
  await until(()=>evaluate(ui(error)+'?.textContent.includes("缩短")'),'a recoverable position conflict');
  const geometry=async()=>evaluate('['+[error,bar+'.pdf-context-draft [role=alert]',bar+action('应用改字'),bar+action('放弃改字')].map(s=>ui(s)).join(',')+'].map(n=>{const b=n.getBoundingClientRect();return [n.innerText,b.x,b.y,b.width,b.height,n.scrollWidth,n.clientWidth,n.scrollHeight,n.clientHeight,n.contains(document.elementFromPoint(b.left+b.width/2,b.top+b.height/2))]})');
  console.log('error layout',await geometry());
  await shot('pdf-draft-overflow-visible');
  for(const [name,x,y,w,h,sw,cw,sh,ch,seen] of await geometry()){
    assert.ok(x>=0 && y>=0 && w>0 && h>0 && sw<=cw+1 && sh<=ch+1 && seen,name);
    if(name.includes('缩短'))assert.ok(w>=200 && h<=145);
  }
  await hit('discard the conflicting edit',bar+action('放弃改字'));
  assert.deepEqual(await read(ctx),original);
  assert.equal(await cursor(ctx),0);
}

async function inspectorForEdit(ctx,file) {
  await editReady(ctx,file,1);
  const {hit,evaluate,until,ui}=ctx;
  await hit('view options',tab('工具'));
  if(await evaluate('!!'+ui('.office-nav')+'?.offsetWidth'))await hit('hide the thumbnail list',ribbon('导航窗格'));
  if(!await evaluate('!!'+ui('.office-properties')+'?.offsetWidth'))await hit('show the property pane',ribbon('属性窗格'));
  await until(()=>evaluate('!!'+ui('.office-properties')+'?.offsetWidth'),'show the property pane');
  await hit('edit native objects',tab('编辑'));
  await waitPage(ctx);
  await ctx.shot('pdf-inspector-start');
}
const propertyInput=name=>'.pdf-object-properties input[aria-label="'+name+'"]';
async function draftProperty(ctx,selector,value) {
  await ctx.until(()=>ctx.evaluate('!!'+ctx.ui(selector)),'editable '+selector);
  await ctx.evaluate(ctx.ui(selector)+'.scrollIntoView({block:"center",inline:"nearest"})');
  await ctx.mouseClick(selector);
  await ctx.evaluate(ctx.ui(selector)+'.select()');
  await ctx.call('Input.insertText',{text:String(value)});
  assert.equal(await ctx.evaluate(ctx.ui(selector)+'.valueAsNumber'),value);
}
export async function checkSlantedSpacing(ctx){
  const {until,evaluate,ui,shot}=ctx;
  await inspectorForEdit(ctx,A);
  const spacing=propertyInput('字符间距（pt）');
  const data=async()=>{
    const item=(await textItems(ctx)).find(r=>r.text==='Turn type');
    return [item.x,item.y,item.transform,item.editorAppearance.spacing,item.advances.map(g=>g[1])];
  };
  const original=await data();
  await gesture(ctx,await rotatedInk(ctx));
  await draftProperty(ctx,spacing,-1);
  const firstField=await evaluate(ui(spacing)+'.id');
  await key(ctx,'Enter',13);
  await readyStep(ctx,1);
  const after=await data();
  console.log('rotated tracking',original,after);
  assert.deepEqual(after.slice(0,3),original.slice(0,3));
  assert.equal(after[3],-1);
  assert.ok(after[4].every((advance,index)=>Math.abs(advance+1-original[4][index])<.0001));
  await until(()=>evaluate(ui(spacing)+'?.id!=='+JSON.stringify(firstField)+' && '+ui(spacing)+'?.valueAsNumber===-1 && document.activeElement==='+ui(spacing)),'refocus after native spacing update');
  await draftProperty(ctx,spacing,-35);await key(ctx,'Enter',13);
  const error='.pdf-number-feedback:not(:empty)';
  await until(()=>evaluate(ui(error)+'?.textContent.includes("过密")'),'explain non-monotonic glyphs',3800).catch(async err=>{
    console.log('tracking limit',await data(),await evaluate('[document.querySelector(".pdf-object-properties")?.innerText,document.querySelector("#notice")?.innerText]'));
    await shot('pdf-negative-tracking-debug');throw err;
  });
  assert.equal(await cursor(ctx),1);assert.deepEqual(await data(),after);
  await shot('pdf-negative-tracking-limit');
  await key(ctx,'Escape',27);
  assert.equal(await evaluate(ui(spacing)+'.valueAsNumber'),-1);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await data(),original);
  await historyStep(ctx,'重做',1);assert.deepEqual(await data(),after);
  await saveCopy(ctx,A,'pdf-rotated-tracking');assert.deepEqual(await data(),after);
}
export async function checkInspectorSwitch(ctx){
  await inspectorForEdit(ctx,F);
  const {until,evaluate,ui,shot}=ctx;
  const width=propertyInput('图片宽度（pt）');
  const pick=x=>paperMouse(ctx,x,210,1,520,370);
  const base=await stateOfPhotos(ctx);
  await pick(83);
  await draftProperty(ctx,width,113);
  // Keep the pointer down across the field's blur. A fast AST commit used to
  // tear down the page before it could handle the matching pointerup.
  const second=await evaluate("(()=>{const b="+ui(stage(1)+' .pdf-surface')+".getBoundingClientRect();return {x:b.left+b.width*293/520,y:b.top+b.height*160/370}})()");
  await ctx.call('Input.dispatchMouseEvent',{type:'mousePressed',...second,button:'left',buttons:1,clickCount:1});
  try { await new Promise(resolve=>setTimeout(resolve,600)) }
  finally { await ctx.call('Input.dispatchMouseEvent',{type:'mouseReleased',...second,button:'left',buttons:0,clickCount:1}) }
  await readyStep(ctx,1);
  const result=await stateOfPhotos(ctx);
  console.log('switch property',base,result,await evaluate(ui('.pdf-object-properties')+'?.innerText'));
  assert.deepEqual(result[1],base[1]);
  assert.equal(result[0].editablePlacement.width,113);
  const other=base[1].editablePlacement.width;
  await until(()=>evaluate(ui(width)+'?.valueAsNumber==='+other),'second image uses own width',3600).catch(async err=>{
    await shot('pdf-inspector-switch-debug');
    console.log('inspector state',await evaluate('[document.querySelector(".pdf-selection-status")?.innerText, document.querySelector(".pdf-object-properties")?.innerText,document.activeElement?.outerHTML.slice(0,190)]'));
    throw err;
  });
  await draftProperty(ctx,width,87);
  await key(ctx,'Escape',27);
  assert.equal(await evaluate(ui(width)+'.valueAsNumber'),other);
  assert.equal(await cursor(ctx),1);
  await shot('pdf-inspector-switch-owner');
  await historyStep(ctx,'撤销',0);assert.deepEqual(await stateOfPhotos(ctx),base);
  await historyStep(ctx,'重做',1);assert.deepEqual(await stateOfPhotos(ctx),result);
  await saveCopy(ctx,F,'pdf-property-switch');assert.deepEqual(await stateOfPhotos(ctx),result);
}

const printed47='pdf-47-viewport-physical-scale.pdf';
const blend56='pdf-56-native-transparency-compositing.pdf';
export const pdfMergeSources=[printed47,C,blend56];
export async function checkMergeSources(ctx){
  const {project,evaluate,ui,until,hit,shot,call,valueOf,waitForForm,savedChecklistSamples}=ctx;
  const {unzipSync}=await import('fflate');
  const file=printed47;
  const paths=['first','second'].map(n=>join(project,n,'same.pdf'));
  for(const [i,path] of paths.entries()){
    mkdirSync(join(project,i?'second':'first'),{recursive:true});
    copyFileSync(join(project,i?blend56:C),path);
  }
  const original=readFileSync(join(project,file)),backup=paths.map(p=>readFileSync(p));
  await editReady(ctx,file,1);
  await hit('page tools',tab('页面'));
  const pageMarker=()=>evaluate(ui('.pdf-page-status')+'.textContent');
  const initialPage=await pageMarker();
  const dialog='.pdf-page-import-preview[open] ';
  const row=path=>'.path-picker[open] .path-picker-row[data-path='+JSON.stringify(path)+']';
  const choose=async i=>{
    const dir=join(project,i?'second':'first');
    await until(()=>evaluate('!!'+ui(row(dir))),'show folder '+dir);
    await evaluate(ui(row(dir))+'.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}))');
    await hit('choose same.pdf in '+dir,row(paths[i]));
    await hit('confirm source','.path-picker[open] '+action('确认')+':enabled');
  };
  const confirm=dialog+action('确认页面变更')+':enabled';
  const sequence=async()=>{
    await hit('merge the first same.pdf',ribbon('合并 PDF 文件'));
    await choose(0);
    await until(()=>evaluate('!!'+ui(confirm)),'preview 18');
    await hit('append another file from a second directory',dialog+action('追加来源'));
    await choose(1);
    const summary=()=>evaluate('Array.from(document.querySelectorAll(".pdf-page-import-summary"),n=>n.textContent)');
    await until(async()=> (await summary()).length===2&&await evaluate('!!'+ui(confirm)),'preview both files');
    await hit('move second source before first',dialog+action('上移来源 2'));
    const next=await until(async()=>{
      const parts=await summary();
      return parts.length===2&&parts[0].includes('second/same.pdf')&&await evaluate('!!'+ui(confirm))&&parts;
    },'rebuild combined thumbnails in reordered sequence');
    console.log('two names',next);
    assert.match(next[0],/3 页.*4–6/u);assert.match(next[1],/first\/same.pdf.*2 页.*7–8/u);
    await shot('pdf-reordered-same-name');
  };
  const count=async()=>(await preview(ctx)).pageCount;
  await sequence();await hit('cancel combined edit',dialog+action('取消'));
  assert.equal(await cursor(ctx),0);assert.equal(await count(),3);
  assert.equal(await pageMarker(),initialPage);
  assert.deepEqual(readFileSync(join(project,file)),original);
  const dest=join(project,'pdf-overlap-split');
  mkdirSync(dest,{recursive:true});
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:dest});
  await hit('organize the original three pages',orgButton('组织页面'));
  await hit('split the original',orgButton('按范围拆分'));
  const range=prop('拆分范围（用分号分组）');
  const names=prop('分组文件名（分号分隔，留空自动编号）');
  const submit='.form-popover button[type=submit]';
  const description=async()=>evaluate(ui('.form-popover .pdf-range-summary')+'.textContent');
  await valueOf(range,'1-2,2；2-3');
  await valueOf(names,'Chart；chart.pdf');
  assert.match(await description(),/文件名重复/u);
  assert.ok(await evaluate(ui(submit)+'.disabled'));
  await shot('pdf-split-duplicate-name');
  await key(ctx,'Escape',27);
  const {readdirSync}=await import('node:fs');
  assert.deepEqual(readdirSync(dest),[]);
  assert.equal(await cursor(ctx),0);assert.equal(await count(),3);
  assert.equal(await pageMarker(),initialPage);
  await hit('split with repeated page in two outputs',orgButton('按范围拆分'));
  await valueOf(range,'1-2,2；2-3');await valueOf(names,'one；two');
  const summary=await description();
  console.log('split overlap',summary);
  assert.match(summary,/组内重复页只取一次，跨组重复页分别保留/u);
  await shot('pdf-split-repeat-preview');
  await hit('export two PDFs in one ZIP',submit+':enabled');
  await waitForForm();
  const zip=await until(()=>readdirSync(dest).find(n=>n.endsWith('.zip')),'split archive');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  const files=unzipSync(readFileSync(join(dest,zip)));
  assert.deepEqual(Object.keys(files),['one.pdf','two.pdf']);
  for(const [name,bytes] of Object.entries(files))writeFileSync(join(savedChecklistSamples,name),bytes);
  console.log(execFileSync(process.env.MOKREW_PDF_PYTHON,['-c',`
import pymupdf as pdf,sys
s,a,b=map(pdf.open,sys.argv[1:])
assert len(s)==3 and len(a)==len(b)==2
for page,part,out in [(0,a,0),(1,a,1),(1,b,0),(2,b,1)]:
 assert s[page].get_pixmap().samples==part[out].get_pixmap().samples
print("source 1,2 and 2,3 pixel match, including overlap")
`,join(project,file),join(savedChecklistSamples,'one.pdf'),join(savedChecklistSamples,'two.pdf')],{encoding:'utf8'}));
  assert.deepEqual(readFileSync(join(project,file)),original);
  await sequence();await hit('confirm the reordered merge',confirm);
  await until(async()=>await count()===8,'append two sources in one operation');
  const verify=async()=>{
    const text=async n=>(await read(ctx,n)).map(r=>r.text).join('');
    assert.match(await text(4),/Page blend-mode array/u);
    assert.match(await text(7),/Shipment review drawing/u);
    assert.match(await text(8),/Handoff review/u);
  };
  await verify();
  await historyStep(ctx,'撤销',0);assert.equal(await count(),3);
  await historyStep(ctx,'重做',1);await verify();
  await saveCopy(ctx,file,'pdf-merge-collision');await verify();
  for(const [i,path] of paths.entries())assert.deepEqual(readFileSync(path),backup[i]);
}
