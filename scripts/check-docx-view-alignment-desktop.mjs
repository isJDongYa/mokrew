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
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const viewAlignmentFixtures = ['docx-01-operations-handbook.docx','docx-04-multilingual-formatting.docx'];

export async function checkDocxViewAlignment(context) {
  const {passed,resize,shot,mouseClick,mousePoint,saveDocument,reopenSavedOffice,until,evaluate,call}=context;
  const {scenario,word,line,clickGlyph,record,observe,command,roundtrip,press,status}=localDocxDriver(context);
  const item=title=>'.menu [role^=menuitem][aria-label="'+title+'"]';
  const query=selector=>'document.querySelector('+JSON.stringify(selector)+')';
  const [name,formatting]=viewAlignmentFixtures;
  await resize(1995,982);
  await scenario(formatting);
  const zoom='.word-status-tools input[data-zoom]';
  const dialog='dialog.word-zoom-dialog[open]';
  const stepper=dialog+' input[type=number]';
  const percent=()=>evaluate(query(zoom)+'.value');
  const history=(await status()).cursor;
  await context.valueOf(zoom,'104%');
  await until(async()=>await percent()==='104%','original 104 percent');
  await command('显示比例');
  await observe(stepper);
  for(const label of ['200%','150%','125%','100%','75%','页宽','文字宽度','整页']){
    const option=dialog+' [role=radio][aria-label="'+label+'"]';
    await mouseClick(option);
    await observe(option+'[aria-checked=true]');
    assert.equal(await evaluate(query(stepper)+'.valueAsNumber'),104);
    assert.equal(await evaluate('document.querySelectorAll("dialog.word-zoom-dialog [role=radio][aria-checked=true]").length'),1);
  }
  await shot('docx-t279-presets-104');
  await mouseClick(dialog+' button[aria-label="取消"]');
  assert.equal(await percent(),'104%');
  await command('显示比例');
  await mouseClick(stepper);
  await press('ArrowUp','ArrowUp',38);
  assert.equal(await evaluate(query(stepper)+'.valueAsNumber'),105);
  await mouseClick(dialog+' button[type=submit]');
  await until(async()=>await percent()==='105%','custom zoom from stepper');
  await command('100%');
  assert.equal(await percent(),'100%');
  const nav='.office-workspace > .office-nav';
  const dock=async position=>{
    await command('导航窗格选项');
    await observe(item('靠左'));
    await observe(item('靠右'));
    await observe(item('隐藏'));
    await mouseClick(item(position));
  };
  const right=()=>evaluate(query(nav)+'.getBoundingClientRect().left>'+query('.office-center')+'.getBoundingClientRect().left');
  await dock('靠右');
  await until(right,'navigation docked to the right');
  await mouseClick('[data-word-nav-tab=bookmarks]');
  const bookmarks='[data-word-nav-tab=bookmarks][aria-pressed=true]';
  await observe(bookmarks);
  await shot('docx-t273-dock-right');
  await dock('隐藏');
  await observe(nav+'[hidden]');
  await command('导航窗格');
  await until(()=>evaluate(query(bookmarks)+'?.getClientRects().length>0'),'reopen the prior navigation tab');
  assert.ok(await right());
  await dock('靠左');
  await until(async()=>!await right(),'navigation docked to the left');
  await observe(bookmarks);
  await shot('docx-t273-dock-left');
  await dock('隐藏');
  assert.equal((await status()).cursor,history);
  record('docx-view-zoom',formatting,{initial:104,presets:8,step:105,dock:['right','hidden','right','left']});
  passed('DOCX-T273-dock','DOCX-T279-presets','DOCX-T280-100');
  await context.toggleMax(false);
  await scenario(name);
  const initial=await word();
  const cursor=(await status()).cursor;
  const p=line('E0000004');
  await clickGlyph(p,2);
  await command('写作模式');
  await observe('[data-word-writing=paper]');
  const reveal=await mousePoint('.word-writing-reveal');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...reveal,buttons:0});
  await observe('[data-word-writing=ribbon]');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:reveal.x,y:reveal.y+220,buttons:0});
  await shot('docx-t269-hover');
  await press('Escape','Escape',27);
  await observe('[data-word-writing=paper]');
  await press('Escape','Escape',27);
  await until(()=>evaluate('!'+query('[data-word-writing]')),'exit writing mode');
  await command('单页');
  const visible=()=>evaluate('document.querySelectorAll(".office-center>.document-body .office-page:not([hidden])").length');
  await until(async()=>await visible()===1,'one visible physical sheet');
  await shot('docx-t282-single');
  await command('多页');
  await observe('.document-spread:not([hidden])');
  await until(async()=>await visible()===2,'two visible sheets');
  await shot('docx-t283-spread');
  await command('拆分窗口选项');
  await mouseClick(item('垂直拆分'));
  const divider='.word-split-bar[aria-orientation=vertical]:not([hidden])';
  await observe(divider);
  const at=await mousePoint(divider);
  for (const [type,x] of [['mousePressed',at.x],['mouseMoved',at.x+160],['mouseReleased',at.x+160]]) {
    await call('Input.dispatchMouseEvent',{type,x,y:at.y,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  }
  const ratio=()=>evaluate('Number('+query(divider)+'.getAttribute("aria-valuenow"))');
  await until(async()=>await ratio()>55,'drag a vertical separator');
  const moved=await ratio();
  await shot('docx-t287-vertical');
  await press('ArrowLeft','ArrowLeft',37);
  await until(async()=>await ratio()===moved-5,'keyboard resize follows the active axis');
  await command('拆分窗口选项');
  await mouseClick(item('取消拆分'));
  await observe('.word-paired-view[hidden]');
  assert.equal((await status()).cursor,cursor);
  passed('DOCX-T269-hover','DOCX-T273-restore','DOCX-T282-single','DOCX-T283-spread','DOCX-T287-axis');

  await evaluate('(()=>{const open=window.open.bind(window);window.open=(...args)=>{const child=open(...args);if(args[1]?.startsWith("mokrew-word-"))window.testDocxWindow=child;return child}})()');
  await command('新建窗口');
  const child='window.testDocxWindow?.document';
  const input=child+'.querySelector('+JSON.stringify('p[data-word-child-editor][data-paragraph="'+initial.blocks[4].id+'"]')+')';
  await until(()=>evaluate('!!'+input),'editable paragraph in the native child');
  const old=initial.blocks[4].text;
  const value='子窗修改'+old;
  const result=await evaluate('(()=>{const doc='+child+',p='+input+';p.focus();doc.getSelection().collapse(p,0);return doc.execCommand("insertText",false,"子窗修改")})()');
  assert.ok(result);
  const changed=w=>w.blocks[4].text===value;
  await until(async()=>changed(await word()) && await evaluate(query(p)+'?.textContent')===value,'native child commits to shared AST and paper');
  await until(()=>evaluate(input+'?.textContent==='+JSON.stringify(value)),'child repaints from the same revision');
  await roundtrip(w=>w.blocks[4].text===old,changed);
  await until(()=>evaluate(input+'?.textContent==='+JSON.stringify(value)),'history shared with the native child');
  await command('关闭文档窗口');
  await until(()=>evaluate('window.testDocxWindow.closed'),'close only the child');
  assert.ok((await status()).dirty);
  await saveDocument();
  await reopenSavedOffice(name,p);
  const saved=await word();
  assert.ok(changed(saved));
  await shot('docx-t286-reopen');
  record('docx-view-alignment',name,{split:moved,childParagraph:saved.blocks[4].id,text:saved.blocks[4].text});
  passed('DOCX-T286-child-input');
}
