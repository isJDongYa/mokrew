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
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export const toolbarFiles=['docx-01-operations-handbook.docx','docx-21-valve-handover-table-layout.docx'];
const ribbon='.document-ribbon:not([hidden])',entry=name=>'.overlay-layer [role^=menuitem][aria-label="'+name+'"]';
const pins='.office-pinned-actions [data-office-pinned]',arrow=ribbon+' .word-quick-menu';
const quote=JSON.stringify;

export async function checkPins(c){
 const d=localDocxDriver(c),[first,other]=toolbarFiles;
 const {evaluate,mouseClick,shot,call,until}=c;
 const source=toolbarFiles.map(n=>readFileSync(join(c.project,n)));
 const log=[];
 const order=()=>evaluate('Array.from(document.querySelectorAll('+quote(pins)+'),b=>b.ariaLabel)');
 const click=async s=>{await d.observe(s);await mouseClick(s)};
 async function verify(label,values){
   await until(async()=>quote(await order())===quote(values),label);
   log.push({label,values:await order()});
   assert.equal((await d.status()).dirty,false);
 }
 async function toggle(name,checked){
   await click(arrow);await click(entry('固定常用命令'));await d.observe(entry(name));
   assert.equal(await evaluate('document.querySelector('+quote(entry(name))+').ariaChecked'),String(checked));
   await click(entry(name));
 }
 async function reenter(file){
   await c.toggleMax(false);await c.restartDocxWindow();
   await c.resize(1740,996);await d.scenario(file);
 }
 await c.resize(1740,996);await d.scenario(first);
 await verify('initial',[]);
 await toggle('加粗',false);await toggle('增大字号',false);
 await verify('added',['加粗','增大字号']);
 const point=await c.mousePoint(pins+'[aria-label="增大字号"]');
 for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
 await click(entry('向前移动'));await verify('order',['增大字号','加粗']);
 await shot('t013-order');
 await evaluate('(()=>{const open=window.open;window.open=function(...args){const child=open.apply(this,args);if(args[1]?.startsWith("mokrew-word-")){window.secondWordPane=child;window.open=open}return child}})()');
 await click(ribbon+' [data-office-tab=view]');
 await clickWordRibbon(c,'button[aria-label="新建窗口"]:enabled');
 await until(()=>evaluate('!!window.secondWordPane?.document?.querySelector(".panel-toolbar")'),'open second window');
 const child=await evaluate('(()=>{const doc=window.secondWordPane.document;return {pins:doc.querySelectorAll(".office-pinned-actions").length,local:doc.querySelectorAll(".panel-toolbar button").length}})()');
 assert.equal(child.pins,0);assert.ok(child.local);
 await evaluate('window.secondWordPane.close()');
 await until(()=>evaluate('window.secondWordPane.closed'),'closed second window');
 await verify('primary retained',['增大字号','加粗']);
 await reenter(other);await verify('restarted with other file',['增大字号','加粗']);
 await toggle('增大字号',true);await verify('removed',['加粗']);
 await click(arrow);await click(entry('恢复默认快捷工具栏'));await verify('reset',[]);
 await reenter(first);await verify('reset survived restart',[]);
 await shot('t013-restored');
 for(const [i,n]of toolbarFiles.entries())assert.deepEqual(readFileSync(join(c.project,n)),source[i]);
 d.record('t013-pins',null,{log,child,unchanged:toolbarFiles});
 c.passed('UI-T013');
}

export async function checkCommandSelection(c){
 const d=localDocxDriver(c),[first]=toolbarFiles;
 const {evaluate,mouseClick,shot,until}=c;
 const source=readFileSync(join(c.project,first));
 const search=ribbon+' .office-command-launcher',panel='.office-command-search',input=panel+' input';
 const head=d.line('E0000000'),dialog='dialog.word-settings[open]';
 const find='.word-advanced-find[open] input[aria-label="查找内容"]';
 const sel=()=>evaluate('({text:getSelection().toString(),direction:getSelection().direction})');
 const findWord=async()=>{await clickWordRibbon(c,'button[aria-label="查找"]');await d.observe(find);return evaluate('document.querySelector('+quote(find)+').value')};
 const esc=async()=>{await d.press('Escape','Escape',27);await evaluate("new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))")};
 await c.resize(1760,1000);await d.scenario(first);
 await d.clickGlyph(head,2);await findWord();
 await evaluate('document.querySelector('+quote(find)+').select()');await d.typing('登记处');await esc();
 const initial=await d.status();await d.select(head,head,2,5,true);
 const before=await sel();assert.equal(before.text,'观测站');assert.equal(before.direction,'backward');
 const lookup=async label=>{
   await mouseClick(search);await d.observe(input);
   await d.typing(label);const row=panel+' button[aria-label="'+label+'"]';
   await d.observe(row);return evaluate('(()=>{const b=document.querySelector('+quote(row)+');return {label:b.innerText,hint:b.getAttribute("aria-description"),disabled:b.disabled}})()');
 };
 const denied=await lookup('裁剪图片');
 assert.ok(denied.disabled);assert.match(denied.label,/先选择图片/u);await esc();
 d.record('t018-cancel',null,{before,after:await sel(),focus:await evaluate('document.activeElement.outerHTML.slice(0,190)'),denied});
 assert.deepEqual(await sel(),before,'command search cancelled without losing range');
 const enabled=await lookup('段落设置');assert.equal(enabled.disabled,false);assert.match(enabled.label,/开始.*段落/u);
 await shot('t018-command-page');
 await d.press('Enter','Enter',13);await d.observe(dialog+'[aria-label="段落设置"]');
 await shot('t018-paragraph');await esc();
 await until(async()=>quote(await sel())===quote(before),'restored original selection');
 await d.clickGlyph(head,2);const bodyQuery=await findWord();assert.equal(bodyQuery,'登记处');await esc();
 assert.equal((await d.status()).cursor,initial.cursor);
 assert.deepEqual(readFileSync(join(c.project,first)),source);
 d.record('t018-search',null,{denied,enabled,before,bodyQuery});
 c.passed('UI-T018');
}

export async function checkLocalCommandTargets(c){
  const d=localDocxDriver(c),[name]=toolbarFiles;
  await c.resize(1720,980);await d.scenario(name);
  const line=d.line('E0000004');
  await d.clickGlyph(line,2);
  const bounds=()=>c.evaluate('({x:screenX,y:screenY,w:outerWidth,h:outerHeight})');
  const owner=await bounds(),initial=await d.word(),rows=[];
  const block=w=>w.blocks.find(b=>b.id==='word:para:E0000004');
  const area=b=>b.runs.flatMap(r=>Array.from(r.text,()=>r)).slice(2,5);
  const style=b=>area(b).map(r=>[r.verticalAlign??'',r.glyphFill?.toUpperCase()??'',!!r.eastAsianLayout?.vertical]);
  const state=w=>({align:block(w).paragraphFormat?.alignment??'left',style:style(block(w)),text:block(w).text});
  const initialText=block(initial).text;
  assert.ok(initialText.length>6);
  async function change(label,check){
    await d.select(line,line,2,5,true);
    const cursor=(await d.status()).cursor,prior=state(await d.word());
    await d.command(label);
    if(label==='字形填充'){
      const field='.form-popover [aria-label="填充颜色"]';
      await d.observe(field);await c.valueOf(field,'#2744b6');
      await c.mouseClick('.form-popover form button[type=submit]');
    }
    await c.until(async()=>(await d.status()).cursor===cursor+1,label+' changed current paragraph');
    const current=state(await d.word());
    rows.push({label,prior,current,bounds:await bounds()});d.record('local-commands',null,rows);
    assert.ok(check(current),label+' '+JSON.stringify(current));assert.notDeepEqual(prior,current);
    assert.equal(current.text,initialText);assert.deepEqual(await bounds(),owner);
    await d.roundtrip(w=>JSON.stringify(state(w))===JSON.stringify(prior),w=>JSON.stringify(state(w))===JSON.stringify(current));
  }
  for(const [label,align]of [['居中','center'],['右对齐','right'],['左对齐','left']])await change(label,s=>s.align===align);
  await change('上标',s=>s.style.every(([v])=>v==='superscript'));
  await change('下标',s=>s.style.every(([v])=>v==='subscript'));
  await change('竖排文字',s=>s.style.every(([, ,on])=>on));
  await change('恢复横排',s=>s.style.every(([, ,on])=>!on));
  await change('字形填充',s=>s.style.every(([,fill])=>fill==='#2744B6'));
  const target=state(await d.word());
  await c.saveDocument();await c.reopenSavedOffice(name,line);
  const after=await d.word();assert.deepEqual(state(after),target);
  const other=w=>w.blocks.filter(b=>b.id!==block(w).id).map(b=>[b.text,b.runs?.map(r=>[r.text,r.verticalAlign,r.glyphFill]),b.paragraphFormat?.alignment]);
  assert.deepEqual(other(after),other(initial));
  d.record('local-commands',name,rows);await c.shot('local-commands-reopened');
  c.passed('DOCX-local-command-targets');
}
