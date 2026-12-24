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

export async function editSmart(c,code,i,driver){
  const {ui,call,evaluate,mousePoint,valueOf}=c;
  const {deck,go,click,canvas,visible,tab,tool,form,field}=driver;
  const page=code==='P110'?'257':'256',shape=code==='P117'?'71':'31';
  await go(page);
  if(code==='P117'&&!i){
    await click(canvas+' [data-slide-shape="71"]');await tab('插入');await tool('将列表转换为图示');
    return;
  }
  const target=(await deck()).slides.find(s=>s.id===page).elements.find(o=>o.id===shape);
  const label=code==='P110'?(i===1?'Spillway':'Gauge log'):code==='P117'?(i===1?'Compare the morning log':'Review the morning log'):'Compare sensors';
  const node=target.diagram.nodes.find(o=>o.text===label);
  assert.ok(node,label);
  const marker=canvas+' button[data-slide-diagram-node='+JSON.stringify(node.id)+']';
  await click(marker);await visible(marker+'[aria-pressed=true]');
  if(code==='P110'&&i===1){
    const {x,y}=await mousePoint(marker);
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{
      type,button:'right',buttons:type==='mousePressed'?2:0,x,y,clickCount:1});
    await click('[role=menuitem][aria-label="前移"]:not(:disabled)');
    return;
  }
  await tab('图示设计');
  if(code==='P110'&&!i){
    await tool('图示文本窗格');
    await click('.office-properties:not([hidden]) .office-slide-diagram-pane button[aria-label="降低层级"]:not(:disabled)');
    return;
  }
  if(code==='P110'||code==='P117'&&i===1){
    await tool('编辑图示文字');
    await visible(field+' [aria-label="节点"]');await valueOf(field+' [aria-label="节点"]',node.id);
    await form('文字',code==='P110'?'Gauge history':'Review the morning log');
    return;
  }
  const option=code==='P117'?0:i;
  await tool(['布局库','更改颜色','图示样式'][option]);
  const panel='[role=dialog][data-diagram-gallery]';
  await visible(panel);
  await evaluate('Promise.all('+ui(panel)+'.getAnimations().map(a=>a.finished)).then(()=>true)');
  await click(panel+' [data-diagram-option="'+['vertical-ltr','cycle135','raised'][option]+'"]');
}
