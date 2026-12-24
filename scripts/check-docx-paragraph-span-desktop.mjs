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
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {book,session} from './check-docx-shape-drawing-desktop.mjs';

export {book};
export const samples=['docx-17-paragraph-surfaces-and-tabs.docx','docx-19-operating-procedures-numbering.docx'];
const ribbon='.document-ribbon:not([hidden]) ';
const tab=name=>ribbon+'[data-office-tab="'+name+'"]';
const tool=label=>ribbon+'button[aria-label="'+label+'"]:enabled';
const item=label=>'.menu [aria-label="'+label+'"]';
const line=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
const paint=p=>p.paragraphFormat??{};
const palette='.word-font-palette[role=dialog]';
const margins=['显示/隐藏段落布局按钮','显示/隐藏段落柄按钮'];
const labels=['段落标记','空格','制表符','手动换行符','分页符','分栏符','分节符','书签标记'];

const inputs=['部门,数量,日期,记录','北区,12,2026-12-12,甲','东区,14,2025-01-08,乙',
  '北区,12,2026-12-12,丙','北区,2,2026-12-01,丁','北区,12,2026-11-30,戊'];
function sortable(xml){
  const seed=inputs.map((s,i)=>'<w:p w14:paraId="D200003'+i+'"><w:pPr><w:ind w:left="'+(i+1)*80+'"/></w:pPr>'+
    '<w:r><w:t>'+s+'</w:t></w:r></w:p>').join('');
  return xml.replace('</w:p>','</w:p>'+seed);
}
const highlight=xml=>xml.replace('<w:r><w:t>Plant 17','<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>Plant 17');

async function setup(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  const sort=key==='spanSort',name=['marginButtons','tabStopOwner'].includes(key)?book[0]:samples[sort?1:0];
  if(sort||key==='spanShade')probe(c,name).prepare(sort?sortable:highlight);
  const {d,t,wait,history,note}=await session(c,key,name);
  await c.resize(1890,1030);await d.idle();await d.click(tab('home'));
  const count=sort?8:key==='marginButtons'?6:4;
  const read=async()=>{
    const blocks=(await t.read({scope:'body',limit:count})).items;
    const data=[];
    for(const {id} of blocks){
      const {text,paragraphFormat,runs,styleId}=await t.read({scope:'paragraph',id});
      data.push({id,text,paragraphFormat,styleId,runs:runs.map(r=>[r.text,r.highlight])});
    }
    return data;
  };
  let state=await read(),depth=(await d.status()).cursor;
  const original=state;
  const p=i=>line(state[i].id);
  note('original',{state});
  const select=async(a,b=a)=>{
    await d.node(p(a),'n.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
    await d.clickGlyph(p(a),2);await d.idle();
    if(a!==b)await d.select(p(a),p(b),0,state[b].text.length);
    await d.idle();
  };
  const step=async(label,act)=>{
    const before=state;
    await act();await wait(depth+1);await d.idle();
    state=await read();
    note(label,{state});assert.notDeepEqual(state,before);await c.shot(label);
    await history('撤销',depth);assert.deepEqual(await read(),before);
    await history('重做',++depth);assert.deepEqual(await read(),state);
    return state;
  };
  const reopen=async()=>{
    assert.deepEqual(state[0],original[0]);assert.deepEqual(state.at(-1),original.at(-1));
    await t.pages('live');await t.reopen();await t.pages('reopened');
    const reopened=await read();note('reopen',{reopened});assert.deepEqual(reopened,state);
    await c.shot('reopened');
  };
  return {d,t,note,p,original,read,select,step,reopen};
}

export async function spanSort(c){
  const {d,note,original,select,step,reopen}=await setup(c);
  assert.deepEqual(original.slice(1,7).map(b=>b.text),inputs);
  const form='.word-sort-keys ';
  const sort=async(label,order,reverse)=>{
    await select(1,6);
    const result=await step(label,async()=>{
      await d.command('排序段落');await d.click(form+'summary');
      for(const [name,val] of [['域分隔符','comma'],['列表','first'],['主要关键字',1],['数据类型','pinyin'],['顺序',reverse?'descending':'ascending'],
        ['次要关键字',2],['类型 2','number'],['第三关键字',3],['类型 3','date']]){
        await d.change(form+'[aria-label="'+name+'"]',val);
      }
      await c.shot(label+'-keys');
      await d.click(form+'button[type=submit]');
    });
    note(label+'-order',{order:result.slice(1,7).map(b=>inputs.indexOf(b.text))});
    assert.deepEqual(result.slice(1,7),order.map(i=>original[i+1]));
  };
  await sort('ascending',[0,4,5,1,3,2],false);
  await sort('descending',[0,2,4,5,1,3],true);
  await reopen();c.passed('UI-T073');
}

export async function spanMarks(c){
  const {d,p,original,note,select,step,reopen}=await setup(c);
  const start=(await d.status()).cursor;
  const options=async shown=>{
    await d.click(tool('编辑标记选项'));await d.observe(item('制表符'));
    const list=await c.evaluate('Array.from(document.querySelectorAll(".menu [role^=menuitem]"),n=>[n.ariaLabel,n.ariaChecked])');
    assert.deepEqual(list.map(([name])=>name),[labels[0],...margins,...labels.slice(1),'显示全部标记']);
    assert.deepEqual(list.filter(([name,v])=>!margins.includes(name)&&v==='true').map(([name])=>name),shown);
    return list;
  };
  const shown=[];
  for(const label of labels){
    const rows=await options(shown);
    note(label,{rows});await d.click(item(label));shown.push(label);
  }
  await options(shown);await c.shot('all-types');await d.click(item('段落标记'));
  await d.click(tab('view'));await d.click(tool('显示格式标记'));
  await c.until(()=>d.node('.word-format-marks','!n'),'marks removed from view');
  await d.click(tab('home'));await d.click(tool('显示格式标记'));
  await options(shown.slice(1));await d.press('Escape','Escape',27);await d.idle();
  await d.observe('.word-format-marks [data-word-format-mark=tab]');
  assert.equal(await d.node('.word-format-marks [data-word-format-mark=paragraph]','!!n'),false);
  await d.click(tool('显示格式标记'));
  assert.equal((await d.status()).cursor,start);
  await select(1);
  const after=await step('text',()=>d.typing('XYZ'));
  assert.ok(after[1].text.includes('XYZ')&&!original[1].text.includes('XYZ'));
  await reopen();await d.click('button.document-mode[aria-label="编辑"]');await d.idle();
  await d.click(tab('home'));await d.click(tool('显示格式标记'));
  note('restored',{rows:await options(shown.slice(1))});
  await c.shot('reopened-menu');await d.click(item('显示全部标记'));await d.observe('.word-format-marks [data-word-format-mark=paragraph]');
  assert.ok(await d.node(p(1),'n.textContent.includes("XYZ")'));
  c.passed('UI-T072');
}

export async function spanShade(c){
  const {d,note,p,original,select,step,reopen}=await setup(c);
  const color=(s,i)=>paint(s[i]).shading?.fill?.toUpperCase();
  const paper=async i=>d.node(p(i),`(()=>{
    const box=n.getBoundingClientRect(),viewport=n.closest('.office-page').getBoundingClientRect();
    const r=document.createRange();r.selectNodeContents(n);
    const highlight=Array.from(n.querySelectorAll('span'),e=>getComputedStyle(e).backgroundColor).filter(x=>x==='rgb(255, 255, 0)');
    return {x:box.left-viewport.left,end:box.right-viewport.left,text:r.getBoundingClientRect().right-viewport.left,
      highlight,fill:getComputedStyle(n).backgroundColor};
  })()`);
  const choose=async(a,b,selector)=>{
    await select(a,b);await d.click(tool('段落底纹选项'));await d.click(selector);
  };
  assert.equal(original[1].runs[0][1],'#FFFF00');
  const theme=await step('theme',()=>choose(1,2,palette+' [data-word-theme-color="accent2"][data-word-tint="CC"]'));
  for(const i of [1,2])assert.equal(paint(theme[i]).shading.themeFill,'accent2');
  const standard=await step('standard',()=>choose(1,1,palette+' fieldset:nth-of-type(2) button[aria-label="#FFC000"]'));
  assert.equal(color(standard,1),'#FFC000');
  await select(1,2);
  const filled=await step('reuse',()=>d.click(tool('应用段落底纹')));
  for(const i of [1,2])assert.equal(color(filled,i),'#FFC000');
  const visual=await Promise.all([1,2,3].map(paper));note('ink',{visual});
  for(const i of [0,1]){
    assert.equal(visual[i].fill,'rgb(255, 192, 0)');
    assert.ok(Math.abs(visual[i].end-visual[2].end)<1);
  }
  assert.ok(visual[0].end>visual[0].text+35);
  assert.ok(visual[0].highlight.length);
  const cleared=await step('clear',()=>choose(1,2,item('无填充颜色')));
  const plain=await paper(1);note('plain',{plain});assert.equal(plain.fill,'rgba(0, 0, 0, 0)');
  assert.ok(plain.highlight.length);
  assert.deepEqual(cleared[1].runs,original[1].runs);
  const custom=await step('custom',async()=>{
    await choose(1,2,item('其他填充颜色…'));
    const entry=palette+'.word-more-colors input[aria-label="十六进制颜色"]';
    await d.observe(entry);await d.typing('#2FA697');await d.idle();await c.shot('other-color');await d.click(item('确定'));
  });
  for(const i of [1,2])assert.equal(color(custom,i),'#2FA697');
  await reopen();c.passed('UI-T081','UI-T082');
}

export async function spanEdges(c){
  const {d,note,p,select,step,reopen}=await setup(c);
  const menu=async name=>{await d.click(tool('段落边框选项'));await d.click(item(name))};
  const edge=async name=>{await select(1,2);await menu(name)};
  const visual=async i=>d.node(p(i),`(()=>{
    const box=n.getBoundingClientRect(),r=document.createRange();
    r.selectNodeContents(document.createTreeWalker(n,NodeFilter.SHOW_TEXT).nextNode());
    const lines=Array.from(n.querySelectorAll('[data-word-border-edge]'),s=>s.dataset.wordBorderEdge).sort();
    const text=r.getBoundingClientRect();
    return {lines,left:text.left-box.left,top:text.top-box.top};
  })()`);
  const verify=async(label,first,last)=>{
    const a=await visual(1),b=await visual(2);note(label+'-paper',{a,b});
    assert.deepEqual(a.lines,first.sort());assert.deepEqual(b.lines,last.sort());
  };
  await select(1);
  await step('bottom',()=>menu('下框线'));
  await select(1,2);
  await step('last-bottom',()=>d.click(tool('应用段落边框')));
  await verify('last-bottom',[],['bottom']);
  await step('between',()=>edge('内部横框线'));
  await verify('between',['between'],['bottom']);
  await step('reset',()=>edge('无框线'));await verify('reset',[],[]);
  await step('top',()=>edge('上框线'));await verify('top',['top'],[]);
  await step('left',()=>edge('左框线'));await verify('left',['top','left'],['left']);
  await step('right',()=>edge('右框线'));await verify('right',['top','left','right'],['left','right']);
  await step('box',()=>edge('外侧框线'));await verify('box',['top','left','right'],['left','right','bottom']);
  const modal='dialog.word-settings[open] ';
  const details=await step('detailed',async()=>{
    await edge('边框和底纹…');await d.observe(modal+'.word-border-sample');
    const sides=()=>d.node(modal+'.word-border-preview','Array.from(n.querySelectorAll("[data-side][aria-pressed=true]"),b=>b.dataset.side).sort()');
    assert.deepEqual(await sides(),['bottom','left','right','top']);
    await d.click(modal+'[data-side=right]');assert.deepEqual(await sides(),['bottom','left','top']);
    await d.fill('paragraphstyle','double');await d.fill('paragraphwidth','1.5');
    assert.equal(await d.node(modal+'.word-border-sample','n.style.borderLeftStyle'),'double');
    await c.shot('preview');await d.click(modal+'button[type=submit]');
  });
  for(const i of [1,2]){
    const edges=paint(details[i]).borders;
    for(const side of ['bottom','left','top']){
      assert.equal(edges[side].style,'double');assert.equal(edges[side].size,1.5);assert.equal(edges[side].space,2);
    }
  }
  await verify('details',['top','left'],['left','bottom']);
  const box=await visual(1);
  assert.ok(box.left>=2*96/72);
  await reopen();c.passed('UI-T083','UI-T084');
}

export async function marginButtons(c){
  const {d,t,p,note,select,original,step,reopen}=await setup(c);
  const controls=['.word-paragraph-layout-button','.word-paragraph-grip'];
  const depth=(await d.status()).cursor;
  const over=async point=>c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
  const menu=async(label,layout,grip)=>{
    await d.click(tool('编辑标记选项'));await d.observe(item(margins[1]));
    const values=await c.evaluate('Array.from(document.querySelectorAll(".menu [role=menuitemcheckbox]"),n=>[n.ariaLabel,n.ariaChecked])');
    note(label,{values});assert.deepEqual(values,margins.map((name,i)=>[name,String(i?grip:layout)]));
    await c.shot(label);
  };
  const toggle=async i=>{await d.click(item(margins[i]));await d.idle()};
  const verify=async(label,index,visible)=>{
    await over(await c.mousePoint(p(index)));await d.idle();
    const top=await d.node(p(index),'n.getBoundingClientRect().top'),points=[];
    for(const [i,selector] of controls.entries()){
      await c.until(()=>d.node(selector,'!!n && !!n.getClientRects().length==='+visible[i]),selector+' '+visible[i]);
      if(!visible[i])continue;
      const at=await c.mousePoint(selector);
      assert.ok(Math.abs(at.y-top-10)<3);points[i]=at;
      await over(at);
      assert.ok(await d.node(selector,'n.contains(document.elementFromPoint('+at.x+','+at.y+'))'));
    }
    note(label,{top,index,visible,points});await c.shot(label);
    return points;
  };
  const removed=async p=>{
    await over(p);await d.idle();
    assert.equal(await c.evaluate('!!document.elementFromPoint('+p.x+','+p.y+')?.closest(".word-paragraph-overlay")'),false);
  };
  await select(1);
  const [layout,grip]=await verify('both',1,[true,true]);
  await menu('choices',true,true);await toggle(0);
  await verify('only-grip',1,[false,true]);await removed(layout);
  await d.click(controls[1]);await d.observe('.word-paragraph-actions [aria-label="段落布局"]');
  await c.shot('grip-menu');await d.press('Escape','Escape',27);
  await menu('without-layout',false,true);await toggle(1);
  await verify('neither',1,[false,false]);await removed(grip);
  await select(4);await menu('disabled',false,false);await toggle(0);
  await verify('only-layout',4,[true,false]);await d.click(controls[0]);
  await d.observe('.word-layout-grip:not([hidden])');await c.shot('layout');
  await d.click('.word-layout-exit');await d.click(tab('home'));await d.idle();
  await menu('without-grip',true,false);await toggle(1);
  const next=await verify('relocated',4,[true,true]);assert.notDeepEqual(next[1],grip);
  assert.equal((await d.status()).cursor,depth);
  await d.click(controls[1]);
  const after=await step('align',()=>d.click('.word-paragraph-actions [aria-label="居中"]'));
  assert.equal(paint(after[4]).alignment,'center');assert.deepEqual(after[1],original[1]);
  await t.pages('aligned');await select(4);await d.click(tool('编辑标记选项'));await toggle(1);
  await reopen();await d.click('button.document-mode[aria-label="编辑"]');await d.idle();await d.click(tab('home'));
  await select(4);await verify('saved-view',4,[true,false]);await menu('restored',true,false);await toggle(1);
  await verify('restored-both',4,[true,true]);c.passed('UI-H049 H050');
}

export async function tabStopOwner(c){
  const {d,note,select,original,read,step,reopen}=await setup(c);
  const form='.word-stop-editor',button=tool('制表位');
  const ruler=()=>d.node('.office-ruler','n?.hidden');
  const before=await ruler(),depth=(await d.status()).cursor;
  await select(1);
  await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await c.mousePoint(button)});
  const hint='.workbench-hint[role=tooltip]';
  await d.observe(hint);const text=await d.node(hint,'n.textContent');
  note('tooltip',{text,before});assert.ok(text.includes('制表位'));
  await c.shot('hint');await d.click(button);await d.observe(form);
  await c.shot('form');await d.press('Escape','Escape',27);await d.idle();
  assert.equal(await ruler(),before);assert.equal((await d.status()).cursor,depth);
  assert.deepEqual(await read(),original);
  const after=await step('tab-stops',async()=>{
    await d.click(button);await d.observe(form);
    for(const [name,value] of [['制表位位置（pt）',144],['制表位对齐','left'],['前导符','dot']])
      await d.change(form+' [aria-label="'+name+'"]',value);
    await c.shot('draft');await d.click(form+' [type=submit]');
  });
  assert.ok(paint(after[1]).tabStops.some(t=>t.position===144&&t.alignment==='left'&&t.leader==='dot'));
  assert.equal(await ruler(),before);await reopen();c.passed('UI-T074');
}
