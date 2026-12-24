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
import {book,open,ribbon,q} from './check-docx-story-paper-desktop.mjs';
export {book};
const font=ribbon+' input[aria-label="字体"]',menu='.word-font-picker';
const query=menu+' input[aria-label="筛选字体"]';
const list=menu+' .word-font-combo-options';
const button=name=>menu+' button[aria-label="'+name+'"]';
const option=name=>list+' [role=option][aria-label="'+name+'"]';
const absent=['Local Missing Serif 1216','Local Missing Sans 1216'];
function variant(xml){
  const paragraph=(face,text)=>'<w:p><w:r><w:rPr><w:rFonts w:ascii="'+face+'" w:hAnsi="'+face+
    '" w:eastAsia="'+face+'" w:cs="'+face+'"/></w:rPr><w:t>'+text+'</w:t></w:r></w:p>';
  return xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,'<w:body>'+paragraph(absent[0],'Missing alpha')+
    paragraph(absent[1],'Missing beta')+paragraph(absent[0],'Missing again')+paragraph('Arial','Separate line')+'</w:body>');
}
async function setup(context,name,prepare){
  const test=await open(context,book[0],name,prepare);
  const {click,d,idle}=test,{evaluate}=context;
  const get=(s,prop)=>evaluate('document.querySelector('+q(s)+')?.'+prop);
  const press=async (key,code)=>{await d.press(key,key,code);await idle()};
  const close=async()=>{
    await press('Escape',27);
    await context.until(()=>evaluate('!document.querySelector('+q(menu)+')'),'dismiss font pane');
  };
  const enter=async()=>{
    await idle();await click(font);await d.observe(list+'[data-word-font-ready]');await idle();
    assert.ok(await get(query,'matches(":focus")'));
  };
  const read=()=>evaluate('('+((menu,list,query)=>{
    const root=document.querySelector(menu),box=document.querySelector(list),edit=document.querySelector(query);
    const options=[...box.querySelectorAll('[role=option]')];
    const active=options.find(n=>n.id===edit.getAttribute('aria-activedescendant'));
    const selected=options.filter(n=>n.ariaSelected==='true').map(n=>n.ariaLabel);
    const current=active?.getBoundingClientRect(),area=box.getBoundingClientRect();
    return {query:edit.value,active:active?.ariaLabel,selection:selected,top:box.scrollTop,
      current:!!current&&current.top>=area.top-1&&current.bottom<=area.bottom+1,groups:[...box.querySelectorAll('.word-font-section')].map(n=>n.textContent),
      names:options.map(n=>n.ariaLabel),help:!root.querySelector('.word-font-help').hidden,
      missing:root.querySelector('summary')?.textContent,filters:[...root.querySelectorAll('.word-font-filters [aria-pressed=true]')].map(n=>n.textContent)};
  }).toString()+')('+[menu,list,query].map(s=>q(s)).join(',')+')');
  const type=async s=>{await d.typing(s);await idle();return read()};
  return {...test,get,press,close,enter,read,type};
}

export async function missing(context){
  const {evaluate,call,mousePoint,shot,passed,until}=context;
  const {d,get,word,click,enter,close,read,log,edit,round,save,idle}=await setup(context,'font-missing',variant);
  const p=d.line('E0000000'),orig=word.blocks[0];
  const initial=await d.status();
  await d.select(p,p,0,4,true);await enter();
  let first=await read();
  assert.equal(first.missing,'文档中缺失 2 个字体');
  assert.deepEqual(first.selection,[absent[0]]);
  await click(menu+' summary');
  const warnings=await evaluate('Array.from(document.querySelectorAll(".word-font-missing div"),n=>n.textContent)');
  assert.equal(warnings.length,2);
  for(const name of absent)assert.ok(warnings.some(w=>w.startsWith(name+' → ')&&w.length>name.length+3));
  await shot('font-substitutions');await click(menu+' summary');
  const point=await mousePoint(list);
  const scroll=async n=>{
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
    await call('Input.dispatchMouseEvent',{type:'mouseWheel',...point,deltaX:0,deltaY:n});
    await idle();
  };
  await scroll(528);await until(async()=>(await read()).top>0,'scroll down font list');
  const before=await read();
  await click(button('本机可用'));
  const local=await read();log('filtered',{filters:local.filters,selection:local.selection,first:local.names.slice(0,5)});await shot('font-filtered');
  assert.ok(local.filters.includes('本机可用'));assert.deepEqual(local.selection,[]);
  for(const name of absent)assert.ok(!local.names.includes(name));
  assert.ok(local.names.includes('Arial'));
  await shot('font-local');
  await click(button('全部'));const after=await read();
  assert.equal(after.top,before.top);assert.deepEqual(after.selection,first.selection);
  for(const name of absent)assert.ok(after.names.includes(name));
  log('missing and local',{warnings,all:first.names.length,local:local.names.length,scroll:[before.top,after.top],selection:after.selection});
  await close();
  assert.equal((await d.status()).revision,initial.revision);
  assert.deepEqual((await d.word()).blocks,word.blocks);
  assert.equal(await evaluate('getSelection().toString()'),orig.text.slice(0,4));
  await enter();
  const target='Verdana';
  const start=(await read()).top;
  await scroll(12000);
  await until(async()=>(await read()).top>start,'wheel scroll reaches local font rows before centering Verdana');
  await idle();
  assert.ok((await read()).names.includes(target));
  await evaluate('document.querySelector('+q(option(target))+').scrollIntoView({block:"center"})');await idle();
  const aim=await mousePoint(option(target));
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...aim});
  await idle();
  const hit=await evaluate('document.elementFromPoint('+aim.x+','+aim.y+')?.closest("button")?.ariaLabel');
  log('hover',{aim,hit});assert.equal(hit,target);
  const sample=await get(menu+' .word-font-combo-preview','style.fontFamily');
  assert.ok(sample.includes(target));assert.ok((await read()).top>0);
  await shot('font-verdana');
  await edit(()=>click(option(target)));
  const check=async(stage,index)=>{
    const w=await d.word();
    assert.deepEqual(w.blocks.slice(1),word.blocks.slice(1));assert.deepEqual(w.fonts,word.fonts);
    if(!index)assert.deepEqual(w.blocks[0],orig);
    else {
      const [head,tail]=w.blocks[0].runs;assert.equal(head.text,orig.text.slice(0,4));
      assert.equal(head.fontFamily,target);assert.equal(tail.fontFamily,absent[0]);
      assert.equal(tail.text,orig.text.slice(4));
    }
    log(stage,{index,sample,runs:w.blocks[0].runs.map(r=>[r.text,r.fontReferences])});
  };
  await check('actual choice',1);await round(check);
  await d.select(p,p,0,4,true);await enter();const again=await read();
  assert.deepEqual(again.selection,[target]);assert.ok(again.current);
  assert.equal(await get(font,'value'),target);assert.equal(again.missing,first.missing);
  log('reopen menu',{selected:again.selection,visible:again.current,missing:again.missing});
  await shot('font-verdana-current');await close();
  const {changed}=await save();assert.deepEqual(changed,['word/document.xml']);
  await check('cold',1);await shot('font-saved-missing');
  passed('UI-H113','UI-H117','UI-H118');
}
export async function picker(context){
  const {shot,evaluate,passed}=context;
  const {d,word,press,click,enter,close,read,type,log,edit,round,save,idle}=await setup(context,'font-picker');
  const p=d.line('E0000001'),orig=word.blocks[1];
  const initial=await d.status();
  const cancel=async()=>{
    await close();assert.equal((await d.status()).revision,initial.revision);
    assert.deepEqual((await d.word()).blocks[1],orig);
  };
  await d.clickGlyph(p,4);await idle();
  const cursor=await d.cursor();
  assert.equal(cursor.id,orig.id);
  for(const [s,target] of [['wryh','微软雅黑'],['weiruanyahei','微软雅黑'],['arial','Arial']]){
    await enter();
    const result=await type(s);
    assert.ok(result.names.includes(target),s);
    assert.equal(result.active,target);
    log(s,{...result,cursor});await shot('font-search-'+s);
    await cancel();
    assert.deepEqual(await d.cursor(),cursor);
  }
  const range=await d.select(p,p,1,5,true);
  assert.equal(range,orig.text.slice(1,5));
  await enter();const start=await read();
  assert.ok(start.filters.includes('全部'));
  assert.equal(start.names.length,new Set(start.names.map(n=>n.toLowerCase().normalize('NFKC'))).size);
  log('original missing',{warnings:await evaluate('Array.from(document.querySelectorAll(".word-font-missing div"),n=>n.textContent)')});
  await click(button('字体帮助'));assert.ok((await read()).help);
  await shot('font-help');
  await click(button('字体帮助'));assert.ok(!(await read()).help);
  await cancel();
  assert.equal(await evaluate('getSelection().toString()'),range);
  await enter();
  const first=await type('Arial');
  assert.equal(first.active,'Arial');assert.ok(first.names.length>1);
  await press('ArrowDown',40);const down=await read();assert.notEqual(down.active,'Arial');
  await press('ArrowUp',38);assert.equal((await read()).active,'Arial');
  log('arrows',{first,down,up:await read()});
  await click(button('置顶'));await cancel();
  await enter();const pin=await read();
  assert.equal(pin.names[0],'Arial');assert.equal(pin.groups[0],'置顶字体');
  assert.equal(pin.names.filter(n=>n==='Arial').length,1);
  assert.deepEqual(pin.selection,start.selection);
  await shot('font-pinned');log('pin',{names:pin.names.slice(0,4),selection:pin.selection});
  await type('Arial');await click(button('取消置顶'));await cancel();
  await enter();assert.ok(!(await read()).groups.includes('置顶字体'));
  await type('wryh');await edit(()=>press('Enter',13));
  const at=async (stage,index)=>{
    const current=(await d.word()).blocks[1];
    if(!index)assert.deepEqual(current,orig);
    else {
      const runs=current.runs.flatMap(r=>r.text.split('').map(()=>r));
      assert.equal(current.text,orig.text);
      for(let i=0;i<runs.length;i++){
        if(i>=1&&i<5)assert.equal(runs[i].eastAsiaFont,'微软雅黑');
        else assert.equal(runs[i].eastAsiaFont,orig.runs[0].eastAsiaFont);
      }
    }
    log(stage,{index,runs:current.runs.map(r=>[r.text,r.fontReferences])});
  };
  await at('accepted',1);await round(at);
  await d.select(p,p,1,5,true);await enter();
  assert.deepEqual((await read()).selection,['微软雅黑']);
  await close();
  const {changed}=await save();
  assert.deepEqual(changed,['word/document.xml']);await at('cold',1);
  await shot('font-search-saved');passed('UI-H110','UI-H114','UI-H120');
}

export async function faces(context){
  const {shot,evaluate,passed}=context;
  const {d,word,click,enter,log,edit,round,save,idle,type,get}=await setup(context,'font-faces',
    xml=>variant(xml).replace('Separate line','示例 ABC，123 完成'));
  const p=d.line('E0000003'),orig=word.blocks[3];
  const slice=orig.text.slice(1,10);
  assert.equal(await d.select(p,p,1,10,true),slice);
  await enter();await type('arial');
  const show=button('展开字族 Arial');
  await click(show);await d.observe(show+'[aria-expanded="true"]');
  const variants=await evaluate('Array.from(document.querySelectorAll(".word-font-variants:not([hidden]) button"),n=>[n.ariaLabel,n.style.fontWeight,n.style.fontStyle])');
  assert.deepEqual(variants,[['Arial · 常规体','400','normal'],['Arial · 斜体','400','italic'],
    ['Arial · 粗体','700','normal'],['Arial · 粗斜体','700','italic']]);
  await shot('font-family-expanded');
  log('local faces',{slice,variants});
  await click(show);await d.observe(show+'[aria-expanded="false"]');
  assert.equal((await d.status()).cursor,0);
  await click(show);
  await edit(()=>click(button('Arial · 粗斜体')));
  const check=async (stage,n)=>{
    const w=await d.word(),r=w.blocks[3].runs;
    assert.equal(w.blocks[3].text,orig.text);
    assert.deepEqual(w.blocks.slice(0,3),word.blocks.slice(0,3));
    if(!n)assert.deepEqual(w.blocks[3],orig);
    else {
      assert.equal(r.length,3);
      const [a,b,c]=r;
      assert.equal(b.text,slice);assert.ok(b.bold&&b.italic);
      assert.equal(b.fontFamily,'Arial');assert.equal(b.eastAsiaFont,'Arial');
      for(const outer of [a,c]){assert.ok(!outer.bold&&!outer.italic);assert.deepEqual(outer.fontReferences,orig.runs[0].fontReferences)}
    }
    log(stage,{n,runs:r.map(v=>[v.text,v.fontReferences,v.bold,v.italic])});
  };
  await check('applied',1);await round(check);await idle();
  assert.equal(await d.select(p,p,1,10,true),slice);await idle();
  assert.equal(await get(font,'value'),'Arial');
  for(const label of ['加粗','斜体'])await d.observe(ribbon+' button[aria-label="'+label+'"][aria-pressed="true"]');
  const painted=await evaluate('('+(selector=>{
    const walker=document.createTreeWalker(document.querySelector(selector),NodeFilter.SHOW_TEXT),result=[];
    while(walker.nextNode()){
      const n=walker.currentNode,css=getComputedStyle(n.parentElement);
      if(n.parentElement.closest('[aria-hidden=true],[contenteditable=false]'))continue;
      result.push(...n.data.split('').map(c=>[c,css.fontWeight,css.fontStyle,css.fontFamily]));
    }
    return result;
  }).toString()+')('+q(p)+')');
  assert.equal(painted.map(r=>r[0]).join(''),orig.text);
  for(const [,weight,style,family] of painted.slice(1,10)){
    assert.ok(Number(weight)>=600);assert.equal(style,'italic');assert.match(family,/Arial/u);
  }
  log('painted',{painted});
  await shot('font-faces-applied');
  const {changed}=await save();assert.deepEqual(changed,['word/document.xml']);
  await check('cold',1);await shot('font-faces-saved');passed('UI-H119');
}
