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
import {homeFixtures,homeTools} from './check-xlsx-home-tools-desktop.mjs';

export const cellPaintFixtures=homeFixtures;
export async function checkCellPaint(ctx) {
  const {read,status,select,esc,type,click,wait,gone,text,tool,menu,button,grid,prove,roundtrip,finish,ui,until,evaluate,shot}=await homeTools(ctx,'cell-paint');
  await select('C5');
  const original=await read();
  const cell=async()=>(await read()).C5.style;
  const line=async()=>(await cell()).underlineStyle??'none';
  const series=[['下划线','single'],['双下划线','double'],['会计用双下划线','doubleAccounting']];
  const strokes=[];
  for (const [label,id] of series) {
    const previous=await line();
    await click(tool('下划线样式'));
    const choices=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),item=>item.getAttribute("aria-label"))');
    assert.deepEqual(choices,series.map(pair=>pair[0]));
    await click(menu(label));
    await roundtrip(previous,id,line);
    await until(()=>evaluate(ui(tool('下划线'))+'.dataset.underline==='+JSON.stringify(id)),'remember '+id);
    await until(()=>evaluate(ui(tool('下划线'))+'.getAttribute("aria-pressed")==="true"'),'show pressed '+id);
    const painted=await evaluate(`(()=>{
      const td=${ui(grid+' td[data-cell=C5]')};
      const line=td.querySelector('.worksheet-accounting-underline');
      const block=td.querySelector('.worksheet-cell-text');
      return {text:getComputedStyle(block).textDecorationStyle,style:getComputedStyle(block).textDecorationLine,
        cell:td.getBoundingClientRect().width,ink:block.getBoundingClientRect().width,rule:line?.getBoundingClientRect().width||0,
        pen:line?getComputedStyle(line).borderBottomStyle:''};
    })()`);
    strokes.push({id,...painted});
    console.log(id,painted);
    if(id==='doubleAccounting'){
      assert.equal(painted.pen,'double');
      assert.ok(painted.rule>painted.ink && painted.rule<painted.cell);
      await shot('accounting');
    }else{
      assert.equal(painted.text,id==='double'?'double':'solid');
      assert.match(painted.style,/underline/);assert.equal(painted.rule,0);
    }
    await click(tool('下划线'));await until(async()=>await line()==='none','remove '+id);
    await until(()=>evaluate(ui(tool('下划线'))+'.getAttribute("aria-pressed")==="false"'),'show unpressed '+id);
    await click(tool('下划线'));await until(async()=>await line()===id,'repeat '+id);
    await until(()=>evaluate(ui(tool('下划线'))+'.getAttribute("aria-pressed")==="true"'),'show repeated '+id);
  }
  await prove('U-B27',{strokes});
  const popup='.sheet-color-palette';
  const group=popup+' [aria-label="工作簿主题"]';
  const chip=name=>popup+' [data-color-choice="'+name+'"]';
  const theme=async label=>{
    await click(tool(label));
    await wait(group);
    const arrangement=await evaluate(`(()=>{
      const group=${ui(group)};
      const chips=Array.from(group.querySelectorAll('[data-color-choice]'));
      return {count:chips.length,cols:new Set(chips.map(c=>c.getBoundingClientRect().left)).size,
        rows:new Set(chips.map(c=>c.getBoundingClientRect().top)).size,keys:chips.map(c=>c.dataset.colorChoice),
        standard:group.parentElement.querySelectorAll('[aria-label="标准色"] [data-color-choice]').length,
        first:group.parentElement.querySelector('[data-color-choice]').dataset.colorChoice};
    })()`);
    assert.deepEqual([arrangement.count,arrangement.cols,arrangement.rows,arrangement.standard],[60,10,6,10]);
    for(let i=0;i<60;i++)assert.equal(arrangement.keys[i].split(':')[1],String(i%10));
    return arrangement;
  };
  const keyOf=source=>!source?'none':source.kind==='theme'?'theme:'+source.index+(source.tint?':'+source.tint:'')
    :source.kind==='auto'?'auto':'rgb:'+source.rgb;
  const fill=async()=>keyOf((await cell()).fillColorSource),font=async()=>keyOf((await cell()).fontColorSource);
  const fillLabel='填充颜色',fontLabel='字体颜色';
  const choose=async(label,get,key)=>{
    const previous=await get();
    await click(chip(key));
    console.log('apply',key,await get(),JSON.stringify((await cell()).fillColorSource),await evaluate(ui('#notice')+'?.textContent'));
    await roundtrip(previous,key,get);
    await until(()=>evaluate(ui(tool('字体'))+'.textContent.trim()==="Arial"'),'C5 toolbar reflects the active style');
    await theme(label);
    console.log('palette',key,await evaluate(ui('.worksheet-formula-editing > input:first-child')+'.value'),await evaluate('Array.from(document.querySelectorAll("[data-color-choice][aria-pressed=true]"),n=>n.dataset.colorChoice)'));
    assert.equal(await evaluate(ui(chip(key))+'.getAttribute("aria-pressed")'),'true');
    assert.equal(await evaluate(ui(tool('应用上次'+label))+'.dataset.swatch'),key);
  };
  const paint=await theme(fillLabel);
  assert.equal(paint.first,'none');
  await shot('cell-fill');
  for (const key of ['theme:5',paint.keys[26],'rgb:FFFF0000','none'])await choose(fillLabel,fill,key);
  await esc();await gone(popup);
  await prove('U-B31',{paint});
  const colors=await theme(fontLabel);
  assert.equal(colors.first,'auto');
  if(await font()!=='auto')await choose(fontLabel,font,'auto');
  await choose(fontLabel,font,'theme:1');
  assert.equal(await evaluate(ui(chip('auto'))+'.getAttribute("aria-pressed")'),'false');
  await choose(fontLabel,font,'auto');
  await shot('cell-font-auto');await esc();
  await prove('U-B32',{colors,black:'theme:1',final:await font()});
  const custom=[];
  for(const [label,get,code] of [[fillLabel,fill,'#AABBCC'],[fontLabel,font,'#5C364F']]){
    const dlg='.sheet-color-dialog';
    const previous=await get(), rev=(await status()).revision;
    await theme(label);
    const open=async()=>{await click(popup+' '+button('其他颜色…'));await wait(dlg+' input');await type(code)};
    await open();
    await shot('color-custom-'+code.slice(1));
    await click(dlg+' '+button('取消'));await gone(dlg);
    assert.equal(await get(),previous);assert.equal((await status()).revision,rev);
    await open();await click(dlg+' '+button('确定'));await gone(dlg);await gone(popup);
    const color='rgb:FF'+code.slice(1);
    await roundtrip(previous,color,get);
    await until(()=>evaluate(ui(tool(label))+'.style.getPropertyValue("--office-swatch").toUpperCase()==='+JSON.stringify(code)),'reflect custom color '+code);
    await theme(label);
    await wait(popup+' [aria-label="最近使用的颜色"] [data-color-choice="'+color+'"][aria-pressed=true]');
    await esc();
    await select('C6');
    const c6=async()=>keyOf((await read()).C6.style[label===fillLabel?'fillColorSource':'fontColorSource']);
    const prior=await c6();
    await click(tool('应用上次'+label));await roundtrip(prior,color,c6);
    await select('C5');
    custom.push({label,previous,color,rev});
  }
  await prove('U-B33',{custom});
  await finish(async native=>{
    const result={};
    for(const ref of ['C5','C6']){
      const style=native.cellPresentations.get(ref).resolvedStyle;
      assert.equal(style.fill.foreground.rgb,'FFAABBCC');
      assert.equal(style.font.color.rgb,'FF5C364F');
      if(ref==='C5')assert.equal(style.font.underline,'doubleAccounting');
      const after=await read();
      assert.equal(after[ref].value,original[ref].value);
      result[ref]={fill:style.fill.foreground.rgb,color:style.font.color.rgb,underline:style.font.underline};
    }
    return result;
  });
}
