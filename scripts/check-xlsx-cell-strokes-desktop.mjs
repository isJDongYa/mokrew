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
import {homeTools,homeFixtures} from './check-xlsx-home-tools-desktop.mjs';
export const strokeFixtures=homeFixtures;
const format='.sheet-cell-format[open]';
const page=id=>'#sheet-cell-format-pane-'+id;
const tab=id=>format+' [data-format-tab='+id+']';
const ok=format+' button[type=submit]:not(:disabled)';
const setField=(ui,evaluate)=>(selector,value)=>evaluate('(()=>{const n='+ui(selector)+';n.focus();n.value='+JSON.stringify(value)+
  ';n.dispatchEvent(new Event("input",{bubbles:true}));n.dispatchEvent(new Event("change",{bubbles:true}))})()');
export async function checkCellStrokes(ctx){
  const {status,read,select,esc,click,menu,tool,wait,gone,ui,evaluate,roundtrip,finish,shot,prove,field,value}=await homeTools(ctx,'cell-strokes');
  const set=setField(ui,evaluate);
  const border=page('border');
  const more=async()=>{
    await click(tool('边框预设'));await click(menu('其他边框…'));
    await wait(tab('border')+'[aria-selected=true]');await wait(border+' [aria-busy=false]');
  };
  const titles=async selector=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector)+'),n=>n.getAttribute("aria-label"))');
  await select('H5:I6');
  const before=(await status()).revision;
  await more();
  const tabs=await titles(format+' [role=tab]');
  assert.deepEqual(tabs,['数字','对齐','字体','边框','图案','保护']);
  const matrix=await titles(border+' .sheet-line-grid button');
  assert.equal(matrix.length,14);
  const presets=await titles(border+' .sheet-border-actions button');
  assert.deepEqual(presets,['无','外边框','内部']);
  const choose=async(line,kind,color)=>{
    await click(border+' button[data-line="'+line+'"]');
    await wait(border+' button[data-line="'+line+'"][aria-pressed=true]');
    assert.equal(await value(border+' select'),line);
    await set(border+' input[type=color]',color);
    await click(border+' button[data-preset='+kind+']');
  };
  const fg='#046730',bg='#fab810';
  const fill=page('fill');
  const ink=fill+' [aria-label="填充颜色"]',pattern=fill+' [aria-label="图案颜色"]';
  const grid=async()=>{
    await click(tab('fill'));await set(fill+' select','lightGrid');await wait(pattern+':enabled');
    await set(ink,bg);await set(pattern,fg);
    const style=await evaluate('(()=>{const n='+ui(fill+' .sheet-font-preview')+';return [n.style.backgroundImage,n.style.backgroundColor]})()');
    assert.match(style[0],/rgb\(4, 103, 48\).*gradient/);assert.equal(style[1],'rgb(250, 184, 16)');
    await shot('grid-colors');
  };
  const apply=async()=>{
    await choose('double','outside','#305090');await choose('dashed','inside','#c41211');
    await shot('style-strokes');
    await grid();await click(tab('protection'));await click(tab('font'));await click(tab('fill'));
    assert.equal(await value(ink),bg);assert.equal(await value(pattern),fg);
    await click(tab('border'));
    const color=side=>evaluate(ui(border+' .sheet-border-diagram [data-edge='+side+']')+'.style.getPropertyValue("--rule")');
    assert.match(await color('top'),/double #305090/);assert.match(await color('vertical'),/dashed #c41211/);
  };
  await apply();await esc();await gone(format);
  assert.equal((await status()).revision,before);
  assert.ok(['H5','H5:I6'].includes(await value(field)));
  const stroke=async()=>{const cell=await read();return JSON.stringify(['H5','H6','I5','I6'].map(k=>{
    const s=cell[k]?.style??{};return [s.borderLeft,s.borderRight,s.borderTop,s.borderBottom,s.backgroundColor,s.backgroundImage];
  }))};
  const original=await stroke();
  await more();await apply();await click(ok);await gone(format);
  await ctx.until(async()=>{const v=await stroke();return v!==original?v:null},'apply edges');
  const after=await stroke();
  const painted=JSON.parse(after);
  assert.match(after,/double/i);assert.match(after,/dashed/i);assert.match(after,/fab810/i);
  await roundtrip(original,after,stroke);
  await prove('U-B37',{presets,matrix,painted});
  await prove('U-C31',{tabs,fg,bg,painted});
  await prove('U-C32',{before,afterCancel:before,painted});
  await finish(async native=>{
    assert.equal(await stroke(),after);
    const p=native.cellPresentations.get('H5').resolvedStyle;
    assert.equal(p.fill.pattern,'lightGrid');assert.equal(p.fill.foreground.rgb,'FF046730');assert.equal(p.fill.background.rgb,'FFFAB810');
    assert.equal(p.border.top.style,'double');
    return {border:p.border,fill:p.fill};
  });
}
export async function checkCellAngle(ctx){
  const {read,select,esc,click,tool,menu,wait,gone,ui,evaluate,roundtrip,finish,shot,prove,until,status}=await homeTools(ctx,'cell-angle');
  const combo=page('alignment'),entry=combo+' .sheet-angle input[type=number]',stacked=combo+' .sheet-angle input[type=checkbox]';
  const set=setField(ui,evaluate);
  const rotate=async()=>{await click(tool('文字方向'));await click(menu('设置文字方向…'));await wait(tab('alignment')+'[aria-selected=true]')};
  const angle=async()=>(await read()).C5.style.textRotation??0;
  await select('C5');const original=await angle();
  const base=(await status()).revision;
  await rotate();await click(stacked);await wait(entry+':disabled');await esc();await gone(format);
  assert.equal((await status()).revision,base);
  const steps=[];
  for(const [input,storage] of [[45,45],[-45,135],['stacked',255],[0,0],[-30,120]]){
    const before=await angle();
    await rotate();
    if(input==='stacked')await click(stacked);
    else {if(before===255)await click(stacked);await set(entry,String(input))}
    const preview=await evaluate('(()=>{const n='+ui(combo+' .sheet-angle-dial span')+';return [n.style.writingMode,n.style.transform]})()');
    if(input==='stacked')assert.equal(preview[0],'vertical-rl');
    else assert.equal(preview[1],'rotate('+(-input)+'deg)');
    await shot('angle-'+input);await click(ok);await gone(format);
    await roundtrip(before,storage,angle);
    steps.push({input,storage,preview});
  }
  await prove('U-C09',{original,steps});
  await finish(async native=>{
    assert.equal(await angle(),120);
    assert.equal(native.cellPresentations.get('C5').resolvedStyle.alignment.textRotation,120);
    return {angle:await angle(),value:(await read()).C5.value};
  });
}
export async function checkLinePen(ctx){
  const {read,select,esc,click,tool,menu,wait,gone,ui,evaluate,roundtrip,finish,shot,prove,grid,call,status}=await homeTools(ctx,'line-pen');
  const panel='[role=menu]';
  const open=async name=>{
    await click(tool('边框预设'));await click(menu(name));
    return evaluate('Array.from(Array.from(document.querySelectorAll("[role=menu]")).at(-1).querySelectorAll("button"),b=>b.ariaLabel)');
  };
  const armed=grid+'[data-border-tool=frame]';
  await select('H5');const start=(await status()).revision;
  const labels=await open('线条颜色');
  assert.deepEqual(labels.filter(t=>!t.startsWith('#')),['自动','主题颜色','标准色','其他颜色…']);
  const startStandard=labels.indexOf('标准色'),theme=labels.slice(2,startStandard),standard=labels.slice(startStandard+1,-1);
  assert.equal(theme.length,60);assert.equal(standard.length,10);
  await shot('line-colors');
  await click(menu('自动'));await wait(armed);await esc();await gone(armed);
  await open('线条颜色');await click(menu(theme[6]));await wait(armed);await esc();await gone(armed);
  await open('线条颜色');await click(menu('#FF0000'));await wait(armed);await esc();await gone(armed);
  const styles=await open('线条样式');
  assert.equal(styles.length,13);
  const paths=await evaluate('Array.from(document.querySelectorAll("[role=menu] .sheet-line-sample svg path"),p=>[p.getAttribute("stroke-width"),p.getAttribute("stroke-dasharray"),p.getAttribute("d")])');
  assert.equal(new Set(paths.map(p=>JSON.stringify(p))).size,styles.length);
  await shot('line-styles');await click(menu('双线'));await wait(armed);
  assert.equal((await status()).revision,start);
  const point=ref=>evaluate('(()=>{const b='+ui(grid+' td[data-cell='+ref+']')+'.getBoundingClientRect();return{x:b.left+b.width/2,y:b.top+2}})()');
  const stroke=async()=>{const c=await read();return JSON.stringify(['H5','I5','J5'].map(k=>c[k]?.style?.borderTop??''))};
  const original=await stroke();
  const event=async(type,ref,buttons)=>call('Input.dispatchMouseEvent',{type,...await point(ref),buttons,button:type==='mouseMoved'?'none':'left',clickCount:1});
  await event('mousePressed','H5',1);await event('mouseMoved','J5',1);await wait('.worksheet-border-trace');await shot('trace');
  await event('mouseReleased','J5',0);
  await ctx.until(async()=>await stroke()!==original,'write border');
  if(await evaluate('!!'+ui(armed)))await esc();
  const painted=await stroke();assert.deepEqual(JSON.parse(painted),Array(3).fill('3px double #FF0000'));
  await roundtrip(original,painted,stroke);
  await prove('U-B41',{theme,standard,styles,painted});
  await finish(async native=>{
    assert.equal(await stroke(),painted);
    for(const k of ['H5','I5','J5']){
      const top=native.cellPresentations.get(k).resolvedStyle.border.top;
      assert.equal(top.style,'double');assert.equal(top.color.rgb,'FFFF0000');
    }
    return {painted};
  });
}

export async function checkClearMenu(ctx){
  const {read,select,esc,click,tool,menu,wait,gone,ui,evaluate,roundtrip,finish,shot,prove,status,frame}=await homeTools(ctx,'clear-menu');
  await select('C5');
  const initial=await read(),cell=async()=>(await read()).C5?.value??'';
  const expected=['清除全部','清除格式','清除内容','清除数据(保留公式)','清除公式(仅保留值)','清除重复值','清除错误值',
    '清除数据验证','清除批注','选择性清除','清除特殊字符','清除部分文本','删除图片及文本框'];
  const layouts=[];
  for(const width of [1820,886]){
    await ctx.resize(width,888);await frame();await frame();
    const open=async()=>{
      await wait(tool('清除'));
      const loc=await evaluate('(()=>{const b='+ui(tool('清除'))+';return [b.closest(".office-tool-group").dataset.officeGroupKey,b.getBoundingClientRect().width,!!b.closest("[inert]")]})()');
      assert.equal(loc[0],'font');
      if(loc[2]){
        await click('.office-group-slot[data-office-group-key=font] > .office-group-trigger');
        await click('.office-group-popup button[aria-label="清除"]');
      }else await click(tool('清除'));
      await wait(menu('清除内容'));
      return loc;
    };
    const at=(await status()).revision;
    const loc=await open();
    const items=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),b=>b.ariaLabel)');
    assert.deepEqual(items,expected);
    await shot('clear-'+width);
    const submenus=[];
    for(const key of ['清除重复值','选择性清除','清除特殊字符','清除部分文本']){
      if(submenus.length)await open();
      await click(menu(key));
      const leaf=await evaluate('Array.from(Array.from(document.querySelectorAll("[role=menu]")).at(-1).querySelectorAll("button"),n=>n.ariaLabel)');
      assert.ok(leaf.length>=2&&!leaf.includes('清除内容'));
      submenus.push([key,leaf]);await esc();await esc();
    }
    assert.equal((await status()).revision,at);
    layouts.push({width,loc,items,submenus});
    await open();await click(menu('清除内容'));
    await roundtrip(initial.C5.value,'',cell);
    if(width===1820){await click('.office-quick-actions button[aria-label="撤销"]');await ctx.until(async()=>await cell()===initial.C5.value,'restore for narrow layout');await frame();await frame()}
  }
  await prove('U-B42',{layouts});
  await finish(async()=>{
    assert.equal(await cell(),'');const saved=await read();
    assert.deepEqual(saved.B5,initial.B5);assert.deepEqual(saved.D5,initial.D5);
    return {value:await cell(),adjacent:[saved.B5.value,saved.D5.value]};
  });
}
