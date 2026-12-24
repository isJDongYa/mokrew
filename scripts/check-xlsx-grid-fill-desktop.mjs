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
import {homeTools,homeFixtures as fillFixtures} from './check-xlsx-home-tools-desktop.mjs';
export {fillFixtures};
export async function checkVisibleClipboard(ctx){
  const t=await homeTools(ctx,'visible-clipboard');
  // Keep the Chromium clipboard items in this disposable renderer.
  await t.evaluate(`(()=>{let items=[];Object.defineProperty(navigator,'clipboard',{configurable:true,value:{
    read:async()=>items,write:async next=>{items=next},
    writeText:async text=>{items=[new ClipboardItem({'text/plain':new Blob([text],{type:'text/plain'})})]},
    readText:async()=>items.length?(await items[0].getType('text/plain')).text():''
  }})})()`);
  console.log('ClipboardItem storage scoped to the test renderer');
  const {select,field,grid,click,wait,tool,menu,preview,roundtrip,ui,evaluate,read,shot,painted,until,value,button,finish,prove}=t;
  const hidden=async()=>!!(await preview('workbench')).workbook.sheets[0].layout.rows.find(r=>r.row===5)?.hidden;
  const pane='.sheet-find-dialog[open]';
  await select('C5');await click(tool('行和列'));await click(menu('隐藏与取消隐藏'));await click(menu('隐藏行'));
  await roundtrip(false,true,hidden);
  await select('C4:C7');await click(tool('查找与选择'));await click(menu('定位'));
  await click(pane+' input[aria-label="可见单元格"]');await shot('visible-conditions');await click(pane+' '+button('定位'));
  await until(async()=>await value(field)==='C4','visible active address');
  const scope=await evaluate(ui(field)+'.getAttribute("aria-description")');
  const selected=await evaluate('Array.from('+ui(grid)+'.querySelectorAll("td[data-cell][aria-selected=true]"),n=>[n.dataset.cell,n.dataset.rangeEdges])');
  console.log('visible',JSON.stringify({scope,selected}));
  assert.equal(scope,'C4,C6:C7');assert.deepEqual(selected.map(r=>r[0]),['C4','C6','C7']);
  assert.match(selected[0][1],/bottom/);assert.match(selected[1][1],/top/);
  await shot('visible-selection');
  const copy=async (expected,visible=false)=>{
    await click(tool('复制选区'));
    if(!visible)await wait(grid+' .worksheet-copy-outline[data-sheet-copy=copy]');
    await until(async()=>await evaluate('navigator.clipboard.readText()')===expected,'copy the selected rows');
    const text=await evaluate('navigator.clipboard.readText()');
    console.log('copy',JSON.stringify(text));
    assert.equal(text,expected);
  };
  await copy('17\n18.2\n18.8',true);
  const rows=async(...refs)=>{
    const cells=await read();return refs.map(ref=>String(cells[ref]?.value??'')).join('|');
  };
  const destination=()=>rows('J4','J6','C4','C6','C7');
  const blank=await destination();
  const paste=async ref=>{
    const before=await t.status();
    await select(ref);await click(tool('粘贴'));
    await until(async()=>await t.shown('.sheet-paste-extent')||(await t.status()).cursor>before.cursor,'paste dialog or result');
    if(await t.shown('.sheet-paste-extent')){
      await shot('hidden-paste-confirm');await click('.sheet-paste-extent '+button('确认'));
    }
    await until(async()=>(await t.status()).cursor===before.cursor+1,'accept paste');
    await painted();
  };
  await paste('J4');console.log('pasted',await destination());
  await roundtrip(blank,'17|18.8|17|18.2|18.8',destination);assert.ok(await hidden());
  await shot('visible-paste');
  await prove('U-O15',{scope,selected,active:'C4'});
  await prove('U-O16',{source:'17,18.2,18.8',cells:await destination(),hidden:await hidden()});
  await select('B6:C7');await copy('Tide Beacon\t18.2\nNorth Pier\t18.8');
  const post=()=>rows('J8','K8','J9','K9');
  await paste('J8');
  const badge=grid+' .worksheet-paste-options:not([hidden])';
  await wait(badge);
  const geometry=await evaluate('(()=>{const n='+ui(badge)+',cell='+ui(grid+' td[data-cell=K9]')+';return {button:n.getBoundingClientRect().toJSON(),cell:cell.getBoundingClientRect().toJSON(),icons:Array.from(n.querySelectorAll(".icon"),i=>i.style.cssText)}})()');
  assert.ok(geometry.button.left>=geometry.cell.right&&geometry.button.top>=geometry.cell.bottom);
  assert.equal(geometry.icons.length,2);assert.match(geometry.icons[0],/clipboard/);assert.match(geometry.icons[1],/chevron-down/);
  await shot('paste-badge');await click(badge);await wait(menu('转置'));
  const list=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),n=>n.ariaLabel)');
  assert.deepEqual(list,['保留源格式','仅数值','仅公式','仅格式','转置']);
  await shot('paste-modes');await click(menu('转置'));
  await roundtrip('|||','Tide Beacon|North Pier|18.2|18.8',post);
  await prove('U-O34',{geometry,list,entry:'J8',transposed:await post()});
  const account='012345678901234569',identifier='123456789012345679',number='11111111111111110';
  const put=async(ref,entry)=>{
    const before=await t.status();
    await select(ref);await ctx.pressEnter(t.bar,entry);
    await until(async()=>(await t.status()).cursor===before.cursor+1,'input '+ref);await painted();
  };
  const digits=async(ref)=>{const cell=(await read())[ref];return cell?.textKind==='number'?cell.rawValue:String(cell?.value??'')};
  await put('H1',account);await roundtrip('',account,()=>digits('H1'));
  await put('I1',identifier);await roundtrip('',identifier,()=>digits('I1'));
  await put('J2','1.25e3');await put('K1','20');
  await put('K1',number);await roundtrip('20',number,()=>digits('K1'));
  await evaluate('navigator.clipboard.writeText('+JSON.stringify(identifier)+')');
  await paste('H2');await roundtrip('',identifier,()=>digits('H2'));
  const block=[identifier,'123456789012345',account,number];
  await evaluate('navigator.clipboard.writeText('+JSON.stringify(block.join('\t'))+')');
  await paste('H1');await roundtrip('',account,()=>digits('J1'));
  const checkTypes=async()=>{
    const actual=await read();
    assert.deepEqual(['H1','I1','J1','K1','H2'].map(ref=>actual[ref].textKind),['text','number','text','number','text']);
    assert.deepEqual([actual.H1.value,actual.I1.rawValue,actual.J1.value,actual.K1.rawValue],block);
    assert.equal(actual.H2.value,identifier);assert.equal(actual.J2.rawValue,'1250');
  };
  await checkTypes();await shot('long-integer-entry');
  await finish(async sheet=>{
    await checkTypes();
    assert.ok(await hidden());assert.equal(await post(),'Tide Beacon|North Pier|18.2|18.8');
    const saved=Object.fromEntries(sheet.cells.filter(c=>['J4','J5','J6','C5'].includes(c.reference)).map(c=>[c.reference,c.content]));
    console.log('hidden-saved',JSON.stringify(saved));
    assert.ok(saved.J5);assert.equal(await destination(),'17|18.8|17|18.2|18.8');
    return {saved,hidden:await hidden(),transposed:await post()};
  });
}
const badge='.worksheet-fill-options:not([hidden])';
async function setupFill(ctx,base){
  const t=await homeTools(ctx,base);
  const {select,painted,call,bar,frame,grid,read,wait,click,menu,status,evaluate,until}=t;
  const series=async(column='H',last=9)=>{
    const cells=await read();
    return Array.from({length:last-3},(_,i)=>String(cells[column+(i+4)]?.value??'')).join('|');
  };
  const input=async(ref,value)=>{
    await select(ref);await ctx.pressEnter(bar,value);
    await until(async()=>String((await read())[ref]?.value)===value,'write '+ref);await painted();
  };
  const drag=async(from,to,check)=>{
    await select(from);
    const handle=grid+' .worksheet-fill-handle:not([hidden])';
    await wait(handle);
    const a=await ctx.mousePoint(handle),b=await ctx.mousePoint(grid+' td[data-cell='+to+']');
    const before=await status();
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...a});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...a,button:'left',buttons:1,clickCount:1});
    for(let i=1;i<=4;i++)await call('Input.dispatchMouseEvent',{type:'mouseMoved',button:'left',buttons:1,
      x:a.x+(b.x-a.x)*i/4,y:a.y+(b.y-a.y)*i/4});
    await frame();
    try{await check?.()}finally{await call('Input.dispatchMouseEvent',{type:'mouseReleased',...b,button:'left',clickCount:1})}
    await until(async()=>(await status()).cursor===before.cursor+1,'single gesture');await painted();
    return before.cursor;
  };
  const controls=async()=>{
    await click(badge);await wait(menu('智能填充'));
    const list=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),n=>[n.ariaLabel,n.ariaChecked,!n.disabled])');
    assert.deepEqual(list.map(l=>l[0]),['复制单元格','以序列方式填充','仅填充格式','不带格式填充','智能填充']);
    assert.ok(list.every(l=>l[2]));return list;
  };
  return {...t,series,input,drag,controls};
}
export async function checkFillHandles(ctx){
  const t=await setupFill(ctx,'fill-handles');
  const {input,drag,series,evaluate,shot,roundtrip,finish,prove,wait,controls,esc,grid,ui}=t;
  const outline=async(cells,tail,name)=>{
    await wait(grid+' .worksheet-fill-frame');
    const measured = await evaluate('Array.from('+ui(grid)+'.querySelectorAll(".worksheet-fill-frame"), n => {'+
      'const sides = ["BlockStart", "BlockEnd", "InlineStart", "InlineEnd"].map(side => "border"+side+"Width");'+
      'const computed = getComputedStyle(n);return { cell: n.parentElement.dataset.cell, scale: n.currentCSSZoom * devicePixelRatio,'+
      'declared: sides.map(side => parseFloat(n.style[side])), painted: sides.map(side => parseFloat(computed[side])) } })');
    const red=await evaluate('Array.from('+ui(grid)+'.querySelectorAll("td[data-fill-shrink]"),n=>[n.dataset.cell,getComputedStyle(n).outlineStyle])');
    await shot(name);
    assert.deepEqual(measured.map(item=>item.cell), cells.map(row=>'H'+row));
    for (const [i, frame] of measured.entries()) {
      const widths = [i ? 0 : 2, i === cells.length-1 ? 2 : 0, 2, 2];
      assert.deepEqual(frame.declared, widths);
      // Chromium snaps a nonzero border down to whole device pixels with a one-pixel minimum.
      const snapped = widths.map(width => width ? Math.max(1, Math.floor(width * frame.scale + 1e-6)) : 0);
      frame.painted.forEach((value, side) => assert.ok(Math.abs(value * frame.scale - snapped[side]) < .001,
        JSON.stringify({ frame, side, snapped })));
    }
    assert.deepEqual(red.map(r=>r[0]),tail.map(r=>'H'+r));
    assert.ok(red.every(r=>r[1]!=='dashed'));
    return {measured,red};
  };
  await input('H4','17');assert.equal(await series(),'17|||||');
  let expanded,shrunk;
  await drag('H4','H9',async()=>{expanded=await outline([4,5,6,7,8,9],[],'growing-fill')});
  const options=await controls();assert.equal(options[1][1],'true');
  await shot('checked-series');await esc();
  await roundtrip('17|||||','17|18|19|20|21|22',series);
  await prove('U-O31',{expanded,options,values:await series()});
  await drag('H4:H9','H6',async()=>{shrunk=await outline([4,5,6],[7,8,9],'contracting-fill')});
  await roundtrip('17|18|19|20|21|22','17|18|19|||',series);
  await shot('shortened');await prove('U-O32',{shrunk,values:await series()});
  await finish(async()=>{assert.equal(await series(),'17|18|19|||');return {values:await series()}});
}
export async function checkFillSuggestion(ctx){
  const t=await setupFill(ctx,'fill-suggestion');
  const {input,drag,series,controls,menu,click,shot,button,evaluate,wait,roundtrip,status,prove,finish,gone}=t;
  const names=['Outer Bay','North Pier','Tide Beacon','Rose Hill'];
  for(const [i,name] of names.entries())await input('J'+(4+i),name);
  await input('K4','Outer');
  const cursor=await drag('K4','K7');
  const get=()=>series('K',7);
  assert.equal(await get(),'Outer|Outer|Outer|Outer');
  const options=await controls();assert.equal(options[1][1],'true');await shot('available-choices');
  const dialog='.sheet-smart-fill-dialog[open]';
  const suggest=async()=>{
    await click(menu('智能填充'));await wait(dialog+' [data-sheet-smart-fill-cell=K7]');
    return evaluate('Array.from(document.querySelectorAll(".sheet-smart-fill-proposal span"),n=>n.textContent)');
  };
  const proposed=await suggest();assert.deepEqual(proposed,['North','Tide','Rose']);
  await shot('proposal');await click(dialog+' '+button('关闭'));await gone(dialog);
  assert.equal(await get(),'Outer|Outer|Outer|Outer');assert.equal((await status()).cursor,cursor+1);
  await controls();assert.deepEqual(await suggest(),proposed);await click(dialog+' '+button('接受填充'));await gone(dialog);
  await roundtrip('Outer|||','Outer|North|Tide|Rose',get);assert.equal((await status()).cursor,cursor+1);
  await shot('smart-filled');await prove('U-O33',{names,options,proposed,values:await get(),cursorBefore:cursor});
  await finish(async()=>{assert.equal(await get(),'Outer|North|Tide|Rose');return {values:await get()}});
}
