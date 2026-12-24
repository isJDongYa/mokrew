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

export const clipboardToolFixtures=homeFixtures;
const marker='web application/x-mokrew-sheet-selection';
const rectangle=['North Pier','17','Outer Bay','17.6','Tide Beacon','18.2'];
const labels=['仅数值','仅公式','无边框','转置','带格式粘贴','粘贴为图片','只粘贴文本','选择性粘贴设置…'];
const toolNames=['格式刷','粘贴','选择性粘贴','剪切选区','复制选区','复制选项'];
async function clipboardTest(ctx,record) {
  const test=await homeTools(ctx,record);
  const {ui,evaluate,tool,field,bar,menu,call,click,grid,wait,frame,value,read,until,status,painted,select,esc,shot}=test;
  const cell=ref=>grid+' td[data-cell="'+ref+'"]';
  const target=grid+' button.worksheet-paste-options:not([hidden])';
  const get=async(...refs)=>{
    const grid=await read();
    return refs.map(ref=>String(grid[ref]?.value??''));
  };
  const shape=async()=>evaluate(ui(field)+'.getAttribute("aria-description")');
  const dimensions=async(start,extent)=>{
    await until(async()=>await value(field)===start && await shape()===extent,'active '+start+' in '+extent);
    return {name:await value(field),range:await shape()};
  };
  const text=()=>evaluate('navigator.clipboard.readText()');
  const token=()=>evaluate(`navigator.clipboard.read().then(async items=>{
    const item=items.find(i=>i.types.includes(${JSON.stringify(marker)}));
    return item ? (await item.getType(${JSON.stringify(marker)})).text():'';
  })`);
  let prior;
  const copy=async(ref,method='button')=>{
    await select(ref);
    const outline=grid+' .worksheet-copy-outline[data-sheet-copy="'+(method==='cut'?'cut':'copy')+'"]';
    const before=(await status()).revision;
    if(method==='key') {
      const modifiers=process.platform==='darwin'?4:2;
      for(const type of ['rawKeyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'c',code:'KeyC',windowsVirtualKeyCode:67,modifiers});
    } else if(method==='menu') {
      await click(tool('复制选项'));await click(menu('复制'));
    } else await click(tool(method==='cut'?'剪切选区':'复制选区'));
    await wait(outline);
    await until(async()=>{const next=await token();if(!next || next===prior)return false;prior=next;return true},'a new native worksheet selection');
    assert.equal((await status()).revision,before);
    return text();
  };
  const open=async()=>{
    await click(tool('选择性粘贴'));await wait(menu('选择性粘贴设置…'));
    const rows=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),b=>[b.ariaLabel,!b.disabled])');
    assert.deepEqual(rows.slice(0,8).map(x=>x[0]),labels);
    return Object.fromEntries(rows.slice(0,8));
  };
  const paste=async(ref,mode)=>{
    await select(ref);
    const before=await status();
    if(mode){await open();await click(menu(mode))}
    else await click(tool('粘贴'));
    try{await until(async()=>(await status()).cursor===before.cursor+1,'a single paste command')}
    catch(error){throw new Error(error.message+' · '+await evaluate('document.querySelector("#notice")?.textContent')+' · '+await value(field),{cause:error})}
    await painted();
  };
  const put=async(ref,data)=>{
    await select(ref);
    const before=await status();await ctx.pressEnter(bar,data);
    await until(async()=>(await status()).cursor===before.cursor+1,'input '+ref);await painted();
  };
  return {...test,cell,target,get,shape,dimensions,text,copy,open,paste,put};
}

export async function checkClipboardCut(ctx){
  const {copy,paste,tool,grid,field,value,read,gone,roundtrip,click,select,shot,ui,evaluate,frame,prove,finish,history,painted,until,get}=await clipboardTest(ctx,'clipboard-cut');
  const layouts=[];
  for(const width of [1820,1050]){
    await ctx.resize(width,930);await frame();await frame();
    const first=tool('格式刷');
    if(!await evaluate('Boolean('+ui(first)+'?.getClientRects().length)')) await click('.office-group-slot[data-office-group-key=clipboard] .office-group-trigger');
    const layout=await evaluate('Array.from(document.querySelectorAll(".sheet-ribbon [data-office-group-key=clipboard] .office-action"),b=>{const r=b.getBoundingClientRect();return [b.ariaLabel,Math.round(r.x+r.width/2),Math.round(r.y+r.height/2)]})');
    assert.deepEqual(layout.map(([id])=>id),toolNames);
    const [brush,main,options,cut,copy,arrow]=layout;
    assert.ok(brush[1]>0&&brush[1]<main[1]&&main[1]<options[1]&&options[1]<cut[1]);
    assert.ok(cut[2]<copy[2]&&Math.abs(cut[1]-copy[1])<7&&arrow[1]>copy[1]);
    layouts.push({width,layout});await shot('clipboard-tools-'+width);
  }
  await ctx.resize(1820,930);await frame();await frame();
  await prove('U-B01',{layouts});
  const state=async()=>(await get('C5','H4')).join('|');
  const rounds=[];
  for(let i=0;i<2;i++){
    assert.equal(await state(),'17.6|');assert.equal(await copy('C5','cut'),'17.6');
    await paste('H4');
    await gone(grid+' .worksheet-copy-outline[data-sheet-copy=cut]');
    assert.equal(await value(field),'H4');
    assert.equal(await state(),'|17.6');
    await roundtrip('17.6|','|17.6',state);
    rounds.push(await get('C4','C5','H4'));
    if(i===0){await history('撤销');await until(async()=>await state()==='17.6|','restore for independent second cut');await painted()}
  }
  await shot('cut-second-move');await prove('U-B03',{rounds});
  await finish(async sheet=>{
    const cells=await read();
    assert.equal(cells.H4.rawValue,'17.6');assert.ok(!cells.C5?.occupied);
    assert.equal(sheet.tables[0].range,'A3:F21');
    return {contents:await get('C4','C5','H4'),table:sheet.tables[0].name,range:sheet.tables[0].range};
  });
}
export async function checkClipboardBlock(ctx) {
  const {copy,paste,tool,field,value,read,roundtrip,click,select,shot,ui,evaluate,frame,prove,finish,history,painted,until,get,dimensions,menu,esc,target,wait}=await clipboardTest(ctx,'clipboard-block');
  await select('B4:C5');await click(tool('复制选项'));await wait(menu('复制为图片'));
  const items=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),b=>[b.ariaLabel,b.textContent.trim()])');
  assert.deepEqual(items.map(i=>i[0]),['复制','复制为图片']);
  assert.match(items[0][1],/⌘C|Ctrl\+C/u);await shot('copy-menu');await esc();
  await until(()=>evaluate('document.activeElement==='+ui(tool('复制选项'))),'restore split control focus');
  const sources=[];
  for (const method of ['button','menu','key']){
    const text=await copy('B4:C5',method);assert.equal(text,'North Pier\t17\nOuter Bay\t17.6');
    sources.push({method,text});
  }
  await prove('U-B04',{items,sources});
  const readBlock=async()=>(await get('H4','I4','H5','I5')).join('|');
  await paste('H4');await wait(target);
  const result=await dimensions('H4','H4:I5');
  assert.equal(await readBlock(),rectangle.slice(0,4).join('|'));
  await shot('paste-block');await roundtrip('|||',rectangle.slice(0,4).join('|'),readBlock);
  await prove('U-B07',{...result,cells:await readBlock(),options:true});
  await copy('B4:C6');await paste('H8','转置');await wait(target);
  const transposed=await dimensions('H8','H8:J9');
  const readTransposed=async()=>(await get('H8','I8','J8','H9','I9','J9')).join('|');
  const expected=['North Pier','Outer Bay','Tide Beacon','17','17.6','18.2'].join('|');
  await roundtrip('|||||',expected,readTransposed);
  await history('撤销');await painted();
  await copy('B4:C6');await paste('H4','转置');await wait(target);
  const anchor=await dimensions('H4','H4:J5');
  const readTop=async()=>(await get('H4','I4','J4','H5','I5','J5')).join('|');
  await shot('transpose-block');await roundtrip('North Pier|17||Outer Bay|17.6|',expected,readTop);
  await prove('U-B10',{transposed,anchor,cells:await readTop()});
  await copy('B4:C5');await paste('H8');await wait(target);await dimensions('H8','H8:I9');
  const readBottom=async()=>(await get('H8','I8','H9','I9')).join('|');
  await roundtrip('|||',rectangle.slice(0,4).join('|'),readBottom);
  await finish(async()=>{
    assert.equal(await readTop(),expected);assert.equal(await readBottom(),rectangle.slice(0,4).join('|'));
    return {block:await readBottom(),transposed:await readTop()};
  });
}
export async function checkClipboardModes(ctx){
  const {copy,paste,open,click,select,menu,tool,esc,prove,read,get,status,roundtrip,history,painted,evaluate,until,finish,shot,put,field,bar,value}=await clipboardTest(ctx,'clipboard-modes');
  const initial=await status();
  await copy('C5');await select('H4');
  const internal=await open();await shot('internal-modes');
  assert.deepEqual(Object.values(internal),[true,true,true,true,true,false,false,true]);await esc();
  await evaluate('navigator.clipboard.writeText("00327")');
  const external=await open();await shot('external-modes');
  assert.deepEqual(Object.values(external),[false,false,false,false,true,false,true,true]);await esc();
  assert.equal((await status()).revision,initial.revision);
  await prove('U-B06',{internal,external});
  await paste('K8','只粘贴文本');
  const text=async()=>(await get('K8'))[0];
  await roundtrip('','00327',text);
  assert.equal((await read()).K8.textKind,'text');
  await prove('U-B11',{internal,external,value:await text()});
  const refs=['H4','I4','H5','I5','H6','I6'];
  const readBlock=async()=>(await get(...refs)).join('|');
  await copy('B4:C6');await paste('H4','无边框');
  assert.equal(await readBlock(),rectangle.join('|'));
  const original=(await read()).B4.style;
  const stripped=(await read()).H4.style;
  assert.ok(original.borderTop&&!stripped.borderTop);
  assert.equal(original.color,stripped.color);await shot('without-borders');
  await roundtrip('|||||',rectangle.join('|'),readBlock);
  await history('撤销');await painted();
  await copy('B4:C6');await paste('H4','带格式粘贴');
  assert.equal((await read()).H4.style.borderTop,original.borderTop);
  await roundtrip('|||||',rectangle.join('|'),readBlock);
  await copy('B4:C6');await paste('H8','仅格式');
  const border=async()=>(await read()).H8?.style?.borderTop??'';
  await roundtrip('',original.borderTop,border);
  assert.equal((await get('H8'))[0],'');
  await put('J4','=C4+3');await copy('J4');await paste('J6','带格式粘贴');
  const formula=async()=>(await read()).J6?.formula??'';
  await roundtrip('','C6+3',formula);
  await prove('U-B09',{borders:[stripped.borderTop??'',original.borderTop],formatted:await readBlock(),styleOnly:await get('H8'),formula:await formula()});
  await finish(async()=>{
    assert.equal(await formula(),'C6+3');
    assert.equal(await text(),'00327');assert.equal(await readBlock(),rectangle.join('|'));
    assert.equal((await read()).H4.style.borderTop,original.borderTop);
    assert.equal(await border(),original.borderTop);
    assert.equal((await get('H8'))[0],'');
    return {formula:await formula(),plain:await text(),block:await readBlock(),border:await border(),styleOnly:await get('H8')};
  });
}
export async function checkClipboardSettings(ctx){
  const {copy,open,click,select,menu,tool,esc,prove,read,get,status,roundtrip,history,painted,evaluate,until,finish,shot,put,preview,wait,gone,ui}=await clipboardTest(ctx,'clipboard-settings');
  const dialog='dialog.worksheet-paste-special[open]';
  const option=key=>dialog+' input[name=mode][value="'+key+'"]';
  const settings=async(source,destination)=>{
    await copy(source);await select(destination);await open();await click(menu('选择性粘贴设置…'));await wait(dialog);
  };
  const use=async mode=>{
    await click(option(mode));await click(dialog+' button[type=submit]');await gone(dialog);
  };
  await settings('B4:C6','H4');
  const before=await status();
  const choices=await evaluate('Array.from('+ui(dialog)+'.querySelectorAll("input[name=mode]"),x=>[x.value,x.checked,!x.disabled])');
  assert.equal(choices.length,10);
  assert.deepEqual(choices.filter(x=>x[1]).map(x=>x[0]),['all']);
  for (const [mode,,enabled] of choices) assert.ok(enabled,mode);
  assert.deepEqual(await evaluate('Array.from('+ui(dialog)+'.querySelectorAll("input[name=operation]:checked"),x=>x.value)'),['none']);
  await shot('paste-settings');
  await click(option('comments'));await esc();await gone(dialog);
  assert.equal((await status()).revision,before.revision);
  await settings('B4:C6','H4');await use('except-borders');
  const block=async()=>(await get('H4','I4','H5','I5','H6','I6')).join('|');
  await roundtrip('|||||',rectangle.join('|'),block);
  assert.ok(!(await read()).H4.style.borderTop);
  const hasReview=async()=>(await preview('workbench')).workbook.sheets[0].review.conversations.some(x=>x.reference==='K4');
  await put('K4','Keep me');await settings('F4','K4');await use('comments');
  await roundtrip(false,true,hasReview);
  assert.deepEqual(await get('K4'),['Keep me']);
  await put('J4','=C4+3');await select('J4');await painted();await click('.sheet-ribbon [data-office-group-key=numbers] button[aria-label="百分比"]');await painted();
  const code=async ref=>(await read())[ref]?.style.numberFormat;
  await roundtrip('General','0%',()=>code('J4'));
  assert.ok(!(await read()).J5?.occupied && (await code('J5')??'General')==='General','a name-box jump must not style the previous cell');
  await settings('J4','J6');await use('formula-number');
  await roundtrip('','C6+3',async()=>(await read()).J6?.formula??'');
  assert.equal(await code('J6'),'0%');
  await settings('J4','J8');await use('value-number');
  await roundtrip('','20',async()=>(await read()).J8?.rawValue??'');
  assert.equal(await code('J8'),'0%');assert.ok(!(await read()).J8.formula);
  await shot('paste-settings-applied');
  await prove('U-B12',{choices,operation:'none',comments:await hasReview(),except:await block(),formula:(await read()).J6.formula,value:(await read()).J8.rawValue});
  await finish(async sheet=>{
    assert.ok(await hasReview());assert.deepEqual(await get('K4'),['Keep me']);assert.ok(sheet.reviewConversations.some(x=>x.reference==='K4'));
    const cells=await read();
    assert.equal(cells.J8.rawValue,'20');assert.ok(!cells.J8.formula);assert.equal(cells.J6.formula,'C6+3');
    assert.equal(cells.J8.style.numberFormat,'0%');assert.equal(cells.J6.style.numberFormat,'0%');
    assert.ok(!cells.H4.style.borderTop);assert.equal(await block(),rectangle.join('|'));
    return {discussion:await hasReview(),text:cells.K4.value,formula:cells.J6.formula,number:cells.J8.rawValue,
      formats:[cells.J6.style.numberFormat,cells.J8.style.numberFormat],block:await block()};
  });
}
export async function checkClipboardPicture(ctx) {
  const {click,wait,gone,menu,button,tool,select,shot,status,text,evaluate,ui,prove,preview,roundtrip,finish,until,paste}=await clipboardTest(ctx,'clipboard-picture');
  const dialog='dialog.sheet-copy-picture[open]';
  const radio=key=>dialog+' input[value="'+key+'"]';
  const inspect=()=>evaluate('Array.from('+ui(dialog)+'.querySelectorAll("input"),i=>[i.value,i.checked,!i.matches(":disabled")])');
  const open=async()=>{
    await click(tool('复制选项'));await click(menu('复制为图片'));await wait(dialog);
    const settings=await inspect();
    assert.deepEqual(settings,[['screen',true,true],['print',false,true],['picture',true,true],['bitmap',false,true]]);
    return settings;
  };
  const submit=async key=>{
    if (key!=='picture') await click(radio(key));
    const flags=await inspect();
    await click(dialog+' '+button('确定'));await gone(dialog);
    const info=await until(()=>evaluate(`navigator.clipboard.read().then(async items=>{
      const item=items.find(i=>i.types.includes('image/png'));
      if (!item) return;
      const png=await item.getType('image/png');
      const bitmap=await createImageBitmap(png);
      const canvas=document.createElement('canvas');
      canvas.width=bitmap.width;canvas.height=bitmap.height;
      const c=canvas.getContext('2d');c.drawImage(bitmap,0,0);bitmap.close();
      const hash=await crypto.subtle.digest('SHA-256',c.getImageData(0,0,canvas.width,canvas.height).data);
      const vector=item.types.includes('image/svg+xml') && await (await item.getType('image/svg+xml')).text();
      const svg=vector && new DOMParser().parseFromString(vector,'image/svg+xml');
      return {types:item.types,width:canvas.width,height:canvas.height,hash:Array.from(new Uint8Array(hash)).join('.'),
        lines:svg?Array.from(svg.querySelectorAll('text'),n=>n.textContent):[],background:svg?!!svg.querySelector("image"):false};
    })`),'real image on clipboard');
    assert.ok(info.width>200 && info.height>40);
    if (key==='bitmap') assert.ok(!info.types.includes('image/svg+xml'));
    else {
      assert.ok(info.types.includes('image/svg+xml') && info.background,JSON.stringify(info));
      assert.ok(info.lines.includes('North Pier'),JSON.stringify(info));
    }
    return {flags,...info};
  };
  const count=async()=>(await preview('workbench')).workbook.sheets[0].drawings.length;
  const screenGrid=async()=>(await preview('workbench')).workbook.sheets[0].view.showGridLines!==false;
  assert.equal(await screenGrid(),false);
  await click('.document-ribbon [data-office-tab=view]');await click(tool('网格线'));
  await roundtrip(false,true,screenGrid);
  await click('.document-ribbon [data-office-tab=home]');
  const original=await count();
  const revision=(await status()).revision;
  await select('B4:H7');
  await evaluate('navigator.clipboard.writeText("unchanged")');
  const defaults=await open();await shot('copy-picture-screen');
  await click(radio('bitmap'));await click(radio('print'));await shot('copy-picture-print');
  assert.deepEqual((await inspect()).slice(2),[['picture',true,false],['bitmap',false,false]]);
  await click(dialog+' '+button('取消'));await gone(dialog);assert.equal(await text(),'unchanged');
  const variants={};
  for (const mode of ['picture','bitmap','print']){
    await evaluate('navigator.clipboard.writeText("before picture")');
    await open();variants[mode]=await submit(mode);
  }
  assert.equal(variants.picture.hash,variants.bitmap.hash);
  assert.notEqual(variants.picture.hash,variants.print.hash);
  assert.equal((await status()).revision,revision);
  await paste('H8','粘贴为图片');await roundtrip(original,original+1,count);
  await shot('pasted-copy-picture');
  await prove('U-B05',{defaults,variants});
  await finish(async sheet=>{
    assert.equal(await count(),original+1);assert.ok(await screenGrid());
    const added=sheet.drawings.find(d=>d.name==='粘贴图片');
    assert.ok(added?.anchor?.from);
    assert.equal(added.anchor.from.row,8);assert.equal(added.anchor.from.column,8);
    return {name:added.name,anchor:added.anchor};
  });
}
