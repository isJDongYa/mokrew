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

export const fontPaletteFixtures=homeFixtures;
export async function checkXlsxFontPalette(ctx) {
  const {status,preview,read,select,esc,key,type,click,hover,enter,wait,gone,shown,value,text,tool,grid,bar,prove,roundtrip,
    finish,ui,until,evaluate,shot}=await homeTools(ctx,'font-palette');
  const picker='.sheet-picker[role=dialog]';
  const entry=picker+' input[role=combobox]';
  const choice=name=>picker+' [data-style-choice="'+name+'"]:not([data-font-scheme])';
  const pin=name=>picker+' [data-font-pin="'+name+'"]';
  const marked=()=>evaluate(ui(picker+' [role=option][data-active]')+'?.dataset.styleChoice');
  const selected=()=>evaluate(ui(picker+' [role=option][aria-selected=true]')+'?.dataset.styleChoice');
  const family=async()=>(await read()).C5.style.fontFamily;
  const size=async()=>(await read()).C5.style.fontSize;
  const open=async label=>{
    const expected=String(label==='字体'?await family():await size());
    await until(async()=>await text(tool(label))===expected,label+' reflects '+expected);
    await click(tool(label));
    await wait(entry);
    if(label==='字体')await wait(picker+'[data-installed-fonts]');
    await until(()=>evaluate('document.activeElement==='+ui(entry)),'focus on '+label);
  };
  const close=async()=>{await esc();await gone(picker)};
  const fonts=()=>open('字体'), sizes=()=>open('字号');
  const start=await status();
  await select('C5');
  await until(async()=>await text(tool('字体'))==='Arial','Arial toolbar');
  const initial=await read();
  const original=await value(bar);
  const height=()=>evaluate(ui(grid+' td[data-cell=C5]')+'.getBoundingClientRect().height');
  const before=await height();
  const expectedTheme=(await preview('workbench')).workbook.theme.fonts;
  await fonts();
  const catalog=await evaluate(`(async()=>{
    const panel=${ui(picker)};
    const list=panel.querySelector('[role=listbox]');
    const choices=Array.from(panel.querySelectorAll('[data-style-choice]'),e=>e.dataset.styleChoice);
    const local=new Set((await queryLocalFonts()).map(font=>font.family.trim().toLowerCase()).filter(Boolean));
    const available=new Set(choices.map(f=>f.toLowerCase()));
    return {local:local.size,missing:[...local].filter(f=>!available.has(f)),count:choices.length,scroll:list.scrollHeight>list.clientHeight,
      themes:Array.from(panel.querySelectorAll('[data-font-scheme]'),e=>[e.dataset.fontScheme,e.dataset.styleChoice])};
  })()`);
  assert.ok(catalog.local>0 && catalog.scroll);
  assert.deepEqual(catalog.missing,[]);
  assert.deepEqual(catalog.themes,['major','minor'].map(scheme=>[scheme,expectedTheme[scheme].latin]));
  assert.equal(await selected(),'Arial');
  assert.match(await evaluate(ui(entry)+'.placeholder'),/首字母.*拼音/);
  await shot('font-catalog');
  await prove('U-B15',catalog);
  const filters=[['宋','宋体'],['songti','宋体'],['wryh','微软雅黑'],['times new','Times New Roman'],['tnr','Times New Roman']];
  for (const [query,font] of filters) {
    await type(query);
    assert.equal(await marked(),font);
  }
  await type('unavailabletypefaceabc');
  assert.equal(await shown(picker+' [role=option]'),false);
  assert.equal(await text(picker+' [role=status]'),'没有匹配项');
  await enter();
  assert.equal((await status()).revision,start.revision);
  await type('songti');
  await enter();
  await roundtrip('Arial','宋体',family);
  await prove('U-B16',{filters,unmatchedRevision:start.revision});
  await until(async()=>await text(tool('字体'))==='宋体','the font control reflects the latest revision');
  await fonts();
  assert.equal(await selected(),'宋体');
  await click(pin('Arial'));
  await click(pin('Times New Roman'));
  const pinned=()=>evaluate(`Array.from(document.querySelectorAll('.sheet-font-pin[aria-pressed=true]'),n=>n.dataset.fontPin)`);
  assert.deepEqual(await pinned(),['Times New Roman','Arial']);
  await shot('font-pinned');
  await click(choice('Times New Roman')+' .sheet-family-arrow');
  await wait('[role=menuitem][aria-label="Times New Roman · 粗斜体"]');
  await esc();
  await close();
  await fonts();
  assert.deepEqual(await pinned(),['Times New Roman','Arial']);
  await click(pin('Times New Roman'));
  assert.deepEqual(await pinned(),['Arial']);
  await click(pin('Arial'));
  assert.deepEqual(await pinned(),[]);
  await prove('U-B17',{pins:['Times New Roman','Arial'],remaining:await pinned()});
  const at=(await status()).revision;
  await hover(choice('Arial'));
  await until(()=>evaluate(ui(grid+' td[data-cell=C5] .worksheet-style-preview .worksheet-cell-text')+'?.style.fontFamily.includes("Arial")'),'preview Arial');
  await close();
  await until(()=>evaluate('document.activeElement==='+ui(tool('字体'))),'restore focus');
  assert.equal((await status()).revision,at);
  assert.equal(await family(),'宋体');
  assert.equal(await value(bar),original);
  await fonts();
  await click(choice('Arial'));
  await roundtrip('宋体','Arial',family);
  await fonts();
  assert.equal(await selected(),'Arial');
  await close();
  assert.equal(await height(),before);
  assert.equal(await value(bar),original);
  await prove('U-B18',{original,height:before,family:await family(),previewCancelledAt:at});
  const points=[8,9,10,11,12,14,16,18,20,22,24,26,28,36,48,72];
  await sizes();
  const options=await evaluate("Array.from(document.querySelectorAll('.sheet-format-choice'),c=>Number(c.dataset.styleChoice))");
  assert.deepEqual(options,points);
  const previous=await size();
  let position=points.indexOf(previous);
  for(let i=0;i<points.length;i++){
    await key('ArrowDown','ArrowDown',40);
    position=(position+1)%points.length;
    assert.equal(Number(await marked()),points[position]);
  }
  await key('ArrowUp','ArrowUp',38);
  assert.equal(Number(await marked()),points[(position+points.length-1)%points.length]);
  await click(choice('26'));
  await roundtrip(previous,26,size);
  await prove('U-B19',{options,previous,chosen:await size()});
  await sizes();await type('13');await enter();
  await roundtrip(26,13,size);
  await until(async()=>await text(tool('字号'))==='13','size echo');
  await sizes();await type('13.5');await enter();
  await roundtrip(13,13.5,size);
  await select('B5');await select('C5');await until(async()=>await text(tool('字号'))==='13.5','fractional size after reselection');
  await shot('size-fractional');await sizes();await type('13');await enter();await roundtrip(13.5,13,size);
  const stable=(await status()).revision;
  for (const raw of ['', 'abc','410']){
    await sizes();await type(raw);await enter();
    await wait(entry+'[aria-invalid=true]');
    assert.match(await text(picker+' [role=status]'),/409/);
    assert.equal((await status()).revision,stable);
    assert.equal(await size(),13);
    await shot('size-rejected-'+(raw||'empty'));
    if(raw!=='410'){
      const alert='[role=alertdialog].sheet-invalid-number';
      await wait(alert);assert.match(await text(alert),/字号.*409/);
      assert.ok(await evaluate('document.activeElement==='+ui(alert+' button')));
      if(raw==='abc')await enter();else await click(alert+' button');
      await gone(alert);
      await until(()=>evaluate('document.activeElement==='+ui(entry)),'focus returns to the font size');
    }
    await close();
  }
  await prove('U-B20',{rejected:['','abc','410'],alerts:['','abc'],accepted:[13,13.5],stable});
  await finish(async native=>{
    const font=native.cellPresentations.get('C5').resolvedStyle.font;
    assert.equal(font.name,'Arial'); assert.equal(font.size,13);
    const saved=await read();
    assert.equal(saved.C5.value,initial.C5.value);
    assert.deepEqual(saved.B5,initial.B5);
    assert.equal(saved.C5.style.fontSize,13);
    assert.equal(saved.C5.style.fontFamily,'Arial');
    return {name:font.name,size:font.size,value:saved.C5.value};
  });
}
