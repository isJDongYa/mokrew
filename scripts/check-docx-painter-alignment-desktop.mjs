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

export const painterAlignmentFixtures = ['docx-04-multilingual-formatting.docx','docx-21-valve-handover-table-layout.docx'];

export const brushFixtures=['docx-01-operations-handbook.docx',painterAlignmentFixtures[1]];
export const checkPersistentPainter = context=>checkDocxPainterAlignment(context,true);

export async function checkDocxPainterAlignment(context,onlyPersistent=false) {
  const { passed, resize, until, shot, saveDocument, reopenSavedOffice, mouseClick, mousePoint, evaluate, call } = context;
  const { scenario, word, line, select, clickGlyph, observe, record, roundtrip, press, status } = localDocxDriver(context);
  await resize(1900, 980);
  const [name,other] = onlyPersistent?brushFixtures:painterAlignmentFixtures;
  const ribbon = '.document-ribbon:not([hidden])';
  const brush = ribbon + ' button[aria-label="格式刷"]';
  const home = ribbon + ' [data-office-tab=home]';
  const mode = () => evaluate('document.querySelector(".document-body")?.dataset.wordFormatBrush ?? null');
  const source = line('E0000000'), target = line('E0000001');
  const second = w => w.blocks[1];
  async function arm(persistent = false) {
    await mouseClick(home);
    await select(source,source,0,(await word()).blocks[0].text.length);
    await observe(brush + ':enabled');
    if (persistent) {
      const at = await mousePoint(brush);
      for (const clickCount of [1,2]) {
        await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount});
        await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',buttons:0,clickCount});
      }
    } else await mouseClick(brush);
    assert.equal(await mode(), persistent?'persistent':'once');
  }
  if(!onlyPersistent){
    await scenario(name);
    const before = await word();
    const title = before.blocks[0], initial = second(before);
    const isOriginal = w => second(w).runs[0].fontSize===initial.runs[0].fontSize;
    const partial = w => second(w).runs[0].text===initial.text.slice(0,2)
      && second(w).runs[0].fontSize===title.runs[0].fontSize
      && second(w).runs[1]?.fontSize===initial.runs[0].fontSize && !second(w).directParagraphFormat.styleId;
    const full = w => second(w).text===initial.text && second(w).directParagraphFormat.styleId===title.directParagraphFormat.styleId
      && second(w).runs.every(run=>run.fontSize===title.runs[0].fontSize);
    await arm();
    await select(target,target,0,2);
    await until(async()=>partial(await word()),'only two selected characters receive the sampled title size');
    assert.equal(await mode(),null);
    await shot('docx-t019-run');
    await roundtrip(isOriginal,partial);
    await arm();
    await clickGlyph(target,4);
    await until(async()=>full(await word()),'whole target acquires the source paragraph style');
    await until(()=>evaluate('getSelection().toString().trim()==='+JSON.stringify(initial.text.trim())),'highlight painted paragraph');
    assert.equal(await mode(),null);
    await roundtrip(partial,full);
    await saveDocument();
    await reopenSavedOffice(name,target);
    assert.ok(full(await word()));
    await shot('docx-t019-reopened');
    record('docx-t019-painter',name,{title:title.id,target:initial.id,style:second(await word()).directParagraphFormat});

    await context.toggleMax(false);
  }
  await scenario(other);
  const cell = line('E0000025');
  const entry = w => w.blocks.filter(b=>b.type==='table').at(-1).rows[1].cells[0].blocks[0];
  const original = await word(), size = original.blocks[0].runs[0].fontSize;
  const body = w => second(w).runs[0].fontSize===size;
  const inCell = w => entry(w).runs[0].fontSize===size;
  await arm(true);
  await select(target,target,0,3);
  await until(async()=>body(await word()),'persistent brush formats a body range');
  assert.equal(await mode(),'persistent');
  await select(cell,cell,0,3);
  await until(async()=>inCell(await word()),'same brush formats text inside a cell');
  assert.equal(await mode(),'persistent');
  await press('Escape','Escape',27);
  assert.equal(await mode(),null);
  await roundtrip(w=>body(w)&&!inCell(w),w=>body(w)&&inCell(w));
  await arm(true);
  await mouseClick(ribbon+' [data-office-tab=insert]');
  await until(async()=>!await mode(),'changing tab exits the painter');
  const cursor=(await status()).cursor;
  await clickGlyph(line('E0000003'),3);
  assert.equal((await status()).cursor,cursor);
  await saveDocument();
  await reopenSavedOffice(other,cell);
  const saved=await word();
  assert.ok(inCell(saved) && body(saved));
  assert.equal(entry(saved).text,entry(original).text);
  assert.equal(await mode(),null);
  await shot('docx-t020-reopened');
  const exits=['Escape','insert'];
  if(onlyPersistent){
    if(await evaluate(`Boolean(document.querySelector('button.document-mode[aria-label="编辑"]'))`))await mouseClick('button.document-mode[aria-label="编辑"]');
    await observe(home);
    await arm(true);
    await context.toggleMax(false);
    await scenario(name);
    assert.equal(await mode(),null);
    const prior=await status(),style=second(await word()).directParagraphFormat;
    await clickGlyph(target,3);
    await select(target,target,0,3);
    await shot('t020-other-document');
    assert.deepEqual(second(await word()).directParagraphFormat,style);
    assert.equal((await status()).cursor,prior.cursor);
    assert.equal((await status()).dirty,false);
    exits.push(name);
  }
  record('docx-t020-painter',other,{cell:entry(saved).id,size,exits});
  if(onlyPersistent)passed('UI-T020');
  else passed('DOCX-T019-run-and-paragraph','DOCX-T020-body-and-table');
}

export const paintOptionFixtures = ['docx-38-intake-typography-log.docx'];

export async function checkDocxPaintOptions(context) {
  const { passed, resize, until, shot, saveDocument, reopenSavedOffice, mouseClick, evaluate } = context;
  const { scenario, word, line, select, clickGlyph, observe, record, roundtrip, status } = localDocxDriver(context);
  await resize(1930, 990);
  const name=paintOptionFixtures[0];
  await scenario(name);
  const ribbon='.document-ribbon:not([hidden])';
  const action=label=>ribbon+' button[aria-label="'+label+'"]';
  const item=label=>'[role=menuitemradio][aria-label="'+label+'"]';
  const mark=kind=>'.word-format-marks [data-word-format-mark="'+kind+'"]';
  const hidden=selector=>until(()=>evaluate('!document.querySelector('+JSON.stringify(selector)+')'),'hide '+selector);
  const first=line('38100001'),second=line('38100002'),third=line('38100003');
  const start=await word(), baseline=(await status()).cursor;
  await clickGlyph(first,1);
  await mouseClick(ribbon+' [data-office-tab=home]');
  await mouseClick(action('编辑标记选项'));
  await mouseClick(item('空格'));
  await observe(mark('space'));
  await hidden(mark('paragraph'));
  await mouseClick(action('编辑标记选项'));
  await observe(item('空格')+'[aria-checked=true]');
  await mouseClick(item('段落标记'));
  await observe(mark('paragraph'));
  await observe(mark('space'));
  await shot('docx-t072-filter');
  await mouseClick(ribbon+' [data-office-tab=view]');
  await mouseClick(action('显示格式标记'));
  await hidden('.word-format-marks');
  await mouseClick(ribbon+' [data-office-tab=home]');
  assert.equal((await status()).cursor,baseline);
  const both=()=>select(first,second,0,start.blocks[2].text.length);
  const shade=(w,i)=>w.blocks[i].directParagraphFormat.shading;
  const hasFill=(w,i)=>shade(w,i)?.themeFill==='accent2' && shade(w,i)?.fill?.toUpperCase()==='#D49B40';
  const pair=w=>hasFill(w,1) && hasFill(w,2);
  await both();
  await mouseClick(action('段落底纹选项'));
  await mouseClick('.word-font-palette [data-word-theme-color=accent2]');
  await until(async()=>pair(await word()),'theme shade on both paragraphs');
  await roundtrip(w=>!pair(w),pair);
  await clickGlyph(third,2);
  await mouseClick(action('应用段落底纹'));
  await until(async()=>hasFill(await word(),3),'reuse last paragraph shade');
  await roundtrip(w=>!hasFill(w,3),w=>hasFill(w,3));
  await both();
  await mouseClick(action('段落边框选项'));
  await observe(item('内部横框线')+':enabled');
  await observe(item('内部竖框线')+':disabled');
  await mouseClick(item('所有框线'));
  const box=w=>[1,2].every(i=>['top','bottom','left','right','between'].every(edge=>
    w.blocks[i].directParagraphFormat.borders?.[edge]?.style==='single'));
  await until(async()=>box(await word()),'outside borders and one paragraph separator');
  await roundtrip(w=>!box(w),box);
  await observe(first+' [data-word-border-edge=between]');
  await observe(second+' [data-word-border-edge=bottom]');
  await shot('docx-t081-084-fill-border');
  await saveDocument();
  await reopenSavedOffice(name,first);
  const saved=await word();
  assert.ok(pair(saved) && hasFill(saved,3) && box(saved));
  assert.deepEqual(saved.blocks.slice(1,4).map(b=>b.text),start.blocks.slice(1,4).map(b=>b.text));
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(ribbon+' [data-office-tab=home]');
  await mouseClick(ribbon+' [data-office-tab=home]');
  await mouseClick(action('显示格式标记'));
  await observe(mark('space'));
  await observe(mark('paragraph'));
  await mouseClick(action('编辑标记选项'));
  await observe(item('制表符')+'[aria-checked=false]');
  await mouseClick(item('段落标记'));
  await hidden(mark('paragraph'));
  await observe(mark('space'));
  await shot('docx-t072-reopened');
  record('docx-mark-and-paint-options',name,{shading:shade(saved,1),borders:saved.blocks[1].directParagraphFormat.borders});
  passed('DOCX-T072-category-memory','DOCX-T081-082-theme-shading','DOCX-T084-between-borders');
}
