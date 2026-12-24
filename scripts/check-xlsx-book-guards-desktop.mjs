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
import {unzipSync,strFromU8} from 'fflate';
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {homeFixtures,homeTools} from './check-xlsx-home-tools-desktop.mjs';

export const guardFixtures=homeFixtures;
export const macroFixtures=['xlsx-44-legacy-macrosheet-identities.xlsm'];
export async function checkBookGuard(ctx) {
  const [name]=guardFixtures;
  const {click,esc,shown,tool,wait,gone,grid,bar,field,select,roundtrip,prove,finish,read,shot,text,status}=await homeTools(ctx,'book-guard');
  const mark='.worksheet-final',confirm='.form-popover button[type=submit]';
  const review='.document-ribbon [data-office-tab=review]';
  const open=async()=>{await click(review);await click(tool('标记为最终状态'));await wait(confirm)};
  const before=await status();
  await open();await esc();await gone(confirm);
  assert.equal((await status()).revision,before.revision);
  await open();await click(confirm);await wait(mark);await gone(field);
  assert.match(await text(mark),/已定稿/u);
  await roundtrip(false,true,async()=>shown(mark));
  await shot('book-remarked');
  await ctx.saveDocument();
  const marked=join(ctx.project,name);
  if(ctx.savedChecklistSamples)copyFileSync(marked,join(ctx.savedChecklistSamples,'marked.xlsx'));
  await ctx.reopenSavedOffice(name,grid);await wait(mark);await gone(field);
  const banner=await text(mark);
  assert.match(banner,/已定稿/u);
  await shot('book-marked');
  if(!await shown(mark+' button'))await click('.document-mode[aria-label="编辑"]');
  await click(mark+' button[aria-label="仍然编辑"]');await gone(mark);await wait(field);
  await roundtrip(true,false,async()=>shown(mark));
  const current=async()=>String((await read()).C5.value);
  const old=await current();
  await select('C5');await ctx.pressEnter(bar,'35');
  await roundtrip(old,'35',current);
  await prove('U-H18',{banner,cancelled:before.revision,old,resumed:await current()});
  await prove('X25',{banner,old,resumed:await current()});
  await shot('book-resumed');
  await finish(async()=>{
    await gone(mark);assert.equal(await current(),'35');
    return {final:await shown(mark),value:await current()};
  });
}

export async function checkLocalMacros(ctx) {
  const [name]=macroFixtures;
  const parts=()=>unzipSync(readFileSync(join(ctx.project,name)));
  const original=parts();
  const {click,grid,bar,select,preview,read,shot,until,text,prove,finish,roundtrip}=await homeTools(ctx,'inert-macros',name);
  const current=async()=>(await preview('workbench')).workbook;
  const tab=title=>'.worksheet-tab[aria-label='+JSON.stringify(title)+']';
  const blocked=async()=>{
    const book=await current();
    assert.equal(book.identity,'xlsm');
    const sheets=book.sheets.slice(-2);
    assert.deepEqual(sheets.map(x=>[x.kind,x.macroLocale,x.capabilities.execution]),
      [['macroSheet','local','blocked'],['macroSheet','international','blocked']]);
    return sheets;
  };
  const macros=await blocked();
  const notices=[];
  for(const [title,notice] of [['Historical records','宏处于停用状态'],['International records','旧式宏表']]){
    await click(tab(title));
    const banner='.worksheet-special[data-sheet-kind="macroSheet"]';
    await until(async()=>await text(banner).then(s=>s.includes(notice),()=>false),notice);
    notices.push(await text(banner));await shot('blocked-'+title.split(' ')[0]);
  }
  await click(tab('Retention readings'));
  await until(()=>ctx.evaluate('Boolean('+ctx.ui(grid)+')'),'ordinary sheet');
  const value=async()=>String((await read()).B3.value);
  const old=await value();
  await select('B3');await ctx.pressEnter(bar,'84');await roundtrip(old,'84',value);
  await prove('X26',{old,notices,disabled:macros.map(x=>x.partPath)});
  await finish(async()=>{
    const sheets=await blocked();
    const after=parts();
    for(const path of sheets.map(x=>x.partPath)){
      assert.ok(original[path]?.length);
      assert.deepEqual(after[path],original[path]);
    }
    assert.match(strFromU8(after['[Content_Types].xml']),/sheet\.macroEnabled\.main\+xml/u);
    assert.equal(await value(),'84');
    return {identity:'xlsm',inert:sheets.map(x=>x.partPath),B3:await value()};
  });
}
