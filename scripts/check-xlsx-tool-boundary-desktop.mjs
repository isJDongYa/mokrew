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
// MOKREW_XLSX_SCENARIO_ONLY=1 MOKREW_XLSX_SCENARIO=toolBoundary node scripts/check-desktop.mjs
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

export const toolBoundaryFixtures=['xlsx-01-operations-workbook.xlsx'];
const imageExclusions={
  zh:['图片转 PDF','图片转为文档','图片转为 PPT','提取卡证','批量矫正','批量抠图','批量加文字','批量加水印','一键清晰','文本修复',
    '人像 · 柔和','放大 2 倍','放大 4 倍','单图抠图','局部消除','定稿列表','JS 宏编辑器','宏录制','加载项商店','开发工具','XBM','XPM','ICO 格式'],
  en:['Pictures to PDF','Convert images to a document','Convert images to slides','Extract card fields','Straighten pictures','Mask pictures',
    'Add watermarks','Sharpen','Document contrast','Soften','Enlarge 2×','Enlarge 4×','Cut out picture','Remove a region',
    'Finalized files','Macro editor','Record macro','Add-in store','Developer tools','XBM','XPM','ICO format'],
};
export async function checkImageBoundary(ctx){return checkToolBoundary({...ctx,imageScope:true})}
export async function checkToolBoundary({project,host,activeDocument,evaluate,until,resize,openOffice,hit,ui,shot,call,passed,imageScope}){
  // Replace only the harness's disposable workspace copy, before opening it.
  const path=join(project,toolBoundaryFixtures[0]);
  const runtime=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
  const {createEmptyXlsxDocumentSession:blank}=await import(pathToFileURL(runtime));
  const book=blank(toolBoundaryFixtures[0],{preview:false});
  book.apply({kind:'workbook.addSheet',name:'Locked'});
  const sheetId=book.ast().workbook.sheets.at(-1).id;
  book.apply({kind:'sheet.setProtection',sheetId,protection:{sheet:true}});
  const bytes=Buffer.from(book.serialize());
  book.close();
  writeFileSync(path,bytes);
  await resize(1810,980);
  await openOffice(toolBoundaryFixtures[0],'.worksheet-grid:not([hidden])');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const initial=await status();
  assert.equal(initial.dirty,false);
  const open=selector=>evaluate('Boolean('+ui(selector)+'?.getClientRects().length)');
  const field='.sheet-command-field input';
  const check=async state=>{
    assert.equal(await evaluate('"sheetCapture" in window.mokrew'),false);
    const labels=await evaluate(`Array.from(document.querySelectorAll('.document-ribbon button,[role="menuitem"]')).flatMap(n=>[n.ariaLabel,n.innerText]).join(' ')`);
    assert.doesNotMatch(labels,/截屏|截图取字|区域截图|提取身份信息|Screen capture|Extract ID details|Capture text|Custom region/iu);
    if(imageScope)for(const phrase of Object.values(imageExclusions).flat())assert.ok(!labels.includes(phrase),state+' contains '+phrase);
    console.log('Boundary',state);
  };
  if(await open('.worksheet-formula-editing'))await hit('read mode','.document-mode[aria-label="只读"]');
  await until(()=>open('.document-mode[aria-label="编辑"]'),'reader');
  assert.equal(await open('.worksheet-formula-editing'),false);
  await check('reading');
  await shot('tool-boundary-reader');
  await evaluate('localStorage.setItem("mokrew:sheet:capture-hide","1")');
  await hit('edit','.document-mode[aria-label="编辑"]');
  await until(()=>open(field),'command search');
  const start=await status();
  assert.equal(start.dirty,false);
  const search=async (lang,locked)=>{
    const zh=lang.startsWith('zh');
    const state=(zh?'zh':'en')+(locked?'-locked':'-blank');
    const phrases=imageScope?imageExclusions[zh?'zh':'en']:zh?['截屏','截图取字','区域截图','提取身份信息']:['Screen capture','Extract ID details','Capture text','Custom region','Hide window during capture'];
    await until(()=>open(field),'search field '+state);
    await check(state);
    await hit('search commands',field);
    await until(()=>open('.menu.office-command-search'),'open command search');
    for(const [i,q] of [zh?'冻结窗格':'Freeze panes',...phrases].entries()){
      await evaluate('((n)=>{n.value='+JSON.stringify(q)+';n.dispatchEvent(new Event("input",{bubbles:true}))})('+ui(field)+')');
      const result=await evaluate('Array.from(document.querySelectorAll(".menu.office-command-search .office-command-result")).map(n=>n.ariaLabel)');
      console.log(state,q,result);
      if(!i)assert.ok(result.includes(q));
      else{
        assert.deepEqual(result,[]);
        assert.ok(await open('.menu.office-command-search .office-command-empty'));
      }
      if(i===1)await shot('tool-boundary-'+state);
    }
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await until(async()=>!await open('.menu.office-command-search'),'close command search');
  };
  const change=async name=>{
    await hit(name,'.worksheet-tab[aria-label="'+name+'"]');
    await until(()=>evaluate(ui('.worksheet-tab[aria-selected="true"]')+'?.ariaLabel==='+JSON.stringify(name)),'switch to '+name);
    await until(()=>evaluate(ui('.worksheet-formula-input')+'?.readOnly==='+String(name==='Locked')),'formula input lock');
  };
  const first=await evaluate(ui('.worksheet-tab')+'.ariaLabel');
  await change(first);
  await search('zh-CN',false);
  await change('Locked');
  await search('zh-CN',true);
  await host.runtime.dispatch('settings.set',{values:{appearance:{language:'en-US'}}});
  await until(()=>evaluate('document.documentElement.lang==="en-US"'),'English workbench');
  await search('en-US',true);
  await change(first);
  await search('en-US',false);
  await host.runtime.dispatch('settings.set',{values:{appearance:{language:'zh-CN'}}});
  await until(()=>evaluate('document.documentElement.lang==="zh-CN"'),'restore Chinese for the desktop harness');
  const end=await status();
  assert.equal(end.dirty,false);
  assert.equal(end.revision,start.revision);
  console.log('Unmodified',initial.revision,start.revision,end.revision);
  assert.deepEqual(readFileSync(path),bytes);
  if(!imageScope)passed('X01','X02','X03','X04','X23');
}
