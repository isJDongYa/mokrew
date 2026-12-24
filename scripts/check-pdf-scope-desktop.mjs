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
import { benchTab, hash, press } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';

export const pdfScopeFixtures=['pdf-02-page-boxes-rotation-labels.pdf','pdf-77-calibrated-rectilinear-measurement.pdf'];
const outside=/隐藏窗口|隐藏工作台|跨窗口|独立截图|屏幕截图|发票|票号|票据|定稿列表|定稿记录|椭圆截图|圆角矩形截图|多边形截图|自定义区域截图|证件拼版|试卷拼版|锐化|提高图片清晰度|拼接长图|OFD|DWG|DXF|CAD/iu;
const tabs=['开始','编辑','页面','批注','工具','填写并签名','保护','转换'];
export async function checkPdfScopeDesktop(ctx) {
  const {resize,hit,call,openOffice,activeDocument,toggleMax,project,savedChecklistSamples:dir,ui,evaluate,until,shot,host}=ctx;
  const report=[];
  await resize(1460,980);
  const inventory=async(name,root,needed=[])=>{
    const entries=await until(()=>evaluate(`(()=>{
      const root=${ui(root)};
      if(!root)return;
      const result=Array.from(root.querySelectorAll('button,[role=menuitem],select,option,input'),node=>{
        const label=node.getAttribute('aria-label')||node.title||node.textContent;
        return {label,disabled:node.disabled||node.getAttribute('aria-disabled')==='true',visible:!!node.offsetWidth};
      }).filter(item=>item.label);
      return result.length && result;
    })()`),'read mounted PDF controls in '+name);
    report.push({name,entries});
    writeFileSync(join(dir,'pdf-scope.json'),JSON.stringify(report,null,2));
    const labels=entries.map(item=>item.label).join('\n');
    assert.doesNotMatch(labels,outside);
    for(const expected of needed)assert.match(labels,expected);
    if(name!=='file tree')await shot('scope-'+report.length);
  };
  const closeMenu=async()=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await until(()=>evaluate('!document.querySelector("[role=menu]:not([hidden])")'),'dismiss the active menu');
  };
  await until(()=>evaluate('!!'+ui('.file-list')),'load the file tree');
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await inventory('file tree','[role=menu]:not([hidden])',[/新建 PDF/]);
  await closeMenu();
  for(const [index,file] of pdfScopeFixtures.entries()){
    if(index)await toggleMax(false);
    const path=join(project,file),original=readFileSync(path);
    await openOffice(file,'.pdf-stage canvas.pdf-page');
    const id=await activeDocument();
    const state=()=>host.runtime.dispatch('document.status',{id});
    if((await state()).mode==='edit'){
      await hit('inspect the original reading surface','button.document-mode[aria-label="只读"]');
      await until(()=>evaluate('!!'+ui('.document-reading-controls:not([hidden])')),'switch to reading');
    }
    const before=await state();
    const snapshot=await host.runtime.dispatch('document.preview',{id,page:1});
    const {pageCount,pages}=snapshot.content;
    assert.ok(pageCount>0 && pages[0].width>0 && pages[0].height>0);
    report.push({file,sha256:hash(original),pageCount,width:pages[0].width,height:pages[0].height,rotation:pages[0].rotation});
    await inventory(file+' reading','.document-reading-controls:not([hidden])',[/页面截图/]);
    await hit('open the PDF editor','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('!!'+ui('.document-ribbon [role=tab]')),'render PDF tools');
    const editing=await state();
    assert.equal(editing.cursor,before.cursor);
    assert.equal(editing.dirty,false);
    await press(ctx,'.office-file-menu');
    await inventory(file+' file','[role=menu]:not([hidden])',[/文档定稿/]);
    await closeMenu();
    for(const tab of tabs) {
      await benchTab(ctx,tab);
      const expected=tab==='工具'?[/页面截图/]:tab==='转换'?[/Word/,/Excel/,/PowerPoint/,/图像转 PDF/]:tab==='页面'?[/插入/,/合并/]:[];
      await inventory(file+' '+tab,'.document-ribbon',expected);
    }
    assert.equal((await state()).revision,editing.revision);
    assert.equal((await state()).cursor,before.cursor);
    assert.equal((await state()).dirty,false);
    assert.deepEqual(readFileSync(path),original);
  }
}
