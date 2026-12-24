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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {editReady} from './check-pdf-core-metrics-desktop.mjs';
import {exposePdfRibbonCommand,key} from './check-pdf-local-desktop.mjs';

const file='pdf-25-release-review-redaction-marks.pdf';
export const pdfLocalHelpFixtures=[file];
export async function checkPdfLocalHelp(ctx) {
  const {call,ui,evaluate,until,hit,shot,project,host,activeDocument}=ctx;
  const original=readFileSync(join(project,file));
  await editReady(ctx,file,1);
  const id=await activeDocument();
  const network=async offline=>call('Network.emulateNetworkConditions',{offline,latency:0,downloadThroughput:-1,uploadThroughput:-1});
  await call('Network.enable');
  await network(true);
  try {
    await until(()=>evaluate('!navigator.onLine'),'take this renderer offline');
    const check=async(name,expected,tag)=>{
      let command=await exposePdfRibbonCommand(ctx,name);
      await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
      if(!await evaluate('Boolean('+ui(command)+'?.offsetWidth)'))command=await exposePdfRibbonCommand(ctx,name);
      const point=await evaluate(`(()=>{
        const button=${ui(command)};
        if(button.getAttribute('aria-keyshortcuts')!=='F1'||!button.dataset.hint.includes('F1 离线帮助'))throw Error('no local tool shortcut');
        button.focus({preventScroll:true});
        const rect=button.getBoundingClientRect();
        return {x:rect.left+rect.width/2,y:rect.top+rect.height/2};
      })()`);
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
      const popup=command.startsWith('.office-group-popup');
      if(!popup){
        await until(()=>evaluate(ui('.workbench-hint[role=tooltip]')+'?.textContent.includes("F1 离线帮助")'),'visible shortcut on tooltip');
        await shot('pdf-help-tooltip-'+tag);
      }
      await until(()=>evaluate('!!'+ui(command)),'command present on F1 '+name);
      await key(ctx,'F1',112);
      const selector='dialog.pdf-local-help[open]';
      const text=await until(()=>evaluate(ui(selector)+'?.textContent'),'open local help for '+name);
      console.log('offline',name,popup?'collapsed group':'tooltip',text);
      assert.match(text,expected);
      assert.equal(await evaluate(ui(selector)+'.querySelector("a,iframe,webview,object")'),null);
      await shot('pdf-offline-help-'+tag);
      await key(ctx,'Escape',27);
      await until(()=>evaluate('!'+ui(selector)),'dismiss help');
      if(popup)await until(()=>evaluate('!document.querySelector(".office-group-popup")&&document.activeElement?.matches(".office-group-trigger,.office-group-overflow")'),'restore collapsed group focus');
      else await until(()=>evaluate('document.activeElement==='+ui(command)),'restore command focus');
    };
    await check('在页上添加文字',/可编辑 PDF.*输入文字.*保存后.*页面正文/u,'text');
    await check('擦除区域',/实色矩形.*可提取.*保护/u,'erase');
    await hit('open tools','.document-ribbon [role=tab][aria-label="工具"]');
    await check('页面截图',/允许复制.*PNG.*144 dpi.*不修改原件/u,'capture');
    assert.equal(await activeDocument(),id);
    assert.equal((await host.runtime.dispatch('document.status',{id})).cursor,0);
    assert.deepEqual(readFileSync(join(project,file)),original);
  } finally {
    await network(false);
    await call('Network.disable');
  }
}
