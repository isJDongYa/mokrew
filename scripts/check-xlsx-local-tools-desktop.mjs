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
// MOKREW_XLSX_SCENARIO_ONLY=1 MOKREW_XLSX_SCENARIO=localTools node scripts/check-desktop.mjs
import assert from 'node:assert/strict';
import {setTimeout as delay} from 'node:timers/promises';
export const localToolsFixtures=['xlsx-97-native-worksheet-images.xlsx'];
export async function checkLocalTools({resize,openOffice,hit,until,ui,call,host,activeDocument,evaluate,pressEnter,passed,shot}){
  await resize(1810,980);
  await openOffice(localToolsFixtures[0],'.worksheet-grid:not([hidden])');
  const name='.worksheet-formula-editing > input:first-child';
  const visible=selector=>evaluate('Boolean('+ui(selector)+')');
  if(!await visible(name))await hit('edit','.document-mode[aria-label="编辑"]');
  await until(()=>visible(name),'editable sheet');
  await pressEnter(name,'D5');
  await until(()=>visible('.worksheet-grid:not([hidden]) td[data-cell="D5"].worksheet-active-cell'),'cell D5');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const start=await status();
  const escape=async()=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await delay(120);
  };
  const popup='dialog[open],.sheet-local-dialog[role=dialog]';
  const check=async selector=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(selector)+')).filter(n=>n.getBoundingClientRect().width>0).map(n=>({name:n.ariaLabel,text:n.innerText,overflow:n.scrollWidth-n.clientWidth}))');
  const tab=async id=>{
    await hit(id,'.document-ribbon [data-office-tab="'+id+'"]');
    await delay(200);
    const ribbon=await check('.document-ribbon');
    assert.ok(ribbon.length);
    assert.doesNotMatch(ribbon[0].text,/截图与取字|截屏|屏幕截图/);
    assert.equal(await evaluate('"sheetCapture" in window.mokrew'),false);
    assert.doesNotMatch(ribbon[0].text,/会员|\bVIP\b/iu);
    console.log('Ribbon',id,ribbon[0].text.slice(-310).replaceAll('\n',' '));
    await shot('local-tools-'+id);
  };
  const menu=async(label,names)=>{
    await hit(label,'.document-ribbon button[aria-label="'+label+'"]:not(:disabled)');
    const list=await check('[role=menu]');
    const active=list.at(-1);
    assert.ok(active,label+' opens');
    assert.ok(active.overflow<=1,label+' has a horizontal scrollbar');
    assert.doesNotMatch(active.text,/会员|\bVIP\b/iu);
    for(const name of names)assert.ok(active.text.includes(name),label+' → '+name+' in '+active.text);
    assert.doesNotMatch(active.text,/批量编辑|图片美化|批量矫正|批量抠图|批量加文字|批量加水印|图片转 ?PDF|图片转为文档|图片转为 PPT|提取卡证/iu);
  };
  const launch=async(label,item,expect=item)=>{
    await menu(label,[item]);
    await hit(item,'[role=menu] button[aria-label="'+item+'"]:not(:disabled)');
    await until(()=>visible(popup),'opening '+item);
    await delay(300);
    const dialogs=await check(popup);
    const dialog=dialogs.at(-1);
    assert.ok(dialog?.name?.includes(expect)||dialog?.text?.includes(expect),JSON.stringify(dialog)?.slice(0,180));
    assert.ok(dialog.overflow<=1,item+' has a horizontal scrollbar ('+dialog.overflow+')');
    assert.doesNotMatch(dialog.text,/会员|\bVIP\b/iu);
    console.log('Opened',label,item);
    await escape();
    await until(async()=>!await visible(popup),'close '+item);
  };
  await tab('tools');
  await launch('图片识别','图片提取文字');
  await launch('批量插图','批量插图 · 嵌入单元格');
  await launch('批量插图','输出单元格为图片');
  await launch('图片导出','批量导出并改格式');
  await launch('图片识别','图片转为表格');
  await launch('批量处理','旋转所有图片');
  await launch('便捷公式','条件判断');
  await launch('整表拆分与合并','按整表合并文档');
  await launch('文件转换','压缩工作簿');
  await tab('home');
  await launch('清除','删除图片及文本框','删除对象');
  await menu('清除',['清除全部','清除格式','清除内容','清除数据(保留公式)','清除公式(仅保留值)','清除重复值',
    '清除错误值','清除数据验证','清除批注','选择性清除','清除特殊字符','清除部分文本','删除图片及文本框']);
  await shot('local-tools-clear');
  assert.equal(await evaluate('document.querySelector(\'[role=menu] [aria-label="清除批注"]\').disabled'),true);
  await escape();
  await tab('formulas');
  await menu('便捷公式',['条件判断','条件统计','算式求值','合并内容','计算日期差','计算排名','查找录入']);
  await shot('local-tools-formula-menu');
  await escape();
  await launch('便捷公式','查找录入');
  await tab('data');
  await menu('填充',['插入文本']);
  await hit('insert text','[role=menu] [aria-label="批量插入文本到单元格"]');
  const actions=(await check('[role=menu]')).at(-1);
  assert.ok(['开头','中间','结尾'].every(key=>actions.text.includes(key)),actions.text);
  await shot('local-tools-insert-text');
  await escape();if(await visible('[role=menu]'))await escape();
  await tab('insert');
  await menu('图片',['批量插图 · 嵌入单元格','批量插图 · 浮于单元格']);
  await hit('floating pictures','[role=menu] [aria-label="批量插图 · 浮于单元格"]');
  await until(()=>visible('dialog[open] [aria-label="起始单元格"]'),'floating panel');
  const field=label=>evaluate('document.querySelector(\'dialog[open] [aria-label="'+label+'"]\').value');
  await delay(170);await shot('local-tools-pictures');
  assert.equal(await field('起始单元格'),"='Image inventory'!$D$5");
  const radio=label=>evaluate('document.querySelector(\'dialog[open] [aria-label="'+label+'"]\').checked');
  assert.ok(await radio('按列竖排'));
  assert.equal(await field('行高（磅）'),'100');
  assert.ok(await radio('不做匹配'));
  await hit('use custom height','dialog[open] [aria-label="自定义"]');
  assert.ok(await evaluate(`!document.querySelector('dialog[open] [aria-label="行高（磅）"]').disabled`));
  await hit('use exact match','dialog[open] [aria-label="精确匹配"]');
  assert.ok(await evaluate(`document.querySelector('dialog[open] [aria-label="图片名区域"]').checkVisibility()`));
  await hit('stack pictures','dialog[open] [aria-label="悬浮叠放"]');
  assert.ok(await evaluate(`!document.querySelector('dialog[open] [aria-label="图片名区域"]').checkVisibility()`));
  await escape();
  await hit('select survey picture','.worksheet-drawing[data-drawing-name="Survey photo to replace"]');
  await hit('contextual tab','.document-ribbon [role=tab][aria-label="图片工具"]');
  await menu('批量处理',['批量导出','批量调整','图片颜色']);await escape();
  await menu('图片识别',['图片提取文字','图片转为表格']);await escape();
  await hit('picture compression','.document-ribbon button[aria-label="图片压缩"]');
  await until(()=>visible('dialog[open] [aria-label="压缩方式"]'),'compression panel');
  assert.equal(await field('压缩方式'),'compress');
  assert.equal(await field('分辨率'),'150');
  const choices=await evaluate(`[...document.querySelectorAll('dialog[open] input[type=checkbox][aria-label^="选择 "]')].map(c=>c.checked)`);
  assert.deepEqual(choices,[true,false]);
  const info=(await check('dialog[open]')).at(-1);
  assert.ok(info.text.includes('120 × 64')&&info.overflow<=1,info.text);
  await shot('local-tools-compression');
  await escape();
  await hit('select second picture','.worksheet-drawing[data-drawing-name="Shared source control"]');
  await hit('picture tab for second object','.document-ribbon [role=tab][aria-label="图片工具"]');
  await hit('compress second picture','.document-ribbon button[aria-label="图片压缩"]');
  await until(()=>visible('dialog[open] [aria-label="压缩方式"]'),'second compression panel');
  assert.deepEqual(await evaluate(`[...document.querySelectorAll('dialog[open] input[type=checkbox][aria-label^="选择 "]')].map(c=>c.checked)`),[false,true]);
  await escape();
  assert.equal((await status()).revision,start.revision);
  passed('XLSX local tool menus, dialogs, no edits on cancel');
}
