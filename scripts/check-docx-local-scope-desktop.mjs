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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { localReviewProvider } from './check-docx-review-assistance-desktop.mjs';
import { monitorLocalWriting } from './check-docx-local-writing-desktop.mjs';
import { clickWordRibbon } from './docx-ribbon-controls.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { localDocxDriver, localWordFixtures, paperFormatFixtures, paperPictureFixtures } from './check-docx-visual-desktop.mjs';

export const localScopeFixtures = [localWordFixtures[0], paperFormatFixtures[7], paperPictureFixtures[0]];
const ribbon = '.document-ribbon:not([hidden])';
const search = '.office-command-search';
const forbidden = /翻译|校对与翻译|AI\s*(写作|校对|伴写|润色)|请求建议|云文档|录制新宏|宏编辑器|加载项商店|上传至云|跨端分享|发送电子邮件|在线模板|Proofread and translate/iu;
const excluded = ['AI 助手', 'AI 校对', '校对与翻译', '翻译', 'AI 伴写', '云文档', '在线模板', '录制新宏', '宏编辑器', '跨端分享'];
const blocked = ['运行宏', '宏安全性', '加载项'];
const retained = ['拼写检查', '字数统计', '复制选区'];

// Optional extra terms come from the design inventory. Query the rendered search
// box, never execute a match. A name collision alone is not a failed assertion.
export async function checkDocxLocalScope(context) {
  const { evaluate, mouseClick, passed, project, resize, shot, toggleMax, ui, until } = context;
  const { clickGlyph, line, observe, press, record, scenario, select, status } = localDocxDriver(context);
  const [body, table, picture] = localScopeFixtures;
  const terms = process.env.MOKREW_DOCX_SCOPE_TERMS ? JSON.parse(readFileSync(process.env.MOKREW_DOCX_SCOPE_TERMS, 'utf8')) : [];
  assert.ok(Array.isArray(terms) && terms.every(s => typeof s === 'string' && s.trim()));
  const queries = [...new Set([...excluded, ...blocked, ...retained, ...terms])];
  const evidence = {};
  const idle = () => evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  async function inspect(name, target, width) {
    const before = readFileSync(join(project,name));
    const original = await status();
    const tabs = await evaluate(`Array.from(document.querySelectorAll('${ribbon} [role=tab][data-office-tab]'), b=>b.dataset.officeTab)`);
    assert.ok(tabs.includes('review') && tabs.includes('home'), tabs.join(','));
    const entry = evidence[target] = {name, width, commands:{}, queries:{}};
    // Read every active tab's controls, including controls currently condensed
    // into a compact group. Test their actual disabled state separately.
    for (const tab of tabs) {
      const selector = ribbon+' [data-office-tab='+JSON.stringify(tab)+']';
      await evaluate(ui(selector)+'.click()');
      await observe(selector+'[aria-selected=true]');
      await idle();
      const controls = await evaluate(`Array.from(document.querySelectorAll('${ribbon} [data-office-command]'), b=>({
        label:b.dataset.officeCommand, id:b.dataset.officeCommandId, disabled:b.matches(':disabled'),
        shown:!!b.getClientRects().length&&!b.closest('[inert],[hidden]')
      }))`);
      assert.ok(controls.length, target+' '+tab);
      assert.deepEqual(controls.filter(c=>forbidden.test(c.label)||forbidden.test(c.id)), [], target+' '+tab);
      entry.commands[tab] = controls;
    }
    await mouseClick(ribbon+' .office-command-launcher');
    await observe(search+' input:focus');
    // Chunk queries to let the renderer handle layout and messages on long runs.
    for (let offset=0; offset<queries.length; offset+=32) {
      const rows = await evaluate(`(()=>{
        const input = document.querySelector('${search} input');
        return ${JSON.stringify(queries.slice(offset,offset+32))}.map(term=>{
          input.value=term;
          input.dispatchEvent(new Event('input',{bubbles:true}));
          const matches = Array.from(document.querySelectorAll('${search} .office-command-result'), item=>({
            label:item.ariaLabel, group:item.querySelector('small')?.textContent,
            disabled:item.disabled, reason:item.getAttribute('aria-description')||undefined
          }));
          if (!matches.length && !document.querySelector('${search} .office-command-empty')) throw new Error('no search response');
          return [term,matches];
        });
      })()`);
      for (const [term,matches] of rows) {
        entry.queries[term] = matches;
        assert.deepEqual(matches.filter(m=>forbidden.test(m.label)), [], target+' '+term);
        if (excluded.includes(term)) assert.deepEqual(matches, [], term);
        if (blocked.includes(term)) {
          const exact = matches.filter(m=>m.label===term);
          assert.ok(exact.length && exact.every(m=>m.disabled && m.reason), JSON.stringify(matches));
        }
        if (retained.includes(term)) assert.ok(matches.some(m=>m.label===term), term);
      }
    }
    assert.equal(Object.keys(entry.queries).length, queries.length);
    await press('Escape','Escape',27);
    await until(()=>evaluate('!'+ui(search)), 'leave search');
    await idle();
    await shot('docx-local-scope-'+target);
    const current = await status();
    for (const key of ['revision','dirty','cursor']) assert.equal(current[key], original[key], key);
    assert.deepEqual(readFileSync(join(project,name)), before);
  }
  await resize(1920,980);
  await scenario(body);
  await clickGlyph(line('E0000004'),2);
  await inspect(body,'body',1920);
  await resize(860,900);
  await select(line('E0000004'),line('E0000004'),0,3,true);
  await inspect(body,'selected',860);
  await toggleMax(false);
  await resize(1920,980);
  await scenario(table);
  await clickGlyph(line('E0000004'),2);
  await observe(ribbon+' [data-office-tab="table-style"]');
  await inspect(table,'cell',1920);
  await toggleMax(false);
  await scenario(picture);
  const image = '.document-body .office-page [data-word-picture="1"]';
  await observe(image);
  await evaluate(ui(image)+'.scrollIntoView({block:"center"})');
  await mouseClick(image);
  await observe(image+'[data-selected]');
  await observe(ribbon+' [data-office-tab="picture"]');
  await inspect(picture,'picture',1920);
  if (context.captureNativeMenu) {
    const file = join(context.savedChecklistSamples, 'docx-native-menu.json');
    const menu = JSON.parse(readFileSync(file, 'utf8'));
    const flatten = entries => entries.flatMap(item => [item, ...flatten(item.children)]);
    const native = flatten(menu);
    assert.deepEqual(native.filter(item => forbidden.test(item.label)), []);
    if (process.platform === 'darwin') assert.ok(native.some(item => item.role === 'copy'), 'missing Edit > Copy');
  }
  record('docx-local-scope',null,evidence);
  passed('DOCX-local-command-surfaces');
  await toggleMax(false);
  await resize(1280,900);
}

// Exercise the DOCX entry points which are not represented by a search result.
export async function checkLocalMenus(context) {
  const {evaluate,host,resize,shot,toggleMax,mouseClick,ui,call,until,project,passed}=context;
  const d=localDocxDriver(context);
  const [body,grid]=localScopeFixtures;
  const mock=await localReviewProvider(host);
  const clipboard=await installMemoryClipboard(context);
  const log={};
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  const esc=async()=>{await d.press('Escape','Escape',27);await idle()};
  const menu='.overlay-layer [role^="menuitem"]';
  const status='.editor-status .word-count-status';
  const extra=/提问|润色|续写|扩写|生成式|同义词|转编号|识别公式|AI\s*(朗读|听记|生成|格式|美化|排版)|发送邮件|邮箱配置|查重|上传原稿|合同助手|购买|会员|录制.*宏|安装.*插件|在线服务/iu;
  const probe=async(key,root,required=[])=>{
    await idle();
    const rows=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(root)+'),b=>({label:b.ariaLabel||b.dataset.officeCommand||b.title||b.innerText,disabled:b.disabled,shown:!!b.getClientRects().length&&!b.closest("[hidden],[inert]")}))');
    assert.ok(rows.some(r=>r.shown),key);
    log[key]=rows;
    assert.deepEqual(rows.filter(row=>forbidden.test(row.label)||extra.test(row.label)),[],key);
    for(const label of required)assert.ok(rows.some(r=>r.label===label && r.shown),key+' '+label+' '+JSON.stringify(rows));
    await shot('scope-'+key);
  };
  const right=async point=>{
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{
      type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await idle();
  };
  const tab=async name=>{
    const selector=ribbon+' [data-office-tab="'+name+'"]';
    await mouseClick(selector);await d.observe(selector+'[aria-selected=true]');await idle();
  };
  const open=async label=>{
    await clickWordRibbon(context,'button[aria-label="'+label+'"]');
    await d.observe(menu);await idle();
  };
  try {
    await resize(1920,980);
    await monitorLocalWriting(evaluate);
    for(const name of [body,grid]){
      const path=join(project,name),before=readFileSync(path);
      await d.scenario(name);
      const initial=await d.status();
      const first=d.line('E0000004');
      const point=await d.clickGlyph(first,2);
      if(name===body){
        await mouseClick(ribbon+' .office-file-menu');await d.observe(menu);
        await probe('file',menu,['文档属性']);await esc();
        await right(await context.mousePoint(status));
        await probe('status',menu+',.editor-status > :not([hidden])');
        await esc();
        await mouseClick('.editor-status .word-proofing-status');
        await d.observe('.form-popover');
        await probe('language','.form-popover input,.form-popover button');
        await esc();
        const header=d.line('E0000000');
        assert.equal(await d.select(header,header,2,9,true),'观测站运行手册');
        const bar='.word-selection-toolbar:not([hidden])';
        await d.observe(bar);
        await probe('title',bar+' [aria-label]',['加粗','复制','粘贴']);
        const range=await evaluate('(()=>{const r=getSelection().getRangeAt(0).getBoundingClientRect(),b='+ui(bar)+'.getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2,gap:Math.max(r.top-b.bottom,b.top-r.bottom),bar:b.toJSON()}})()');
        log.titlePosition=range;
        assert.ok(range.gap>=-1,JSON.stringify(range));
        await right({x:range.x,y:range.y});
        await d.observe(menu);
        await probe('titleRight',menu+',.menu-with-toolbar [aria-label]',['复制']);
        await esc();
        assert.equal(await evaluate('getSelection().toString()'),'观测站运行手册');
        await d.clickGlyph(first,2);
        await tab('insert');await open('插入公式选项');
        await probe('math',menu,['插入公式','插入LaTeX','公式结构库','线性输入','数学公式','物理公式','化学公式','我的收藏','管理收藏']);await esc();
        await tab('review');
        await probe('review',ribbon+' [data-office-command]',['拼写检查']);
      } else {
        await right(point);await d.observe(menu);
        await probe('cellRight',menu+',.menu-with-toolbar [aria-label]',['表格快捷工具','表格样式','粘贴']);await esc();
        await tab('table');await open('自动调整');
        await probe('tableFit',menu);await esc();
        await tab('table-style');
        await probe('tableStyle',ribbon+' [data-office-command]');
      }
      await idle();
      const end=await d.status();
      for(const key of ['revision','dirty','cursor'])assert.equal(initial[key],end[key],key);
      assert.deepEqual(readFileSync(path),before);
      log[name]={before:initial.revision,after:end.revision,cursor:end.cursor,dirty:end.dirty};
      await toggleMax(false);
    }
    log.bridge=await evaluate('Object.keys(window.mokrew||{}).sort()');
    log.monitor=await evaluate('({actions:window.docxLocalWriting.actions,blocked:window.docxLocalWriting.blocked})');
    log.requests=mock.requests;
    assert.deepEqual(log.bridge.filter(key=>/translate|mailSender|modelReview|macroHost|transcribe|generateText/i.test(key)),[]);
    assert.deepEqual(log.monitor.blocked,[]);
    assert.deepEqual(log.requests,[]);
    passed('DOCX local file, title, status, equation and table controls');
  } finally {
    d.record('docx-local-menus',null,log);
    mock.close();
    await evaluate('window.docxLocalWriting?.restore();delete window.docxLocalWriting');
    await clipboard.dispose();
  }
}
