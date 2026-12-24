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
import { createHash } from 'node:crypto';
import { readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t300Fixtures = [
  'docx-01-operations-handbook.docx',
  'docx-06-content-controls.docx',
  'docx-76-protected-inspection-form.docx',
];
const digest = value => createHash('sha256').update(value).digest('hex');
const hash = path => digest(readFileSync(path));
const ribbon = '.document-ribbon:not([hidden])';
const tab = name => ribbon+' [role=tab][data-office-tab="'+name+'"]';
const command = name => ribbon+' button[data-office-command][aria-label="'+name+'"]';
const search = '.office-command-search';
const form = '.form-popover';
const paper = '.document-body .office-page';
const control = id => paper+' [data-word-control-id$=":'+id+'"]';
const reasons = {
  '运行宏':'Mokrew 不执行文档中的宏。',
  '宏安全性':'Mokrew 不修改系统的宏安全策略。',
  '加载项':'本地编辑器不加载外部插件。',
};

export async function checkDocxT300(context) {
  const { evaluate, mediaFixture, passed, project, resize, shot, toggleMax, ui, until, valueOf } = context;
  const [book, controls, protectedForm] = t300Fixtures;
  const sources = t300Fixtures.map(name=>join(mediaFixture,'__echoink_document_fixtures__','docx',name));
  const originals = sources.map(hash);
  const verifyCopies = () => {
    for (const [i,name] of t300Fixtures.entries()) {
      const copy = join(project,name), a = statSync(sources[i]), b = statSync(copy);
      assert.ok(a.dev!==b.dev || a.ino!==b.ino);
      assert.equal(hash(sources[i]),originals[i]);
      assert.equal(hash(copy),originals[i]);
    }
  };
  verifyCopies();
  const { click, clickGlyph, exit, idle, observe, read, record, scenario, select, status, word } =
    await setupWordRibbon(context,book);
  await resize(1960,1000);
  const exists = selector => evaluate('Boolean('+ui(selector)+')');
  const absent = selector => until(async()=>!await exists(selector),'absent '+selector);
  const state = async () => {
    const { cursor, dirty, path } = await status();
    const { blocks, contentControls, settings } = await word();
    return {cursor,dirty,disk:hash(path),ast:digest(JSON.stringify([blocks,contentControls,settings]))};
  };
  const openTools = async () => {
    await click(tab('tools'));
    await observe(tab('tools')+'[aria-selected=true]');
    await observe(command('开发工具')+':enabled');
  };
  const enterDeveloper = async () => {
    await click(command('开发工具')+':enabled');
    await observe(tab('developer')+'[aria-label="开发工具"][aria-selected=true]');
    await absent(command('开发工具'));
    await observe(command('控件设计模式')+':enabled');
  };
  const query = async label => {
    await click(ribbon+' button[aria-label="查找命令"]');
    await observe(search+' input');
    await evaluate(`(()=>{
      const input=${ui(search+' input')};
      input.value=${JSON.stringify(label)};
      input.dispatchEvent(new Event('input',{bubbles:true}));
    })()`);
    await idle();
  };
  const info = async () => {
    const result = {};
    for (const [label,reason] of Object.entries(reasons)) {
      const selector = command(label)+':disabled';
      await observe(selector);
      const data = await evaluate(`(()=>{
        const node=${ui(selector)};
        return {caption:node.innerText.trim(),hint:node.dataset.hint,title:node.title,
          description:node.getAttribute('aria-description'),visible:node.offsetWidth>0 && !node.closest('[inert]')};
      })()`);
      assert.deepEqual(data,{caption:label,hint:reason,title:reason,description:reason,visible:true});
      result[label] = data;
    }
    return result;
  };

  // Inspect disabled commands only. Guard the renderer's host request and window
  // launch paths while exercising the local help, tab switch and command search.
  const before = await state();
  await evaluate(`(()=>{
    const fetch=window.fetch, open=window.open;
    const trace=window.t300Trace={actions:[],blocked:[],restore(){window.open=open;window.fetch=fetch}};
    window.open=()=>{trace.blocked.push('window.open');return null};
    window.fetch=async (input,options)=>{
      const url=new URL(input instanceof Request?input.url:input,location.href);
      const action=url.pathname==='/api/action' && typeof options?.body==='string'
        ? JSON.parse(options.body).action : undefined;
      if(action)trace.actions.push(action);
      if(url.origin!==location.origin || /macro|plugin|add-?in|security|external|shell|install|document\.command/i.test(action??'')){
        trace.blocked.push(action || url.origin);
        throw new Error('Unexpected external or modifying request during T300');
      }
      return fetch(input,options);
    };
  })()`);
  try {
    await openTools();
    const tools = await info();
    await click(command('本地安全说明')+':enabled');
    await until(()=>evaluate('document.querySelector("#notice").textContent.includes("不执行宏")'),'local safety notice');
    const notice = await read('#notice','textContent');
    for (const part of ['不加载外部插件','不会更改系统安全策略','保留原稿','另存为 DOCX','不能保证宏、加载项或签名仍然有效']) {
      assert.ok(notice.includes(part),notice);
    }
    await shot('t300-01-tools-notice');
    await enterDeveloper();
    const developer = await info();
    await observe(command('本地安全说明')+':enabled');
    await shot('t300-01-developer');
    const disabledResults = {};
    for (const [label,reason] of Object.entries(reasons)) {
      await query(label);
      const rows = await evaluate(`[...document.querySelectorAll('.office-command-result')].map(button=>({
        disabled:button.disabled,text:button.innerText,description:button.getAttribute('aria-description')
      }))`);
      assert.equal(rows.length,2,label);
      assert.ok(rows.every(row=>row.disabled && row.description===reason && row.text.includes(reason)));
      assert.ok(rows.some(row=>row.text.includes('工具 · 宏与加载项')) && rows.some(row=>row.text.includes('开发工具 · 宏与加载项')));
      disabledResults[label] = rows;
      await shot('t300-01-disabled-'+Object.keys(disabledResults).length);
      await exit(search);
    }
    const after = await state();
    assert.deepEqual(after,before);
    const requests = await evaluate('({actions:window.t300Trace.actions,blocked:window.t300Trace.blocked})');
    assert.deepEqual(requests.blocked,[]);
    record('t300-01',book,{tools,notice,developer,disabledResults,requests,before,after});
  } finally {
    await evaluate('window.t300Trace.restore();delete window.t300Trace');
  }
  passed('DOCX-T-300 disabled macros, security and add-ins with local reasons, preservation notice and no external requests');

  await toggleMax(false);
  await scenario(controls);
  const editable = await state();
  const design = command('控件设计模式');
  const modify = command('修改控件内容');
  await openTools();
  await enterDeveloper();
  await observe(design+'[aria-pressed=false]');
  await observe(modify+':enabled');
  await observe(command('编辑下拉选项')+':enabled');
  await absent(command('填写允许编辑的控件'));
  await click(design);
  await observe(design+'[aria-pressed=true]');
  const names = ['站点编号','复核日期','状态'];
  for (const [index,name] of names.entries()) {
    const selector = control(700+index)+'[data-word-control-design="'+name+'"]';
    await observe(selector);
    assert.equal(await evaluate('getComputedStyle('+ui(selector)+').outlineStyle'),'dashed');
    assert.ok((await evaluate('getComputedStyle('+ui(selector)+',"::before").content')).includes(name));
  }
  await shot('t301-06-design');
  await click(design);
  await observe(design+'[aria-pressed=false]');
  await absent(paper+' [data-word-control-design]');
  const choices = (await word()).contentControls;
  const detail = form+' select[aria-label="内容控件"]', field = form+' input[aria-label="值"]';
  const rows = [];
  const checkTarget = async (id,type,value) => {
    const target = choices.find(c=>c.contentControlId.endsWith(':'+id));
    assert.ok(target);
    await click(modify+':enabled');
    await observe(detail);
    const current = {id:await read(detail,'value'),type:await read(field,'type'),value:await read(field,'value')};
    assert.deepEqual(current,{id:target.contentControlId,type,value});
    rows.push(current);
    await shot('t301-06-target-'+id);
  };
  await click(control(701));
  await observe('.word-date-picker input[type=date]');
  assert.equal(await read('.word-date-picker input','value'),'2026-11-25');
  await exit('.word-date-picker');
  await checkTarget(701,'date','2026-11-25');
  await valueOf(detail,choices.find(c=>c.title==='状态').contentControlId);
  assert.equal(await read(field,'type'),'text');
  assert.equal(await read(field,'value'),'待检查');
  await exit(form);
  await clickGlyph(control(700),2);
  assert.equal(await select(control(700),control(700),3,6,true),'012');
  await checkTarget(700,'text','NB-012');
  await exit(form);
  assert.deepEqual(await state(),editable);

  await click('button.document-mode[aria-label="只读"]');
  await observe('.document-reading-controls:not([hidden])');
  await absent(ribbon);
  await absent(paper+' [data-word-fill-control]');
  await absent(paper+' [data-word-control-design]');
  await observe(control(701));
  await click(control(701));
  await absent('.word-date-picker');
  await shot('t301-06-read-only');
  const reader = await state();
  assert.deepEqual(reader,editable);
  await click('button.document-mode[aria-label="编辑"]');
  await observe(ribbon);
  await click(tab('developer'));
  await observe(design+':enabled[aria-pressed=false]');
  await observe(modify+':enabled');
  assert.deepEqual(await state(),editable);
  record('t301-06',controls,{names,rows,editable,reader});

  await toggleMax(false);
  await scenario(protectedForm);
  const protectedBefore = await state();
  const protection = (await word()).settings.documentProtection;
  assert.equal(protection.enforcement,true);
  assert.equal(protection.edit,'forms');
  await click(tab('developer'));
  const fill = command('填写允许编辑的控件');
  await observe(fill+':enabled');
  await observe(command('停止保护'));
  for (const selector of [tab('tools'),design,modify,command('文本控件'),command('运行宏')]) await absent(selector);
  for (const label of ['控件设计模式','修改控件内容','运行宏']) {
    await query(label);
    assert.equal(await exists('.office-command-result'),false);
    await exit(search);
  }
  const item = name => '[role=menuitem][aria-label="'+name+'"]';
  const allowed = ['Shift operator','Handover complete'];
  const locked = 'Supervisory approval';
  await click(fill);
  for (const label of allowed) {
    await observe(item(label)+':enabled');
    await observe(paper+' [data-word-fill-control][aria-label="'+label+'"]');
  }
  await absent(item(locked));
  await absent(paper+' [data-word-fill-control][aria-label="'+locked+'"]');
  await observe(paper+' .word-paper-control[title="此内容控件已锁定"]');
  await shot('t301-76-allowed-only');
  await click(item(allowed[0]));
  const operator = form+' [aria-label="Shift operator"]';
  await observe(operator);
  assert.equal(await read(operator,'value'),'Initial operator');
  await shot('t301-76-fill-cancel');
  await exit(form);
  const protectedAfter = await state();
  assert.deepEqual(protectedAfter,protectedBefore);
  verifyCopies();
  record('t301-76',protectedForm,{protection,allowed,locked,protectedBefore,protectedAfter});
  passed('DOCX-T-301 Tools to Developer, design labels, selected date and text control, read-only and protected form restrictions');
}
