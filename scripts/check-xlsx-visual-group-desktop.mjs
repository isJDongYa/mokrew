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
import { copyFileSync } from 'node:fs';
import { join } from 'node:path';

const filename = 'xlsx-30-validation-release-register.xlsx';
export const xlsxVisualGroupFixtures = [filename];
const grid = '.worksheet-grid:not([hidden])';
const nameBox = '.worksheet-formula-editing > input:first-child';
const editor = grid+'.worksheet-editing .worksheet-cell-input';
const cell = ref => grid+' td[data-cell='+JSON.stringify(ref)+']';
const tab = name => '.worksheet-tab[aria-label='+JSON.stringify(name)+']';
const register = 'Release register', codes = 'Inspection codes', policy = 'Prompt policy';
const tabs = [register,codes,policy];

export async function checkXlsxVisualGroup({ activeDocument, call, evaluate, gridValue, hit, host, mouseClick, mousePoint,
  openOffice, pressEnter, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until }) {
  const wait = (selector,description) => until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  const shown = (selector,attribute,value) => until(()=>evaluate(ui(selector)+'?.'+attribute+' === '+JSON.stringify(value)),
    selector+' shows '+value);
  const status = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const key = async (key,windowsVirtualKeyCode) => {
    await call('Input.dispatchKeyEvent',{type:'keyDown',key,code:key,windowsVirtualKeyCode});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key,code:key,windowsVirtualKeyCode});
  };
  const choose = async ref => {
    const latest = await status();
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(String(latest.revision))),
      'the active grid displays revision '+latest.revision);
    await pressEnter(nameBox,ref);
    await wait(cell(ref)+'.worksheet-active-cell',ref+' is active in the current sheet');
  };
  const type = async (text) => {
    await call('Input.insertText',{text});
    await shown(editor,'value',text);
  };
  const primary = process.platform==='darwin' ? 4 : 2;
  const selectTab = async (name,modifiers=0) => {
    const at = await mousePoint(tab(name));
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount:1,modifiers});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',buttons:0,clickCount:1,modifiers});
    await wait(tab(name)+'[aria-selected="true"]',name+' is active');
  };
  const group = async expected => {
    const active = await evaluate(`Array.from(document.querySelectorAll('.worksheet-tab[data-grouped]'),tab=>tab.getAttribute('aria-label'))`);
    assert.deepEqual(active,expected);
  };
  const inspect = async (sheet,row=5,column=4) => (await host.runtime.dispatch('document.preview',{
    id:await activeDocument(),view:'grid',sheet:'workbook:sheet:'+(tabs.indexOf(sheet)+1),rowStart:row,rowCount:2,columnStart:column,columnCount:2,
  })).content.rows.flatMap(row=>row.cells);
  const originals = () => Promise.all(tabs.map(name=>inspect(name)));
  const history = label => hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:not(:disabled)');
  await resize(1580,960);
  await openOffice(filename,grid);
  await hit('edit the real validation workbook','button.document-mode[aria-label="编辑"]');
  await wait(nameBox,'the workbook grid is editable');
  const initial = await originals();
  await selectTab(register);
  await selectTab(codes,8);
  await group([register,codes]);
  const badge='.worksheet-group-badge';
  await shown(badge+':not([hidden])','textContent','工作组 (2)');
  await shot('L128-group');
  await choose('D5');
  const scope = '.worksheet-group-status:not([hidden])';
  await shown(scope,'textContent','组表录入 Release register!D5, Inspection codes!D5');
  const before = await status();
  await type('999');
  await key('Enter',13);
  const error = '.sheet-validation-alert[data-severity="stop"]';
  await wait(error,'a rule on the other grouped worksheet stops the whole entry');
  assert.ok(await evaluate(ui(error)+'.textContent.includes("Release register!D5")'));
  assert.deepEqual(await originals(),initial);
  assert.equal((await status()).revision,before.revision);
  await shot('xlsx-visual-112-grouped-validation');
  await hit('retry the grouped input',error+' button[aria-label="重试"]');
  await shown(editor,'value','999');
  await type('75');
  await key('Enter',13);
  await wait(cell('D6')+'.worksheet-active-cell','confirming the group entry navigates within the source sheet');
  await gridValue(codes,'D5','75');
  await group([register,codes]);
  const changed = await originals();
  assert.equal((await status()).cursor,before.cursor+1);
  for (let i=0;i<2;i++) {
    const written = changed[i].find(item=>item.ref==='D5');
    const prior = initial[i].find(item=>item.ref==='D5');
    assert.deepEqual([String(written.rawValue),written.textKind],['75','number']);
    if (prior) assert.deepEqual(written.style,prior.style);
    assert.deepEqual(changed[i].filter(item=>item.ref!=='D5'),initial[i].filter(item=>item.ref!=='D5'));
  }
  assert.deepEqual(changed[2],initial[2]);
  await history('撤销');
  await until(async()=>JSON.stringify(await originals())===JSON.stringify(initial),'one undo restores all grouped sheets');
  await history('重做');
  await until(async()=>JSON.stringify(await originals())===JSON.stringify(changed),'one redo restores the complete group');
  await choose('E5');
  await type('999');
  await key('Enter',13);
  const warning = '.sheet-validation-alert[data-severity="warning"]';
  await wait(warning,'the other grouped sheet can ask for approval');
  assert.ok(await evaluate(ui(warning)+'.textContent.includes("Release register!E5")'));
  assert.deepEqual(await originals(),changed);
  await hit('approve the grouped warning',warning+' button[aria-label="仍然输入"]');
  await gridValue(codes,'E5','999');
  const approved = await originals();
  for (let i=0;i<2;i++) {
    const written = approved[i].find(item=>item.ref==='E5');
    assert.deepEqual([String(written.rawValue),written.textKind],['999','number']);
  }
  await history('撤销');
  await until(async()=>JSON.stringify(await originals())===JSON.stringify(changed),'undo restores both sheets after one approval');
  await history('重做');
  await until(async()=>JSON.stringify(await originals())===JSON.stringify(approved),'redo replays one approved batch');
  await history('撤销');
  await until(async()=>JSON.stringify(await originals())===JSON.stringify(changed),'undo leaves the original warning cells for the remaining checks');
  await selectTab(codes);
  await choose('D2');
  const layout = await status();
  const mergedBefore = await Promise.all([inspect(register,2),inspect(codes,2)]);
  await type('layout probe');
  await key('Enter',13);
  await until(()=>evaluate(ui('#notice')+'?.textContent.includes("Release register!D2 属于合并区域 A2:L2")'),
    'a peer covered by an incompatible merge rejects the grouped change');
  await shown(editor,'value','layout probe');
  assert.equal((await status()).revision,layout.revision);
  assert.deepEqual(await Promise.all([inspect(register,2),inspect(codes,2)]),mergedBefore);
  await key('Escape',27);
  await selectTab(policy);
  await group([]);
  await wait(badge+'[hidden]','ungrouping removes the persistent indicator');
  await choose('D5');
  await hit('show the worksheet review tools','[role=tab][aria-label="审阅"]');
  await hit('protect the third worksheet','button[aria-label="保护工作表"]:not(:disabled)');
  await hit('confirm worksheet protection with default permissions','.sheet-protection button[type=submit]');
  const protectedNow = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'}))
    .content.workbook.sheets[2].protection?.sheet===true;
  try { await until(protectedNow,'protection is authored in the current document') }
  catch (error) {
    const sheets = (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets;
    throw new Error(error.message+' · '+JSON.stringify(sheets.map(sheet=>({name:sheet.name,protection:sheet.protection})))+' · '
      +await evaluate(ui('#notice')+'?.textContent'),{cause:error});
  }
  await history('撤销');
  await until(async()=>!await protectedNow(),'protection can be undone');
  const pendingProtection = await status();
  await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision === '+JSON.stringify(String(pendingProtection.revision))),
    'the unprotected grid is current before testing an in-flight redo');
  await evaluate(`(() => {
    const original = window.fetch;
    let release;
    const barrier = new Promise(resolve=>{ release=resolve });
    const test = window.xlsxGroupRedo = { held:false,release,restore:()=>{ window.fetch=original } };
    window.fetch = async (url,options) => {
      const result = await original(url,options);
      if (url!=='/api/action' || typeof options?.body!=='string' || test.held) return result;
      const {action,args} = JSON.parse(options.body);
      if (action!=='document.preview' || args.id!==${JSON.stringify(pendingProtection.id)} || args.view!=='workbench') return result;
      const data = await result.clone().text();
      if (JSON.parse(data).result?.document?.revision<=${pendingProtection.revision} || test.held) return result;
      test.held = true;
      await barrier;
      return new Response(data,{status:result.status,headers:result.headers});
    };
  })()`);
  try {
    await history('重做');
    await until(protectedNow,'group tests use the restored protection');
    await until(()=>evaluate('window.xlsxGroupRedo.held'),'the new redo projection is held before tab navigation');
    await selectTab(codes);
    await selectTab(policy,primary);
    await selectTab(codes);
    await group([codes,policy]);
  } finally {
    await evaluate('window.xlsxGroupRedo.release(); window.xlsxGroupRedo.restore()');
  }
  await choose('C6');
  await wait(tab(codes)+'[aria-selected="true"]','the new tab selection survives the delayed redo projection');
  await mouseClick(cell('D5'));
  try {
    await until(()=>evaluate(`document.activeElement.matches(${JSON.stringify(grid+' .worksheet-cell-input:not([readonly])')})`),
      'the permitted source cell is ready for direct typing');
  } catch (error) {
    const view = await evaluate(`({focus:document.activeElement.outerHTML.slice(0,250),input:${ui(grid+' .worksheet-cell-input')}?.outerHTML,
      mode:${ui(grid)}?.dataset.entryMode,active:${ui('.worksheet-tab[aria-selected="true"]')}?.textContent,
      value:${ui(nameBox)}?.value,notice:${ui('#notice')}?.textContent})`);
    const sheets = (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.workbook.sheets;
    throw new Error(error.message+' · '+JSON.stringify({view,sheets:sheets.map(({name,protection})=>({name,protection}))}),{cause:error});
  }
  const locked = await status();
  const lockedBefore = await originals();
  await type('76');
  await key('Enter',13);
  await until(()=>evaluate(ui('#notice')+'?.textContent.includes("Prompt policy!D5 已锁定")'),'group preflight identifies the locked worksheet and cell');
  await shown(editor,'value','76');
  assert.equal((await status()).revision,locked.revision);
  assert.deepEqual(await originals(),lockedBefore);
  await key('Escape',27);
  await selectTab(register);
  await group([]);
  await saveDocument();
  await reopenSavedOffice(filename,grid);
  await group([]);
  await gridValue(register,'D5','75');
  await gridValue(codes,'D5','75');
  const reopened = await originals();
  for (let i=0;i<2;i++) {
    const restored = reopened[i].find(item=>item.ref==='D5');
    const expected = changed[i].find(item=>item.ref==='D5');
    assert.deepEqual([restored.rawValue,restored.textKind,restored.formula],['75','number',undefined]);
    if (expected.style) assert.deepEqual(restored.style,expected.style);
    else assert.equal(restored.styleId ?? '0','0');
    assert.equal(JSON.stringify(reopened[i].filter(item=>item.ref!=='D5')),JSON.stringify(changed[i].filter(item=>item.ref!=='D5')));
  }
  assert.deepEqual(reopened[2],initial[2]);
  assert.equal(await protectedNow(),true);
  if(savedChecklistSamples) copyFileSync(join(project,filename),join(savedChecklistSamples,'xlsx-visual-081-grouped-entry-reopened.xlsx'));
  await shot('xlsx-visual-081-grouped-entry-reopened');
  await toggleMax(false);
  console.log('XLSX-081 XLSX-112: contiguous and additive tab grouping, atomic peer validation, rejected merges and locked peers, same-address commit, undo/redo and native reopen checked.');
}
