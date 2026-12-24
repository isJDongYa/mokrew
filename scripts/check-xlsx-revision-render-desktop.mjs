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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const fixture = 'xlsx-36-strict-gate-ledger.xlsx';
const sheetName = 'Intake Ledger';
const worksheet = '.worksheet-grid:not([hidden])';
const nameBox = '.worksheet-formula > input:first-child';
const formula = '.worksheet-formula-input';
const referenceAction = '[role="menuitem"][aria-label="添加到会话"]';
export const xlsxRevisionRenderFixtures = [fixture];

export function checkXlsxViewportRevision(context) {
  return checkXlsxRevisionRender({...context,referenceDraft:undefined});
}

export async function checkXlsxRevisionRender({ openOffice, activeDocument, reopenSavedOffice, saveDocument, gridValue,
  evaluate, until, hit, resize, shot, pressEnter, ui, host, tree, project, savedChecklistSamples, referenceDraft, passed,
  call, mousePoint, valueOf }) {
  await resize(1500, 890);
  await openOffice(fixture, worksheet);
  const id = await activeDocument();
  const sheetId = 'workbook:sheet:1';
  const path = join(project, fixture);
  const bytes = readFileSync(path);
  const dispatch = (action, args) => host.runtime.dispatch(action, args);
  const status = () => dispatch('document.status', { id });
  const preview = async (view, arguments_ = {}) =>
    (await dispatch('document.preview', { id, view, ...arguments_ })).content;
  const command = (revision, change) => dispatch('document.command', { id, revision, command: change });
  const setNumber = (cell, value) => ({ kind: 'sheet.setTypedCell', sheetId, cell, content: { kind: 'number', value } });
  const selected = () => evaluate(ui(worksheet + ' .worksheet-active-cell') + '?.dataset.cell');
  const cellHeight = () => evaluate(ui(worksheet + ' td[data-cell="B5"]') + '.getBoundingClientRect().height');
  const first = await status();
  const authored = (await preview('workbench')).workbook;
  await assert.rejects(command(first.revision, setNumber('B5', 99)), /只读/u);
  await gridValue(sheetName, 'B5', '14');
  await pressEnter(nameBox, 'B40');
  await until(async () => await selected() === 'B40', 'the reader selected a new viewport cell');
  assert.equal((await status()).revision, first.revision);
  const afterNavigation = (await preview('workbench')).workbook;
  assert.deepEqual(afterNavigation.views, authored.views);
  assert.deepEqual(afterNavigation.sheets[0].view, authored.sheets[0].view);
  assert.deepEqual(readFileSync(path), bytes);
  const viewport = await until(() => evaluate(`(() => {
    const views = Object.entries(localStorage).filter(([key]) => key.endsWith(':grid') && key.includes(':document-sheet-file:'))
      .map(([,value]) => JSON.parse(value)).filter(view => view.active === 'B40');
    return views.length === 1 && views[0].offsets[views[0].activePane]?.y > 0 && views[0];
  })()`), 'the reader retains its active cell and scroll position in one worksheet view');
  assert.equal(viewport.active, 'B40');
  assert.ok(viewport.offsets[viewport.activePane].y > 0);
  await shot('xlsx-36-viewport-session');
  await pressEnter(nameBox, 'B5');
  await until(async () => await selected() === 'B5', 'select B5 beside its dependent cell');
  await hit('enter the worksheet editor', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(formula + ':not([readonly])') + ')'), 'active formula bar');
  await until(async () => await selected() === 'B5', 'the editor resumes at the reader selection');
  await gridValue(sheetName, 'D5', '32');
  const base = await status();
  await assert.rejects(command(first.revision, setNumber('B5', 99)), /当前文档版本/u);
  assert.equal((await status()).revision, base.revision);
  assert.equal((await status()).cursor, base.cursor);

  async function captureReference(target, expected) {
    await evaluate(`(() => {
      const node = ${ui(target)};
      const box = node.getBoundingClientRect();
      if (node instanceof HTMLTextAreaElement) {
        node.focus();
        node.setSelectionRange(0, Math.min(1, node.value.length));
      }
      node.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, button: 2,
        clientX: box.left + 3, clientY: box.top + 3 }));
    })()`);
    await hit('reference the native worksheet cell', referenceAction);
    // A session composer may have its own workspace scope. Bind by this exact
    // native document revision and address, then resolve content through its AST.
    const reference = await until(async () => {
      const drafts=await host.runtime.dispatch('workbench.list');
      return drafts.filter(d=>d.kind==='composer').flatMap(d=>d.value.references??[]).find(item=>
        item.documentId===id && item.revision===base.revision && item.anchor?.ranges?.length===1 &&
        item.anchor.ranges[0]===expected);
    }, 'a reference to ' + expected);
    assert.equal(reference.anchor.sheet, sheetId);
    assert.equal(reference.revision, base.revision);
    const inspected = await preview('xlsx-agent-ast', { selector: { scope: 'cell', sheetId, cell: expected } });
    assert.equal(inspected.xlsx.cell.reference, expected);
    assert.equal(reference.excerpt,undefined);
    return {reference,resolved:inspected.xlsx.cell};
  }
  let formulaReference, contentReference;
  if (referenceDraft) {
    formulaReference = await captureReference(formula, 'B5');
    contentReference = await captureReference(worksheet + ' td[data-cell="D5"]', 'D5');
    assert.equal(formulaReference.resolved.value, 14);
    assert.equal(contentReference.resolved.value, 32);
    passed('XLSX-A011', 'XLSX-A014', 'XLSX-E513');
  }

  const beforeHeight = await cellHeight();
  await evaluate(`(() => {
    const original = window.fetch;
    let release;
    const barrier = new Promise(resolve=>{ release=resolve });
    const test = { requests:[], release, forwarded:false, aborted:false, restore:()=>{ window.fetch=original } };
    window.xlsxViewportDelay = test;
    window.fetch = async (url,options) => {
      const response = await original(url,options);
      if (url !== '/api/action' || typeof options?.body !== 'string' || test.held) return response;
      const {action,args} = JSON.parse(options.body);
      if (action !== 'document.preview' || args.id !== ${JSON.stringify(id)} || args.view !== 'grid' || args.rowStart < 100) return response;
      const data = await response.clone().text();
      const observed = { row:args.rowStart, revision:JSON.parse(data).result?.document?.revision };
      test.requests.push(observed);
      if (test.held || observed.revision !== ${base.revision}) return response;
      test.held=observed;
      options.signal?.addEventListener('abort',()=>{test.aborted=true},{once:true});
      await barrier;
      test.forwarded=true;
      return new Response(data,{status:response.status,headers:response.headers});
    };
  })()`);
  try {
    const scroller = worksheet+' .worksheet-scroll';
    await evaluate(ui(scroller)+'.scrollTop = 7000');
    await until(()=>evaluate(ui(scroller)+'?.scrollTop > 6500'),'the worksheet scrolls beyond the currently loaded rows');
    const held = await until(() => evaluate('window.xlsxViewportDelay.held'), 'a real old-version grid response is held in transit');
    await pressEnter(nameBox, 'B5');
    await gridValue(sheetName, 'B5', '14');
    await pressEnter(formula,'19');
    await gridValue(sheetName, 'B5', '19');
    await gridValue(sheetName, 'D5', '37');
    // Enter advances the active row. Bring row 5 back below the fixed corner.
    await evaluate(ui(scroller) + '.scrollTop = 0');
    const rowHeader = worksheet + ' .worksheet-row-heads > [data-index="5"]';
    await until(() => evaluate(`(() => {
      const header = ${ui(rowHeader)};
      if (!header) return false;
      const box = header.getBoundingClientRect();
      return header.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2));
    })()`), 'the fifth row header is exposed after returning from a scrolled grid');
    const at = await mousePoint(rowHeader);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'right',buttons:2,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'right',buttons:0,clickCount:1});
    await hit('open native row height from the header','[role=menuitem][aria-label="行高"]');
    const height = '.form-popover input[aria-label="行高"]';
    await until(()=>evaluate('Boolean('+ui(height)+')'),'native row height is editable');
    await valueOf(height,'42');
    await hit('save the new row height','.form-popover button[type=submit]');
    await until(async () => await cellHeight() > beforeHeight + 15, 'new AST row height reached the layout');
    const update = await status();
    assert.equal(update.cursor,base.cursor+2);
    const revision = () => evaluate(ui(worksheet) + '?.dataset.documentRevision');
    assert.equal(await revision(), String(update.revision));
    await until(() => evaluate('window.xlsxViewportDelay.aborted'), 'the worksheet aborts the previous request');
    await evaluate('window.xlsxViewportDelay.release()');
    await until(() => evaluate('window.xlsxViewportDelay.forwarded'), 'the old grid response arrived after the edit');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    assert.equal(await revision(), String(update.revision));
    await gridValue(sheetName, 'D5', '37');
    const latePick=await evaluate(`(()=>{
      const td=${ui(worksheet+' td[data-cell="D5"]')};
      const rect=td.getBoundingClientRect();
      const x=rect.left+rect.width/2, y=rect.bottom-4;
      return {x,y,hit:document.elementFromPoint(x,y)?.closest('td[data-cell]')?.dataset.cell};
    })()`);
    assert.equal(latePick.hit,'D5');
    const current=await preview('xlsx-agent-ast',{selector:{scope:'cell',sheetId,cell:latePick.hit}});
    assert.equal(current.xlsx.cell.value,37);
    assert.equal(await revision(),String(update.revision));
    await shot('xlsx-36-current-revision-after-delayed-grid');
    await assert.rejects(command(base.revision, setNumber('B5', 99)), /当前文档版本/u);
    assert.deepEqual(readFileSync(path), bytes);
    await hit('undo the height transaction', 'button[aria-label="撤销"]:not(:disabled)');
    await until(async () => await cellHeight() === beforeHeight,'native height undo preserves the row anchor');
    await hit('undo the value transaction', 'button[aria-label="撤销"]:not(:disabled)');
    await gridValue(sheetName, 'B5', '14');
    await gridValue(sheetName, 'D5', '32');
    assert.equal(await cellHeight(), beforeHeight);
    await hit('redo the value transaction', 'button[aria-label="重做"]:not(:disabled)');
    await gridValue(sheetName, 'B5', '19');
    await gridValue(sheetName, 'D5', '37');
    await hit('redo the height transaction', 'button[aria-label="重做"]:not(:disabled)');
    await until(async () => await cellHeight() > beforeHeight + 15, 'redo restores the same layout and result');
    await saveDocument();
    await reopenSavedOffice(fixture, worksheet);
    await gridValue(sheetName, 'B5', '19');
    await gridValue(sheetName, 'D5', '37');
    assert.ok(await cellHeight() > beforeHeight + 15);
    const module = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
    const { createXlsxDocumentSession } = await import(pathToFileURL(module).href);
    const cold = createXlsxDocumentSession(path, readFileSync(path));
    let row;
    try {
      row=cold.ast().worksheets.get(sheetId).rows.find(row => row.index === 5);
      assert.ok(cold.apply(setNumber('B5',21)).changed);
      assert.ok(cold.undo());
    } finally {cold.close()}
    assert.equal(row.height, 42);
    await shot('xlsx-36-layout-ast-reopened');
    if (savedChecklistSamples) {
      copyFileSync(path, join(savedChecklistSamples, fixture));
      writeFileSync(join(savedChecklistSamples, 'xlsx-36-render-versions.json'),
        JSON.stringify({ base: base.revision, displayed: update.revision, late: held, latePick, current:current.xlsx.cell, beforeHeight, nativeHeight: row.height,
          viewport, formulaReference, contentReference }, null, 2) + '\n');
    }
    passed('XLSX-E026', 'XLSX-R405', 'XLSX-R406', 'XLSX-R407');
  } finally {
    await evaluate('window.xlsxViewportDelay.release(); window.xlsxViewportDelay.restore(); delete window.xlsxViewportDelay');
  }
}
