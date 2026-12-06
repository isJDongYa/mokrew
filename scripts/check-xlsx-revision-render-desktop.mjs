import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const fixture = 'xlsx-36-strict-gate-ledger.xlsx';
const sheetName = 'Intake Ledger';
const worksheet = '.worksheet-grid:not([hidden])';
const nameBox = '.worksheet-formula > input:first-child';
const formula = '.worksheet-formula > input:last-child';
const referenceAction = '[role="menuitem"][aria-label="添加到会话"]';
export const xlsxRevisionRenderFixtures = [fixture];

export async function checkXlsxRevisionRender({ openOffice, activeDocument, reopenSavedOffice, saveDocument, gridValue,
  evaluate, until, hit, resize, shot, pressEnter, ui, host, tree, project, savedChecklistSamples, referenceDraft, passed }) {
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
  const viewport = await evaluate(`Object.entries(localStorage).find(([key, value]) =>
    key.endsWith(':read-grid') && JSON.parse(value).active === 'B40')?.[1]`);
  assert.equal(JSON.parse(viewport).active, 'B40');
  assert.ok(JSON.parse(viewport).y > 0);
  await shot('xlsx-36-viewport-session');
  await pressEnter(nameBox, 'B5');
  await until(async () => await selected() === 'B5', 'select B5 beside its dependent cell');
  await hit('enter the worksheet editor', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(formula + ':not([readonly])') + ')'), 'active formula bar');
  await pressEnter(nameBox, 'B5');
  await gridValue(sheetName, 'D5', '32');
  const base = await status();
  await assert.rejects(command(first.revision, setNumber('B5', 99)), /当前文档版本/u);
  assert.equal((await status()).revision, base.revision);
  assert.equal((await status()).cursor, base.cursor);

  async function captureReference(target, expected) {
    await evaluate(`(() => {
      const node = ${ui(target)};
      const box = node.getBoundingClientRect();
      if (node instanceof HTMLInputElement) {
        node.focus();
        node.setSelectionRange(0, Math.min(1, node.value.length));
      }
      node.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, button: 2,
        clientX: box.left + 3, clientY: box.top + 3 }));
    })()`);
    await hit('reference the native worksheet cell', referenceAction);
    const reference = await until(async () => (await referenceDraft()).find(item =>
      item.documentId === id && item.anchor?.ranges?.join(',') === expected), 'a reference to ' + expected);
    assert.equal(reference.anchor.sheet, sheetId);
    assert.equal(reference.revision, base.revision);
    const inspected = await preview('xlsx-agent-ast', { selector: { scope: 'cell', sheetId, cell: expected } });
    assert.equal(inspected.xlsx.cell.reference, expected);
    return reference;
  }
  const formulaReference = await captureReference(formula, 'B5');
  const contentReference = await captureReference(worksheet + ' td[data-cell="D5"]', 'D5');
  assert.equal(formulaReference.excerpt, '14');
  assert.equal(contentReference.excerpt, '32');

  const beforeHeight = await cellHeight();
  let release;
  const barrier = new Promise(resolve => { release = resolve });
  let held;
  let forwarded = false;
  const originalDispatch = host.runtime.dispatch;
  host.runtime.dispatch = async function(action, args, ...rest) {
    const reply = await originalDispatch.call(this, action, args, ...rest);
    if (!held && action === 'document.preview' && args.id === id && args.view === 'grid' && reply.document.revision === base.revision) {
      held = { row: args.rowStart, revision: reply.document.revision };
      await barrier;
      forwarded = true;
    }
    return reply;
  };
  try {
    await pressEnter(nameBox, 'B70');
    await until(() => held, 'a real old-version grid response is held in transit');
    const update = await command(base.revision, { kind: 'document.batch', commands: [
      setNumber('B5', 19), { kind: 'sheet.setRowProperties', sheetId, row: 5, height: 42, customHeight: true },
    ] });
    await pressEnter(nameBox, 'B5');
    await gridValue(sheetName, 'B5', '19');
    await gridValue(sheetName, 'D5', '37');
    await until(async () => await cellHeight() > beforeHeight + 15, 'new AST row height reached the layout');
    const revision = () => evaluate(ui(worksheet) + '?.dataset.documentRevision');
    assert.equal(await revision(), String(update.revision));
    release();
    await until(() => forwarded, 'the old grid response arrived after the edit');
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    assert.equal(await revision(), String(update.revision));
    await gridValue(sheetName, 'D5', '37');
    await shot('xlsx-36-current-revision-after-delayed-grid');
    await assert.rejects(command(base.revision, setNumber('B5', 99)), /当前文档版本/u);
    assert.deepEqual(readFileSync(path), bytes);
    await saveDocument();
    await reopenSavedOffice(fixture, worksheet);
    await gridValue(sheetName, 'B5', '19');
    await gridValue(sheetName, 'D5', '37');
    assert.ok(await cellHeight() > beforeHeight + 15);
    const module = join(tree, 'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
    const { createXlsxDocumentSession } = await import(pathToFileURL(module).href);
    const row = createXlsxDocumentSession(path, readFileSync(path)).ast().worksheets.get(sheetId).rows.find(row => row.index === 5);
    assert.equal(row.height, 42);
    await shot('xlsx-36-layout-ast-reopened');
    if (savedChecklistSamples) {
      copyFileSync(path, join(savedChecklistSamples, fixture));
      writeFileSync(join(savedChecklistSamples, 'xlsx-36-render-versions.json'),
        JSON.stringify({ base: base.revision, displayed: update.revision, late: held, beforeHeight, nativeHeight: row.height,
          viewport: JSON.parse(viewport), formulaReference, contentReference }, null, 2) + '\n');
    }
    passed('XLSX-A011', 'XLSX-A014', 'XLSX-E026', 'XLSX-E513', 'XLSX-R405', 'XLSX-R406', 'XLSX-R407');
  } finally {
    release();
    host.runtime.dispatch = originalDispatch;
  }
}
