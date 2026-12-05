import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { xlsxReviewFixture } from './check-xlsx-review.mjs';

export const xlsxReviewFixtures = [xlsxReviewFixture];

export async function checkXlsxReview({ openOffice, reopenSavedOffice, saveDocument, evaluate, ui, until, shot, hit, click,
  resize, toggleMax, pressEnter, project, savedChecklistSamples, passed }) {
  const grid = '.worksheet-grid';
  const panel = '.sheet-review';
  const body = panel + ' .sheet-review-body';
  const nav = panel + ' .sheet-review-navigation';
  const note = panel + ' .sheet-review-note';
  const thread = panel + ' .sheet-review-thread';
  const namebox = '.worksheet-formula > input:first-child';
  const td = cell => grid + ' td[data-cell=' + JSON.stringify(cell) + ']';
  const marker = cell => td(cell) + ' button.worksheet-review-marker';
  const within = action => panel + ' button[aria-label=' + JSON.stringify(action) + ']';
  const fixturePath = join(project, xlsxReviewFixture);
  const close = () => click(panel + ' header button');
  const picture = async name => {
    await until(() => evaluate(ui(panel) + '?.getAnimations().every(animation => animation.playState === \"finished\")'),
      'panel is painted at full opacity');
    await shot(name);
  };
  const select = async reference => {
    await pressEnter(namebox, reference);
    await until(() => evaluate('Boolean(' + ui(td(reference) + '.worksheet-active-cell') + ')'), 'select ' + reference);
  };
  async function paint(sheet, cell) {
    await until(() => evaluate(ui(nav) + '?.querySelector("strong")?.textContent === ' + JSON.stringify(sheet + '!' + cell)
      + ' && ' + ui(td(cell)) + '?.classList.contains("worksheet-active-cell")'),
      'the one review navigator and the real grid select ' + sheet + '!' + cell);
    assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(panel) + ').length'), 1);
  }
  async function navigate(label, sheet, cell) {
    await hit('use the review navigator to open ' + sheet + '!' + cell, within(label));
    await paint(sheet, cell);
  }
  async function form(text) {
    const textarea = ui(body + ' textarea');
    await until(() => evaluate('Boolean(' + textarea + ')'), 'show the native review text editor');
    await evaluate('(() => { const input = ' + textarea + '; input.value = ' + JSON.stringify(text)
      + '; input.dispatchEvent(new Event("input", { bubbles: true })); })()');
    await hit('apply the native review command', body + ' button[type=submit]:not(:disabled)');
    await until(() => evaluate('!' + textarea + ' && ' + ui(body) + '?.textContent.includes(' + JSON.stringify(text) + ')'),
      'show the rendered native mutation in the same review navigator');
  }
  async function inspectThread(cell, count, done) {
    await hit('open the annotated thread cell ' + cell, marker(cell));
    await paint('Inventory', cell);
    await until(() => evaluate('document.querySelectorAll(' + JSON.stringify(thread + ' .sheet-review-message') + ').length === ' + count
      + ' && ' + ui(thread) + '?.dataset.resolved === ' + JSON.stringify(String(done))), 'show the thread and resolved state');
  }

  await resize(1680, 1000);
  await openOffice(xlsxReviewFixture, grid);
  const original = unzipSync(readFileSync(fixturePath));
  await hit('open the legacy note marker', marker('B4'));
  await paint('Inventory', 'B4');
  assert.equal(await evaluate(ui(marker('B4')) + '?.textContent'), '');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Original supplier note');
  await navigate('下一条批注或备注', 'Inventory', 'B8');
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(thread + ' .sheet-review-message[data-parent]') + ').length'), 2);
  await navigate('下一条批注或备注', 'Deliveries', 'D7');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Delivery cutoff stays at noon');
  await navigate('上一条批注或备注', 'Inventory', 'B8');
  await navigate('上一条批注或备注', 'Inventory', 'B4');
  await close();

  await hit('switch the workbook to native edit mode', 'button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.worksheet-formula-editing') + ')'), 'editable workbook surface');
  await hit('open the same legacy note in edit mode', marker('B4'));
  await hit('edit the classic note', within('编辑备注'));
  assert.equal(await evaluate(ui(body + ' textarea') + '.value'), 'Original supplier note');
  await form('Supplier note updated on desktop');
  assert.equal(await evaluate(ui(note + ' strong') + '.textContent'), 'Mira Lee');
  await picture('xlsx-56-native-note-edited');
  await close();

  await select('C4');
  await hit('open the Review ribbon', '.document-ribbon [role=tab][aria-label="审阅"]');
  await hit('add a classic note to the active native cell', '.document-ribbon button[aria-label="新建备注"]:not(:disabled)');
  await form('Check the secondary supplier record');
  await paint('Inventory', 'C4');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Check the secondary supplier record');
  await picture('xlsx-56-native-note-created');
  await close();

  await select('C6');
  await hit('open the Review ribbon', '.document-ribbon [role=tab][aria-label="审阅"]');
  await hit('create a new threaded comment from the ribbon', '.document-ribbon button[aria-label="新建批注"]');
  await form('Open a second comment from desktop');
  await paint('Inventory', 'C6');
  await navigate('下一条批注或备注', 'Inventory', 'B8');
  await hit('reply within the selected native thread', within('回复批注'));
  await form('Desktop reply to the opening order');
  await hit('resolve the selected existing thread', within('解决批注'));
  await until(() => evaluate(ui(thread) + '?.dataset.resolved === "true" && !' + ui(within('回复批注'))),
    'show resolved state and preserve the displayed reply chain');
  await picture('xlsx-56-native-thread-resolved');
  await close();
  await saveDocument();
  const saved = unzipSync(readFileSync(fixturePath));
  const secondNotes = Object.keys(original).find(path => /comments\/comment2\.xml$/u.test(path));
  assert.ok(secondNotes);
  assert.deepEqual(saved[secondNotes], original[secondNotes]);
  const authoredNote = Object.keys(saved).find(path => /comments\/comment1\.xml$/u.test(path));
  assert.ok(authoredNote);
  assert.match(Buffer.from(saved[authoredNote]).toString(), /ref="C4"[^>]*>[\s\S]*?Check the secondary supplier record/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(fixturePath, join(savedChecklistSamples, xlsxReviewFixture));
  }

  await reopenSavedOffice(xlsxReviewFixture, grid);
  await inspectThread('B8', 4, true);
  assert.ok(await evaluate(ui(thread) + '?.textContent.includes("Desktop reply to the opening order")'));
  const links = await evaluate('Array.from(document.querySelectorAll(' + JSON.stringify(thread + ' .sheet-review-message') + '),'
    + ' node => [node.dataset.message, node.dataset.parent, node.querySelector("strong")?.textContent])');
  assert.equal(links[1][1], links[0][0]);
  assert.equal(links[2][1], links[1][0]);
  assert.equal(links[3][1], links[0][0]);
  assert.deepEqual(links.map(([, , author]) => author), ['Mira Lee', 'Jon Yu', 'Ada Ng', 'mokrew']);
  await picture('xlsx-56-native-thread-reopened');
  await close();
  await inspectThread('C6', 1, false);
  assert.ok(await evaluate(ui(thread) + '?.textContent.includes("Open a second comment from desktop")'));
  await navigate('上一条批注或备注', 'Inventory', 'C4');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Check the secondary supplier record');
  await navigate('上一条批注或备注', 'Inventory', 'B4');
  assert.equal(await evaluate(ui(note + ' p') + '.textContent'), 'Supplier note updated on desktop');
  await close();

  await hit('edit the reopened workbook to show the Find ribbon', 'button.document-mode[aria-label="编辑"]');
  await hit('open the Home ribbon', '.document-ribbon [role=tab][aria-label="开始"]');
  await hit('search notes and threaded comments', '.document-ribbon [data-office-command-id="Find"]:not(:disabled)');
  const search = '.sheet-find-dialog[open]';
  const mode = search + ' select[aria-label="查找对象"]';
  await until(() => evaluate('Boolean(' + ui(mode) + ')'), 'the reopened workbook Find dialog is visible');
  const field = ui(search + ' input[aria-label="查找内容"]');
  await evaluate(`${ui(mode)}.value = 'annotation'; ${ui(mode)}.dispatchEvent(new Event('input', { bubbles: true }))`);
  async function findReview(text, reference, label) {
    await evaluate(`(() => {
      const control = ${field};
      control.value = ${JSON.stringify(text)};
      control.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await hit('search the saved native review entries', search + ' button[aria-label="查找匹配项"]:not(:disabled)');
    const match = search + ' [data-sheet-find-cell=' + JSON.stringify(reference) + ']';
    await until(() => evaluate(`${ui(search + ' .sheet-find-status')}?.dataset.sheetFindCount === '1'
      && ${ui(match + ' .sheet-find-before')}?.textContent.includes(${JSON.stringify(text)})`), 'find the saved ' + label);
    await hit('select the native search match', match);
    await until(() => evaluate('Boolean(' + ui(td(reference) + '.worksheet-active-cell') + ')'),
      'the search selects the native review anchor ' + reference);
    await shot('xlsx-56-find-reopened-' + label);
  }
  await findReview('Supplier note updated on desktop', 'B4', 'legacy-note');
  await findReview('Desktop reply to the opening order', 'B8', 'threaded-comment');
  await hit('close the review search', search + ' button[aria-label="关闭"]');
  await toggleMax(false);
  await resize(1280, 900);
  passed('XLSX-R022','XLSX-R054','XLSX-E279','XLSX-E280','XLSX-E281','XLSX-E282','XLSX-E283','XLSX-E284');
}
