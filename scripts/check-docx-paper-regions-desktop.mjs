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
import { strFromU8, unzipSync } from 'fflate';

const tableFile = 'docx-21-valve-handover-table-layout.docx';
const formFile = 'docx-76-protected-inspection-form.docx';
const boxFile = 'docx-98-alternate-content-text-box.docx';
export const paperRegionFixtures = [tableFile, formFile, boxFile];
const root = '.document-body';
const paper = root + ' .office-page';

export async function checkDocxPaperRegions({ activeDocument, openOffice, reopenSavedOffice, saveDocument, evaluate,
  until, shot, passed, mouseClick, call, project, host, savedChecklistSamples, resize, toggleMax, ui }) {
  const evidence = [];
  const getText = selector => evaluate(ui(selector) + '?.textContent');
  const expect = (selector, text) => until(async () => await getText(selector) === text, 'paper text ' + text);
  const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const key = async (key, code, keyCode, modifiers) => {
    for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key, code, windowsVirtualKeyCode: keyCode, modifiers });
    }
  };
  const caret = async (selector, offset) => {
    const point = await evaluate(`(() => {
      const node = ${ui(selector)};
      node.scrollIntoView({ block: 'center', inline: 'nearest' });
      const content = document.createTreeWalker(node, NodeFilter.SHOW_TEXT);
      let text = content.nextNode();
      let offset = ${offset};
      while (text && offset > text.length) { offset -= text.length; text = content.nextNode(); }
      const range = new Range();
      range.setStart(text, offset); range.collapse(true);
      const r = range.getBoundingClientRect();
      return { x: r.left + .1, y: r.top + r.height / 2 };
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
    assert.equal(await evaluate(`${ui(selector)}.contains(getSelection().focusNode)`), true, 'click fixes the intended local text target');
    assert.equal(await evaluate('document.activeElement.isContentEditable'), true, 'the paper can receive native text');
    return point;
  };
  const edit = async name => {
    await openOffice(name, '.office-page');
    if (await evaluate('Boolean(' + ui('button.document-mode[aria-label="编辑"]') + ')')) await mouseClick('button.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')'), 'open the DOCX in edit mode');
  };
  const write = async ({ fixture, selector, marker, offset, check, ime = false }) => {
    const filename = join(project, fixture);
    const initial = readFileSync(filename);
    const revision = await state();
    await until(() => evaluate('Boolean(' + ui(selector) + ')'), 'find the rendered target ' + selector);
    const before = await getText(selector);
    const point = await caret(selector, offset);
    if (ime) {
      await call('Input.imeSetComposition', { text: 'shuru', selectionStart: 5, selectionEnd: 5 });
      assert.equal((await state()).cursor, revision.cursor);
    }
    await call('Input.insertText', { text: marker });
    const expected = before.slice(0, offset) + marker + before.slice(offset);
    await expect(selector, expected);
    await until(async () => (await state()).cursor === revision.cursor + 1, 'paper input is committed exactly once');
    assert.equal((await state()).cursor, revision.cursor + 1);
    await shot(fixture.slice(0, 7) + '-paper-region-typed');
    const primary = (await evaluate('navigator.platform')).startsWith('Mac') ? 4 : 2;
    await key('z', 'KeyZ', 90, primary);
    await expect(selector, before);
    await key('Z', 'KeyZ', 90, primary | 8);
    await expect(selector, expected);
    await until(async () => (await state()).cursor === revision.cursor + 1, 'paper input is committed exactly once');
    assert.equal((await state()).cursor, revision.cursor + 1);
    assert.deepEqual(readFileSync(filename), initial);
    await saveDocument();
    const archive = unzipSync(readFileSync(filename));
    await check(archive, unzipSync(initial), expected);
    await reopenSavedOffice(fixture, selector.replace('[data-word-paper-text]', ''));
    await expect(selector.replace('[data-word-paper-text]', ''), expected);
    await shot(fixture.slice(0, 7) + '-paper-region-reopened');
    if (savedChecklistSamples) copyFileSync(filename, join(savedChecklistSamples, fixture));
    evidence.push({ fixture, selector, actions: 'Click glyph, type or confirm composition, undo, redo, save, close, reopen',
      revision: revision.revision, point, offset, before, expected, ime });
  };

  await resize(1536, 960);
  await edit(tableFile);
  const realCell = await evaluate(`[...document.querySelectorAll('.document-body td[data-word-cell] p[data-word-paper-text]')]
    .find(node => /^[A-Za-z]{4}/u.test(node.textContent)).dataset.paragraph`);
  await write({ fixture: tableFile, selector: paper + ' td p[data-paragraph=' + JSON.stringify(realCell) + ']',
    offset: 2, marker: '单元格', ime: true, check(archive, original) {
      const xml = strFromU8(archive['word/document.xml']);
      assert.match(xml, /<w:tc(?=[\s>])[\s\S]*?单元格[\s\S]*?<\/w:tc>/u);
      assert.deepEqual(archive['word/styles.xml'], original['word/styles.xml']);
    } });
  passed('DOCX-051-paper-ime-roundtrip');
  await toggleMax(false);

  await edit(formFile);
  const control = paper + ' [data-word-control-id$=":76201"]';
  const locked = paper + ' [data-word-control-id$=":76203"]';
  const beforeAttempt = await state();
  await mouseClick(locked);
  await call('Input.insertText', { text: 'blocked' });
  assert.equal(await getText(locked), 'Fixed review record');
  assert.equal((await state()).cursor, beforeAttempt.cursor);
  await write({ fixture: formFile, selector: control,
    offset: 3, marker: '操作员', check(archive, original, expected) {
      const xml = strFromU8(archive['word/document.xml']);
      assert.match(xml, /<w:dataBinding\b[^>]+fac:operator/u);
      assert.match(xml, /Fixed review record/u);
      assert.match(xml, /操作员/u);
      const bound = Object.entries(archive).filter(([name]) => /^customXml\/item\d+\.xml$/u.test(name));
      assert.ok(bound.some(([, bytes]) => strFromU8(bytes).includes(expected)));
    } });
  passed('DOCX-093-locked-control', 'DOCX-098-inline-bound-text');
  await toggleMax(false);

  await edit(boxFile);
  const local = paper + ' .word-text-box-paragraph';
  await write({ fixture: boxFile, selector: local, offset: 4, marker: '框内', check(archive) {
    const story = strFromU8(archive['word/document.xml']).match(/<w:txbxContent\b[\s\S]*?<\/w:txbxContent>/u)?.[0];
    assert.match(story, /<w:rFonts w:hint="eastAsia"\s*\/>[\s\S]*?框内/u);
  } });
  passed('DOCX-084-text-box-paper-roundtrip');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'paper-regions.json'), JSON.stringify(evidence, null, 2) + '\n');
}

export async function checkDocxPaperTableEdges({ activeDocument, call, evaluate, host, mouseClick, openOffice, passed,
  project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until }) {
  const file = tableFile;
  const table = paper + ' table[data-word-table]';
  const position = () => evaluate(`(() => {
    const table = ${ui(table)};
    const row = table.rows[0];
    row.scrollIntoView({ block: 'center' });
    const rect = row.getBoundingClientRect();
    return { x: rect.left + 32, y: rect.bottom - 1, height: rect.height, id: row.dataset.wordRow };
  })()`);
  const cursor = async () => (await host.runtime.dispatch('document.status', { id: await activeDocument() })).cursor;
  const pointer = (type, target, held) => call('Input.dispatchMouseEvent', { type, ...target,
    button: held || type !== 'mouseMoved' ? 'left' : 'none', buttons: held ? 1 : 0, clickCount: type === 'mouseMoved' ? 0 : 1 });
  const pressEscape = async () => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  };
  await resize(1280, 920);
  await openOffice(file, 'table[data-word-table]');
  if (await evaluate('Boolean(' + ui('button.document-mode[aria-label="编辑"]') + ')')) await mouseClick('button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui('.document-body[data-word-paper-editor]') + ')'), 'editable table');
  const previous = await position();
  const baseline = await cursor();
  const { x, y } = previous;
  await pointer('mouseMoved', { x, y }, false);
  await until(() => evaluate('document.querySelector(".document-body").dataset.wordTableEdge === "row"'), 'hit the row boundary');
  await pointer('mousePressed', { x, y }, true);
  await pointer('mouseMoved', { x, y: y + 2 }, true);
  assert.equal(await evaluate('Boolean(document.querySelector(".word-column-guide"))'), false);
  await pointer('mouseMoved', { x, y: y + 23 }, true);
  await until(() => evaluate('Boolean(document.querySelector(".word-column-guide"))'), 'show the locked row guide');
  await shot('docx-table-row-preview');
  await pressEscape();
  await pointer('mouseReleased', { x, y: y + 23 }, false);
  assert.equal(await cursor(), baseline);
  assert.equal(await evaluate('Boolean(document.querySelector(".word-column-guide"))'), false);

  await pointer('mousePressed', { x, y }, true);
  await pointer('mouseMoved', { x, y: y + 29 }, true);
  await pointer('mouseReleased', { x, y: y + 29 }, false);
  await until(async () => await cursor() === baseline + 1, 'row movement commits once');
  const row = 'tr[data-word-row=' + JSON.stringify(previous.id) + ']';
  const height = () => evaluate(ui(row) + '?.getBoundingClientRect().height');
  await until(async () => await height() > previous.height + 14, 'row height is visible on paper');
  const result = await height();
  await mouseClick('.office-quick-actions button[aria-label="撤销"]');
  await until(async () => Math.abs(await height() - previous.height) < 1, 'undo restores measured row height');
  await mouseClick('.office-quick-actions button[aria-label="重做"]');
  await until(async () => Math.abs(await height() - result) < 1, 'redo restores measured row height');
  await saveDocument();
  const filename = join(project, file);
  const xml = strFromU8(unzipSync(readFileSync(filename))['word/document.xml']);
  const nativeRow = xml.match(new RegExp('<w:tr\\b[^>]*mkid:id="' + previous.id.split(':').at(-1) + '"[^>]*>[\\s\\S]*?<\\/w:tr>', 'u'))?.[0];
  assert.match(nativeRow, /<w:trHeight\b[^>]*w:hRule="atLeast"/u);
  await reopenSavedOffice(file, row);
  await until(async () => Math.abs(await height() - result) < 1, 'reopen restores measured row height');
  await shot('docx-table-row-reopened');
  if (savedChecklistSamples) {
    copyFileSync(filename, join(savedChecklistSamples, file));
    writeFileSync(join(savedChecklistSamples, 'paper-table-edges.json'), JSON.stringify({ file, previous, result }, null, 2) + '\n');
  }
  passed('DOCX-UI-007-row-threshold-cancel', 'DOCX-057-row-geometry-roundtrip');
}

export async function checkDocxPaperColumnEdges({ activeDocument, call, evaluate, host, mouseClick, openOffice, passed,
  project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until }) {
  const file = tableFile;
  const tables = paper + ' table[data-word-table]';
  await resize(1520, 940);
  await openOffice(file, tables);
  if (await evaluate('Boolean(' + ui('button.document-mode[aria-label="编辑"]') + ')')) await mouseClick('button.document-mode[aria-label="编辑"]');
  const id = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(tables)}))
    .find(table => table.textContent.includes('Primary seal check')).dataset.wordTable`);
  const table = tables + '[data-word-table=' + JSON.stringify(id) + ']';
  const measure = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word.blocks
    .find(block => block.id === id).columnWidths;
  const cursor = async () => (await host.runtime.dispatch('document.status', { id: await activeDocument() })).cursor;
  const pointer = (type, at, held = false, modifiers = 0) => call('Input.dispatchMouseEvent', { type, ...at, modifiers,
    button: held || type !== 'mouseMoved' ? 'left' : 'none', buttons: held ? 1 : 0, clickCount: type === 'mouseMoved' ? 0 : 1 });
  const hitEdge = async (index, leading = false) => {
    await until(() => evaluate(`Boolean(${ui('.document-body[data-word-paper-editor]')})`), 'the table editor is ready before moving the pointer');
    await evaluate(`(() => {
      const root = ${ui('.document-body')};
      const view = root.getBoundingClientRect();
      const row = ${ui(table)}.rows[1].getBoundingClientRect();
      root.scrollTop += row.top + row.height / 2 - (view.top + view.height * .55);
    })()`);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    let point;
    try {
      return await until(async () => {
        point = await evaluate(`(() => {
          const table = ${ui(table)};
          const cell = table.rows[1].cells[${index}];
          const r = cell.getBoundingClientRect();
          return { x: ${leading} ? r.left + 2 : r.right - 2, y: r.top + r.height * .5 };
        })()`);
        await pointer('mouseMoved', point);
        return await evaluate('document.querySelector(".document-body").dataset.wordTableEdge === "column"') && point;
      }, 'edge drag hits the logical column');
    } catch (error) {
      console.error({ point, index, target: await evaluate(`document.elementFromPoint(${point.x}, ${point.y})?.outerHTML.slice(0, 240)`),
        dimensions: await measure(), edge: await evaluate('document.querySelector(".document-body").dataset.wordTableEdge') });
      throw error;
    }
  };
  const guide = '.word-column-guide';
  const gesture = async (index, dx, cancel = false, modifiers = 0, leading = false) => {
    const from = await hitEdge(index, leading);
    const to = { x: from.x + dx, y: from.y };
    await pointer('mousePressed', from, true, modifiers);
    await pointer('mouseMoved', to, true, modifiers);
    await until(() => evaluate('Boolean(' + ui(guide) + ')'), 'a vertical column guide appears');
    const proposed = await until(() => evaluate(`(() => {
      const guide = ${ui(guide)};
      return guide.innerText && { label: guide.innerText, line: guide.getBoundingClientRect().left,
        limited: guide.hasAttribute('data-word-table-resize-limit') };
    })()`), 'the guide displays the proposed native width');
    if (cancel) for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    }
    await pointer('mouseReleased', to, false, modifiers);
    return { from, to, proposed };
  };
  const original = await measure();
  const before = await cursor();
  assert.equal(original.length, 4);
  const actual = await hitEdge(0);
  const routing = [];
  for (const distance of [-6, -4, -2, 0, 2, 4, 6]) {
    const point = { x: actual.x + 2 + distance, y: actual.y };
    await pointer('mouseMoved', point);
    const routed = await evaluate('document.querySelector(".document-body").dataset.wordTableEdge ?? "text"');
    routing.push({ distance, point, routed });
    if (Math.abs(distance) <= 2) assert.equal(routed, 'column');
    if (Math.abs(distance) === 6) assert.equal(routed, 'text');
  }
  const cancelled = await gesture(0, 24, true);
  assert.equal(await cursor(), before);
  assert.deepEqual(await measure(), original);
  const internal = await gesture(0, 24);
  const resized = await until(async () => {
    const cols = await measure();
    return cols[0] > original[0] + 10 && cols[1] < original[1] - 10 && cols;
  }, 'inner edge distributes width across the two adjacent columns');
  assert.ok(Math.abs(original[0] + original[1] - resized[0] - resized[1]) < .1);
  assert.deepEqual(resized.slice(2), original.slice(2));
  const action = name => '.office-quick-actions button[aria-label=' + JSON.stringify(name) + ']:not(:disabled)';
  const history = async name => {
    await until(() => evaluate(`Boolean(${ui(action(name))})`), name + ' is available after the native refresh');
    await mouseClick(action(name));
  };
  const settled = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const waitWidths = expected => until(async () => JSON.stringify(await measure()) === JSON.stringify(expected), 'match the recorded column widths');
  await history('撤销');
  await waitWidths(original);
  await history('重做');
  await waitWidths(resized);
  const grow = await gesture(0, 20, false, 8);
  const grown = await until(async () => {
    const cols = await measure();
    return cols[0] > resized[0] + 10 && cols;
  }, 'Shift increases table width while retaining every other column');
  assert.deepEqual(grown.slice(1), resized.slice(1));
  assert.ok(Math.abs(parseFloat(grow.proposed.label) - grown[0]) <= .1);
  await history('撤销');
  await waitWidths(resized);
  await history('重做');
  await waitWidths(grown);
  const ends = () => evaluate(`(() => {
    const box = ${ui(table)}.getBoundingClientRect();
    return { left: box.left, right: box.right };
  })()`);
  const start = await ends();
  const outer = await gesture(3, -24);
  const shrunk = await until(async () => {
    const cols = await measure();
    return cols[3] < grown[3] - 10 && cols;
  }, 'the table right perimeter shrinks the outer column');
  assert.deepEqual(shrunk.slice(0, 3), grown.slice(0, 3));
  await settled();
  const right = await ends();
  assert.ok(Math.abs(outer.proposed.line - right.right) <= 2 && Math.abs(start.left - right.left) <= 2);
  await history('撤销');
  await waitWidths(grown);
  await history('重做');
  await waitWidths(shrunk);
  const leading = await gesture(0, 20, false, 0, true);
  const both = await until(async () => {
    const cols = await measure();
    return cols[0] < shrunk[0] - 10 && cols;
  }, 'the left perimeter adjusts the first column and keeps the opposite perimeter fixed');
  assert.deepEqual(both.slice(1), shrunk.slice(1));
  const left = await until(async () => {
    const bounds = await ends();
    return Math.abs(leading.proposed.line - bounds.left) <= 2 && Math.abs(right.right - bounds.right) <= 2 && bounds;
  }, 'the released left edge coincides with the preview while the opposite edge is fixed').catch(async error => {
    console.error({ leading, right, left: await ends(), columns: await measure() });
    throw error;
  });
  await history('撤销');
  await waitWidths(shrunk);
  await history('重做');
  await waitWidths(both);
  await saveDocument();
  const filename = join(project, file);
  if (savedChecklistSamples) copyFileSync(filename, join(savedChecklistSamples, 'docx-21-after-both-perimeters.docx'));
  await reopenSavedOffice(file, table);
  await waitWidths(both);
  const movedLeft = await ends();
  assert.ok(Math.abs(movedLeft.left - left.left) <= 2 && Math.abs(movedLeft.right - left.right) <= 2);
  await shot('docx-table-both-perimeters-reopened');
  await mouseClick('button.document-mode[aria-label="编辑"]');
  const limit = await gesture(0, -330);
  assert.equal(limit.proposed.limited, true);
  assert.match(limit.proposed.label, /^12\.0 pt/u);
  const final = await until(async () => {
    const cols = await measure();
    return Math.abs(cols[0] - 12) <= .05 && cols;
  }, 'the first column stops at the 12-point minimum').catch(async error => {
    console.error({ widths: await measure(), limit, transaction: await cursor(),
      rendered: await evaluate(`Array.from(${ui(table)}.querySelectorAll(':scope > colgroup > col'), col => [col.style.width, col.getBoundingClientRect().width])`) });
    throw error;
  });
  assert.ok(Math.abs(final[0] + final[1] - both[0] - both[1]) <= .1);
  assert.deepEqual(final.slice(2), both.slice(2));
  await history('撤销');
  await waitWidths(both);
  await history('重做');
  await waitWidths(final);
  await saveDocument();
  const xml = strFromU8(unzipSync(readFileSync(filename))['word/document.xml']);
  const native = xml.match(new RegExp('<w:tbl\\b[^>]*mkid:id="' + id.split(':').at(-1) + '"[^>]*>[\\s\\S]*?<\\/w:tbl>', 'u'))?.[0];
  assert.ok(native);
  assert.deepEqual([...native.matchAll(/<w:gridCol w:w="([0-9]+)"\s*\/>/gu)].map(match => Number(match[1]) / 20), final);
  await reopenSavedOffice(file, table);
  await waitWidths(final);
  await shot('docx-table-column-edges-reopened');
  if (savedChecklistSamples) {
    copyFileSync(filename, join(savedChecklistSamples, file));
    writeFileSync(join(savedChecklistSamples, 'paper-column-edges.json'),
      JSON.stringify({ fixture: file, original, resized, grown, shrunk, both, final, routing, cancelled, internal, grow, outer, leading,
        limit, start, right, left, movedLeft }, null, 2) + '\n');
  }
  passed('DOCX-056-058-inner-and-outer-column-edge-roundtrip', 'DOCX-UI-002-table-edge-to-text-hit-routing');
}
