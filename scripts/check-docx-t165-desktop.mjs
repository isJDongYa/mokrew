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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t165Fixtures = ['docx-01-operations-handbook.docx', 'docx-02-mixed-sections.docx'];
const ribbon = '.document-ribbon:not([hidden])';
const launcher = ribbon + ' .word-settings-launcher[aria-label="页面设置"]';
const dialog = 'dialog.word-settings[open][aria-label="页面设置"]';
const names = ['页边距', '纸张', '版式', '文档网格', '分栏'];
const hash = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const fields = ['left','orientation','gutter','binding','gutterPosition','scope','paperSize','pageWidth','pageHeight',
  'sectionStart','verticalAlignment','headerDistance','grid','lines','pitch','characters','charSpace',
  'preset','count','spacing','separator'];

function inspect(root, names) {
  const d = document.querySelector(root);
  const sample = d.querySelector('.word-settings-preview');
  const defaults = d.querySelector('.word-settings-footer button[aria-label="默认"]');
  const pages = [...sample.querySelectorAll('.word-page-sample')].map(sheet => ({
    width: parseFloat(sheet.style.width), height: parseFloat(sheet.style.height),
    padding: ['Top','Right','Bottom','Left'].map(edge => parseFloat(sheet.style['padding' + edge])),
    columns: [...sheet.children].map(node => {
      const style = getComputedStyle(node);
      return {height: node.style.height, align: style.alignSelf, separator: style.borderInlineStartWidth,
        background: style.backgroundImage, grid: style.backgroundSize};
    }),
  }));
  const selected = selector => [...d.querySelectorAll(selector)].map(tab => tab.ariaLabel);
  const values = Object.fromEntries(names.map(name => {
    const node = d.querySelector('[name="' + name + '"]');
    return [name, node.type === 'checkbox' ? node.checked : node.type === 'number' ? node.valueAsNumber : node.value];
  }));
  return {
    tabs: selected('[role=tab]:not([hidden])'), active: selected('[role=tab][aria-selected=true]'),
    panels: selected('[role=tabpanel]:not([hidden])'), scope: [...d.querySelector('[name=scope]').options].map(o => o.value),
    defaults: defaults && {type: defaults.type, disabled: defaults.disabled, hint: defaults.title,
      description: defaults.getAttribute('aria-description'), opacity: Number(getComputedStyle(defaults).opacity),
      visible: defaults.offsetHeight > 0 && defaults.getBoundingClientRect().bottom <= innerHeight},
    values, pages, message: sample.textContent, visible: sample.offsetHeight > 0 && sample.getBoundingClientRect().bottom <= innerHeight,
  };
}

export async function checkDocxT165(context) {
  const { resize, mouseClick, evaluate, ui, shot, until, project, mediaFixture, toggleMax, passed } = context;
  const { scenario, word, observe, clickGlyph, status, line, select, fill, record, press, typing, cursor } = localDocxDriver(context);
  const read = () => evaluate('(' + inspect.toString() + ')(' + JSON.stringify(dialog) + ',' + JSON.stringify(fields) + ')');
  const click = async selector => { await observe(selector); await mouseClick(selector) };
  const panel = async label => {
    const state = await read();
    assert.deepEqual(state.tabs, names);
    assert.deepEqual(state.active, [label]);
    assert.deepEqual(state.panels, [label]);
    assert.ok(state.visible && state.pages.length > 0);
    assert.equal(state.defaults?.type, 'button');
    assert.ok(state.defaults.visible && state.defaults.disabled && state.defaults.opacity < 1);
    assert.match(state.defaults.hint, /新文档.*默认/);
    assert.equal(state.defaults.description, state.defaults.hint);
    return state;
  };
  const tab = async label => {
    await click(dialog + ' [role=tab][aria-label="' + label + '"]');
    return panel(label);
  };
  const input = async (key, value) => {
    const node = dialog + ' [role=tabpanel]:not([hidden]) input[name="' + key + '"]:enabled';
    await click(node);
    await evaluate(ui(node) + '.select()');
    await typing(String(value));
    assert.equal(await evaluate(ui(node) + '.valueAsNumber'), value);
  };
  const open = async () => {
    await click(launcher + ':enabled');
    await observe(dialog);
    await evaluate('Promise.allSettled(' + ui(dialog) + '.getAnimations().map(a => a.finished))');
    return panel(names[0]);
  };
  const cancel = async escape => {
    if (escape) await press('Escape','Escape',27);
    else await click(dialog + ' button[aria-label="取消"]');
    await until(() => evaluate('!document.querySelector("dialog.word-settings")'), 'close the entire page setup draft');
  };

  await resize(1760, 1002);
  for (const [index, name] of t165Fixtures.entries()) {
    const id = 't165-' + name.slice(5, 7);
    const source = join(mediaFixture, '__echoink_document_fixtures__', 'docx', name);
    const digest = hash(source);
    const copy = join(project, name);
    assert.equal(hash(copy), digest);
    await scenario(name);
    const original = await word(), start = await status();
    const anchor = line(index ? 'E000000C' : 'E0000004');
    await clickGlyph(anchor, 2);
    await click(ribbon + ' [data-office-tab=layout]');
    const originalCaret = await cursor();
    const unchanged = async () => {
      const state = await status();
      for (const key of ['cursor','dirty','revision','path']) assert.equal(state[key], start[key]);
      assert.deepEqual((await word()).sections, original.sections);
      assert.equal(hash(copy), digest);
    };
    const defaults = await open();
    assert.equal(defaults.values.scope, index ? 'one' : 'all');
    assert.equal(defaults.values.orientation, index ? 'landscape' : 'portrait');
    assert.equal(defaults.values.left, 2.16);
    await shot(id + '-initial');
    const proof = [];
    const capture = async i => {
      const state = await panel(names[i]);
      await unchanged();
      proof.push(state);
      await shot(id + '-page-' + (i + 1));
      return state;
    };
    await input('left', 2.35);
    await input('gutter', .28);
    await fill('gutterPosition', 'top');
    await fill('orientation', 'landscape');
    const margins = await capture(0);
    assert.ok(margins.pages[0].width > margins.pages[0].height);
    assert.notDeepEqual(margins.pages[0].padding, defaults.pages[0].padding);
    assert.deepEqual((await tab(names[1])).pages, margins.pages);
    await fill('paperSize', '21/29.7');
    const sheet = await capture(1);
    assert.equal(sheet.values.pageWidth, 29.7);
    assert.equal(sheet.values.pageHeight, 21);
    assert.notEqual(sheet.pages[0].height, margins.pages[0].height);
    assert.deepEqual((await tab(names[2])).pages, sheet.pages);
    await input('headerDistance', 1.27);
    await fill('verticalAlignment', 'center');
    const layout = await capture(2);
    assert.equal(layout.pages[0].columns[0].align, 'center');
    assert.deepEqual((await tab(names[3])).pages, layout.pages);
    await fill('grid','linesAndChars');
    await input('lines', 17);
    await input('characters', 23);
    const grid = await capture(3);
    assert.equal(grid.values.lines, 17);
    assert.equal(grid.values.characters, 23);
    const gridSize = state => state.pages[0].columns[0].grid.split(' ').map(parseFloat);
    const [cellWidth, rowHeight] = gridSize(grid);
    assert.ok(cellWidth > 1 && rowHeight > 1);
    assert.ok(Math.abs(rowHeight - grid.values.pitch * 98 / (29.7 * 72 / 2.54)) < .01);
    assert.notEqual(grid.pages[0].columns[0].background, layout.pages[0].columns[0].background);
    await input('lines', 15);
    const largerRows = await read();
    assert.ok(gridSize(largerRows)[1] > rowHeight);
    await input('characters', 19);
    const largerCells = await read();
    assert.ok(gridSize(largerCells)[0] > cellWidth);
    await shot(id + '-grid-enlarged');
    await input('lines', 17);
    await input('characters', 23);
    assert.deepEqual((await read()).pages, grid.pages);
    assert.deepEqual((await tab(names[4])).pages, grid.pages);
    await fill('preset', '3');
    await input('spacing', 18);
    await click(dialog + ' input[name=separator]');
    const columns = await capture(4);
    assert.equal(columns.pages[0].columns.length, 3);
    assert.ok(columns.pages[0].columns.slice(1).every(c => c.separator === '1px'));
    assert.equal(columns.values.left, 2.35);
    assert.equal(columns.values.headerDistance, 1.27);
    assert.equal(columns.values.gutter, .28);
    assert.equal(columns.values.gutterPosition, 'top');
    await click(dialog + ' button[aria-label="默认"]:disabled');
    assert.deepEqual(await read(), columns);
    await unchanged();
    assert.equal(columns.values.orientation, 'landscape');
    assert.equal(columns.values.verticalAlignment, 'center');
    assert.equal(columns.values.lines, 17);
    assert.equal(columns.values.characters, 23);
    for (const label of names) {
      const revisited = await tab(label);
      assert.deepEqual(revisited.values, columns.values);
      assert.deepEqual(revisited.pages, columns.pages);
    }
    await cancel(false);
    await unchanged();
    assert.deepEqual(await cursor(), originalCaret);
    await shot(id + '-cancel');
    assert.deepEqual(await open(), defaults, 'cancel restores all original values and the preview');
    await cancel(true);

    const selected = await select(anchor, anchor, 0, index ? 4 : 12, true);
    await observe(ribbon + ' .word-centimeters input:disabled');
    const selectionDefaults = await open();
    await input('left', 3);
    await tab(names[3]);
    await fill('grid', 'lines');
    await input('lines', 15);
    const linesOnly = await read();
    assert.equal(linesOnly.pages[0].columns[0].background.includes('to right'), false);
    assert.notEqual(linesOnly.pages[0].columns[0].grid, 'auto');
    await shot(id + '-selection-grid');
    await cancel(true);
    await until(() => evaluate('getSelection().direction === "backward" && getSelection().toString() === ' +
      JSON.stringify(selected)), 'Escape restores the original reverse selection');
    await unchanged();
    assert.equal(hash(source), digest);
    record(id, name, {name, digest, originalCaret, defaults, proof, largerRows, largerCells, selected, selectionDefaults, linesOnly});
    await toggleMax(false);
  }
  passed('DOCX-T-165');
}
