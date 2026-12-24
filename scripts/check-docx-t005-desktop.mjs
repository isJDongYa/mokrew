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
import { copyFileSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t005Fixtures = ['docx-01-operations-handbook.docx', 'docx-02-mixed-sections.docx'];
const digest = path => createHash('sha256').update(readFileSync(path)).digest('hex');

export async function checkT005OpenDocument(context) {
  const { activeDocument, evaluate, mousePoint, call, passed, project, shot, until, waitForFolder, valueOf } = context;
  const source = join(process.env.MOKREW_TEST1_DIR || process.env.MOKREW_TEST_FIXTURES ||
    fileURLToPath(new URL('../../../test_echo_code/test1/', import.meta.url)), '__echoink_document_fixtures__', 'docx');
  const [first, second] = t005Fixtures;
  const samples = t005Fixtures.map(name => {
    const original = join(source, name), copy = join(project, name);
    const src = statSync(original), dst = statSync(copy);
    assert.ok(src.ino !== dst.ino || src.dev !== dst.dev, 'T005 requires disposable copies');
    assert.equal(digest(copy), digest(original));
    return { name, sha256: digest(copy) };
  });
  const directory = join(project, 'T005-local');
  const firstPath = join(project, first), secondPath = join(directory, second), text = join(directory, 'filter.txt');
  mkdirSync(directory);
  copyFileSync(join(project, second), secondPath);
  writeFileSync(text, 'T005', { flag: 'wx' });
  const { p, click, read, type, exit, press, select, word, status, observe, record, idle } = await setupWordRibbon(context, first);
  const menu = '.document-ribbon:not([hidden]) .office-file-menu';
  const recent = '.word-open-document[open]';
  const picker = '.path-picker[open]:not(.word-open-document)';
  const fileType = picker + ' select[aria-label="文件类型"]';
  const row = path => ' .path-picker-row[data-path=' + JSON.stringify(path) + ']';
  const accept = picker + ' .path-picker-accept';
  const count = selector => evaluate('document.querySelectorAll(' + JSON.stringify(selector) + ').length');
  const tabs = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
  const visible = async selector => {
    await observe(selector);
    await read(selector, 'scrollIntoView({block:"nearest"})');
    await idle();
  };
  const clickFile = async path => {
    const selector = picker + row(path);
    await visible(selector);
    await click(selector);
    await observe(selector + '[aria-selected="true"]');
  };
  const enterFolder = async path => {
    const selector = picker + row(path);
    await visible(selector);
    const point = await mousePoint(selector);
    for (const clickCount of [1, 2]) {
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount });
    }
    await waitForFolder(path);
  };
  const ensureMenu = async () => {
    await until(async () => await count(menu) || await count('button.document-mode[aria-label="编辑"]'), 'document loaded');
    if (!await count(menu)) await click('button.document-mode[aria-label="编辑"]');
    await observe(menu);
  };
  const menuOpen = async () => {
    await ensureMenu();
    await click(menu);
    await click('[role=menuitem][aria-label="打开"]');
    await observe(recent);
  };
  const shortcut = async () => {
    await press('o', 'KeyO', 79, process.platform === 'darwin' ? 4 : 2);
    await observe(recent);
  };
  const browse = async folder => {
    await click(recent + ' button[aria-label="浏览"]');
    await waitForFolder(folder);
    assert.equal(await read(accept, 'disabled'), true);
    assert.equal(await read(fileType, 'value'), 'word');
  };
  const opened = async path => {
    await until(async () => !await count('.path-picker[open]') && (await status()).path === path, 'active path ' + path);
    await ensureMenu();
    await observe('.document-body .office-page');
    return activeDocument();
  };
  const originalId = await activeDocument();
  const state = await status(), block = (await word()).blocks[4];
  const selected = await select(p, p, 0, 4, true);
  assert.equal(selected.length, 4);
  const unchanged = async () => {
    assert.equal(await activeDocument(), originalId);
    const now = await status();
    for (const key of ['revision', 'cursor', 'dirty', 'path']) assert.equal(now[key], state[key], key);
    assert.deepEqual((await word()).blocks[4], block);
    assert.equal(await evaluate('getSelection().toString()'), selected);
  };
  await menuOpen();
  await observe(recent + ' button[aria-label="最近"][aria-current="location"]');
  const recentType = recent + ' select[aria-label="文件类型"]';
  const recentName = recent + ' input[aria-label="文件名称"]';
  const recentConfirm = recent + ' .path-picker-accept';
  assert.equal(await read(recentType, 'value'), 'common');
  assert.equal(await read(recentConfirm, 'disabled'), true);
  await click(recent + ' button[aria-label="PDF"]');
  assert.equal(await count(recent + row(firstPath)), 0);
  await click(recent + ' button[aria-label="文字"]');
  assert.equal(await count(recent + row(firstPath)), 1);
  const meta = statSync(firstPath);
  const when = await read(recent + row(firstPath) + ' time', 'dateTime');
  const bytes = await read(recent + row(firstPath) + ' [data-bytes]', 'dataset.bytes');
  assert.equal(when, meta.mtime.toISOString());
  assert.equal(Number(bytes), meta.size);
  await click(recent + row(firstPath));
  assert.equal(await read(recentName, 'value'), first);
  assert.equal(await read(recentConfirm, 'disabled'), false);
  await shot('t005-menu-recent-word');
  await valueOf(recentType, 'sheet');
  assert.equal(await count(recent + row(firstPath)), 0);
  assert.equal(await read(recentName, 'value'), '');
  assert.equal(await read(recentConfirm, 'disabled'), true);
  await valueOf(recentType, 'word');
  await browse(project);
  await enterFolder(directory);
  assert.equal(await count(picker + row(text)), 0);
  const options = await read(fileType, 'textContent');
  assert.ok(options.includes('docx') && options.includes('所有文件'));
  await valueOf(fileType, 'all');
  await clickFile(text);
  assert.equal(await read(accept, 'disabled'), false);
  await shot('t005-filter-all');
  await valueOf(fileType, 'word');
  assert.equal(await count(picker + row(text)), 0);
  assert.equal(await read(accept, 'disabled'), true, 'changing filters clears a hidden file');
  await shot('t005-filter-word');
  await clickFile(secondPath);
  await click(picker + ' button[aria-label="取消"]');
  await unchanged();
  await shot('t005-cancel-selection');
  await shortcut();
  await exit(recent);
  await unchanged();

  await shortcut();
  await browse(project);
  await enterFolder(directory);
  await clickFile(secondPath);
  await click(accept + ':enabled');
  const secondId = await opened(secondPath);
  assert.notEqual(secondId, originalId);
  assert.equal(await count(tabs(first)), 1);
  assert.equal(await count(tabs(second)), 1);
  await shot('t005-second-document');
  // Change active tabs first. The last successfully browsed folder must win
  // over both the current document's folder and the cancelled navigation.
  await click(tabs(first));
  assert.equal(await opened(firstPath), originalId);
  await menuOpen();
  await browse(directory);
  await shot('t005-last-folder');
  await clickFile(secondPath);
  await click(accept + ':enabled');
  assert.equal(await opened(secondPath), secondId);
  assert.equal(await count(tabs(second)), 1);
  await shot('t005-existing-tab');
  await menuOpen();
  await type(recent + ' input[type=search]', first);
  assert.equal(await count(recent + ' .path-picker-row'), 1);
  await shot('t005-search-recent');
  await click(recent + row(firstPath));
  await click(recentConfirm + ':enabled');
  assert.equal(await opened(firstPath), originalId);
  assert.equal(await count(tabs(first)), 1);
  assert.deepEqual((await word()).blocks[4], block);
  assert.equal((await status()).cursor, state.cursor);
  for (const { name, sha256 } of samples) {
    assert.equal(digest(join(project, name)), sha256);
    assert.equal(digest(join(source, name)), sha256);
  }
  assert.equal(digest(secondPath), samples[1].sha256);
  record('t005-open', first, { samples, originalId, secondId, selected, options, when, bytes, restoredDirectory: directory,
    cancelledSelection: true, duplicateReused: true, originalsAndCopiesUnchanged: true });
  record('t005-second', second, { id: secondId, path: secondPath, sha256: samples[1].sha256 });
  passed('DOCX-T-005 menu and shortcut, recent files, file filters, selection on cancel, last folder and tab reuse');
}
