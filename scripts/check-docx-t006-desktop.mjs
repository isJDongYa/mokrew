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
import { fileURLToPath } from 'node:url';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const t006SaveFixtures = ['docx-01-operations-handbook.docx'];
const digest = path => createHash('sha256').update(readFileSync(path)).digest('hex');

export async function checkDocxT006Save(context) {
  const { activeDocument, evaluate, mouseClick, passed, project, reopenSavedOffice, resize, shot, until } = context;
  const { scenario, word, line, cursor, status, clickGlyph, typing, expect, history, record } = localDocxDriver(context);
  const [name] = t006SaveFixtures;
  const source = join(process.env.MOKREW_TEST1_DIR || process.env.MOKREW_TEST_FIXTURES ||
    fileURLToPath(new URL('../../../test_echo_code/test1/', import.meta.url)), '__echoink_document_fixtures__', 'docx', name);
  const path = join(project, name);
  const src = statSync(source), dst = statSync(path);
  assert.ok(src.dev !== dst.dev || src.ino !== dst.ino, 'edit an independent copy only');
  const originalHash = digest(source);
  assert.equal(digest(path), originalHash);
  const save = '.office-quick-actions button[aria-label="保存"]';
  const title = line('E0000000');
  const trace = [];
  async function checkpoint(phase, dirty, saving, error) {
    const indicators = await until(() => evaluate(`(() => {
      const badge = document.querySelector('[data-view=document] .tab[data-active=true] .tab-dirty:not([hidden])');
      const status = document.querySelector('.document-pane .word-dirty-status');
      const notice = document.querySelector('#notice')?.textContent;
      if (!status || Boolean(badge) !== ${dirty} || status.hidden !== ${!dirty} ||
          status.hasAttribute('data-word-saving') !== ${saving} ||
          !notice?.includes(${JSON.stringify(error || '')})) return;
      return { badge:Boolean(badge), saving:status.hasAttribute('data-word-saving'),
        label:status.hidden ? '' : status.textContent, notice };
    })()`), 'T006 ' + phase);
    if (dirty) assert.match(indicators.label, saving ? /正在保存/u : /未保存/u);
    const state = await status();
    assert.equal(state.dirty, dirty);
    const hash = digest(path);
    if (phase !== 'saved' && phase !== 'reopened') assert.equal(hash, originalHash, phase);
    trace.push({ phase, ...indicators, cursor:state.cursor, revision:state.revision, hash });
  }

  await resize(1536, 960);
  await scenario(name);
  const id = await activeDocument();
  const baseline = await status();
  const initial = await word();
  const before = initial.blocks[0];
  assert.equal(before.styleId, 'Title');
  assert.equal(before.text, '北湾观测站运行手册');
  const after = '北湾复核观测站运行手册';
  await checkpoint('original', false, false);
  await clickGlyph(title, 2);
  assert.equal((await cursor()).offset, 2);
  await typing('复核');
  const verify = async edited => {
    const text = edited ? after : before.text;
    await until(async () => (await status()).cursor === baseline.cursor + Number(edited)
      && (await word()).blocks[0].text === text, 'one title edit in the AST');
    await expect(title, text);
  };
  await verify(true);
  await checkpoint('edited', true, false);
  await history('撤销');
  await verify(false);
  await checkpoint('undone', false, false);
  await history('重做');
  await verify(true);
  await checkpoint('redone', true, false);
  await shot('t006-title-dirty');

  // Hold just this test document's first save before the write. All other
  // actions, including the explicit retry, run through the real document API.
  const failure = 'T006 模拟一次写入失败';
  let attempts;
  await evaluate(`(async () => {
    const { Workbench } = await import(document.querySelector('script[type=module][src$="/ui/web.js"]').src);
    const original = window.fetch;
    const originalAlert = Workbench.prototype.alert;
    const hold = Promise.withResolvers();
    const state = window.t006Save = { attempts:0, release:hold.resolve, restore() {
      hold.resolve();
      window.fetch = original;
      Workbench.prototype.alert = originalAlert;
    } };
    Workbench.prototype.alert = function(message) {
      originalAlert.call(this, message);
      if (message instanceof Error && message.message === ${JSON.stringify(failure)}) {
        this.dismissError(new Error(message.message));
        state.retained = document.querySelector('#notice').textContent === message.message;
      }
    };
    window.fetch = async function(url, options) {
      if (url === '/api/action' && options?.method === 'POST' && typeof options.body === 'string') {
        const request = JSON.parse(options.body);
        if (request.action === 'document.save' && request.args?.id === ${JSON.stringify(id)} && ++state.attempts === 1) {
          await hold.promise;
          return Response.json({ error:${JSON.stringify(failure)} }, { status:503 });
        }
      }
      return original.call(this, url, options);
    };
  })()`);
  try {
    await mouseClick(save);
    await until(() => evaluate('window.t006Save.attempts === 1'), 'save reaches the isolated document API');
    await checkpoint('pending', true, true);
    await shot('t006-pending');
    await evaluate('window.t006Save.release()');
    await checkpoint('failed', true, false, failure);
    assert.equal(await evaluate('window.t006Save.retained'), true,
      'a different error with identical text cannot dismiss the active save failure');
    await verify(true);
    await shot('t006-failed-unsaved');
    await mouseClick(save);
    await checkpoint('saved', false, false);
    assert.ok(!trace.at(-1).notice.includes(failure), 'retry immediately dismisses its own failure');
    attempts = await evaluate('window.t006Save.attempts');
    assert.equal(attempts, 2);
    assert.notEqual(digest(path), originalHash);
    await verify(true);
    await shot('t006-saved');
  } finally {
    await evaluate('window.t006Save.restore(); delete window.t006Save');
  }

  await reopenSavedOffice(name, title);
  await checkpoint('reopened', false, false);
  assert.ok(!trace.at(-1).notice.includes(failure), 'failure is absent on reopening');
  await expect(title, after);
  const reopened = await word();
  const expected = structuredClone(before);
  assert.equal(expected.runs.length, 1);
  expected.text = expected.runs[0].text = after;
  assert.deepEqual(reopened.blocks[0], expected, 'title keeps its original paragraph and character styling');
  assert.deepEqual(reopened.blocks.slice(1), initial.blocks.slice(1), 'no changes outside the title');
  assert.equal(digest(source), originalHash);
  await shot('t006-reopened');
  record('t006-save', name, { originalHash, savedHash:digest(path), attempts, trace,
    before:before.text, after, style:expected.styleId, unmodifiedBlocks:initial.blocks.length - 1 });
  passed('DOCX-T-006');
}
