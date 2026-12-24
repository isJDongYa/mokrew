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
import { setTimeout as delay } from 'node:timers/promises';
import { commitSlideText, selectSlideText } from './check-pptx-text-input.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { source, inspect, expected, phase, packageCheck } from './pptx-external-hidden-handoff.mjs';

const ribbon = '.document-ribbon:not([hidden])';
const tab = text => ribbon + ' [role="tab"][aria-label="' + text + '"]';
const button = text => ribbon + ' button[aria-label="' + text + '"]:not(:disabled)';
const page = i => '.document-body .slide-surface[data-document-page="' + i + '"]:not([hidden])';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage';
const picker = show + ' select[aria-label="跳转幻灯片"]';
const modal = '.office-slide-notes-page[open]';
const notes = modal + ' textarea.office-slide-notes-page-text';

export async function checkHiddenHandoff(ctx, getPath, saveAndReopen) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, resize, savedChecklistSamples,
    shot, ui, until } = ctx;
  const original = readFileSync(getPath());
  const states = [], playback = [];
  const dispatch = async (action, fields = {}) => host.runtime.dispatch('document.' + action, { id: await activeDocument(), ...fields });
  const observe = async (label, changed, cursor) => {
    const { revision } = await until(async () => {
      const status = await dispatch('status');
      return status.cursor === cursor && status;
    }, 'P050 history position after ' + label);
    const read = async selector => (await dispatch('preview', { view: 'pptx-agent-ast', selector })).content.pptx;
    const row = await inspect(read, changed);
    states.push({ label, revision, cursor, ...row });
    return row;
  };
  const edit = async () => {
    await hit('enter native edit mode', '.document-mode[aria-label="编辑"]');
    await hit('select page 3', '.office-nav [data-slide-number="3"]');
    await until(() => evaluate('Boolean(' + ui(page(3)) + ')'), 'show page 3');
  };
  const notesPage = async current => {
    await hit('switch to View', tab('视图'));
    await hit('open notes sheet', button('备注页'));
    await until(() => evaluate(ui(notes) + '?.value === ' + JSON.stringify(current.note)
      + ' && Boolean(' + ui(modal + ' .slide-surface') + ')'), 'speaker notes text and page thumbnail');
    await shot('p050-notes-' + phase + '-' + states.length);
  };
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
    }
  };
  await resize(1685, 1049);
  await openOffice(source, page(1));
  const input = await observe('before', false, 0);
  await edit();
  await shot('p050-slide-in-' + phase);
  const edited = ['A', 'B', 'C'].includes(phase);
  if (phase === 'A') {
    await hit('start presentation tools', tab('放映'));
    await hit('remove exclusion', button('取消隐藏幻灯片'));
  } else if (phase === 'B') {
    await notesPage(input);
    await mouseClick(notes);
    await evaluate(ui(notes) + '.setSelectionRange(' + input.note.length + ',' + input.note.length + ')');
    await call('Input.insertText', { text: expected(true).note.slice(input.note.length) });
    await hit('apply appended note', modal + ' button[aria-label="应用备注"]');
  } else if (phase === 'C') {
    await hit('switch to Home', tab('开始'));
    const shape = page(3) + ' [data-slide-shape="' + input.shapeId + '"]';
    const editor = shape + ' [data-slide-inline-editor]';
    await delay(300);
    await mouseClick(shape + ' [data-slide-text-offset="0"]');
    if (!await evaluate('Boolean(' + ui(editor) + ')')) await key('F2', 113);
    await until(() => evaluate('Boolean(' + ui(editor) + ')'), 'open inline title');
    await evaluate(selectSlideText(ui(editor), 0, input.title.length));
    assert.equal(await evaluate('getSelection().toString()'), input.title);
    await call('Input.insertText', { text: expected(true).title });
    await commitSlideText(ctx);
  }
  if (edited) {
    await observe('live', true, 1);
    for (const [label, changed, cursor] of [['撤销', false, 0], ['重做', true, 1]]) {
      await hit(label, '.office-quick-actions button[aria-label="' + label + '"]:not(:disabled)');
      await observe(label, changed, cursor);
    }
    const revisions = states.map(item => item.revision);
    assert.ok(revisions.slice(1).every((v, i) => v > revisions[i]));
    assert.deepEqual(readFileSync(getPath()), original);
    await saveAndReopen({ sha256: sha256(original) });
    await edit();
  }
  const current = await observe('saved', edited, 0);
  await notesPage(current);
  await key('Escape', 27);
  await until(() => evaluate('!' + ui(modal)), 'dismiss notes preview');
  await shot('p050-slide-open-' + phase);
  for (const [title, order] of [['normal', current.normal], ['Short briefing', [1, 4, 5]]]) {
    await hit('start presentation tools', tab('放映'));
    if (title === 'normal') await hit('play visible pages', button('从头放映'));
    else {
      await hit('open authored shows', button('放映指定方案'));
      await hit('play the saved show', '[role=menuitem][aria-label="Short briefing"]');
    }
    const seen = [];
    for (const n of order) {
      if (seen.length) await hit('next slide', show + ' button[aria-label="下一页"]');
      await until(() => evaluate(ui(stage) + '?.dataset.slideId === "' + (255 + n) + '"'), 'show page ' + n);
      assert.deepEqual(await evaluate('Array.from(' + ui(picker) + '.options).map(o=>Number(o.text.split(" · ")[0]))'), order);
      assert.doesNotMatch(await evaluate(ui(stage) + '.textContent'), /Speaker note [1-5] \/|full text retained\./u);
      await shot('p050-' + phase + '-' + (title === 'normal' ? 'all' : 'show') + '-' + n);
      seen.push(n);
    }
    playback.push({ title, seen });
    await hit('exit native playback', show + ' button[aria-label="关闭"]');
  }
  const saved = readFileSync(getPath());
  const result = { ...packageCheck(original, saved, current), states, playback, input: sha256(original), output: sha256(saved) };
  copyFileSync(getPath(), join(savedChecklistSamples, 'handoff.pptx'));
  writeFileSync(join(savedChecklistSamples, 'handoff.json'), JSON.stringify(result, null, 2) + '\n');
  console.log('P050 desktop', phase, result.output);
}
