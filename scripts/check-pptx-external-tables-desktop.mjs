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
import { selectSlideText } from './check-pptx-text-input.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { tableExpected, tablePhase, tableFile, inspectTableHandoff, tableParts } from './pptx-external-tables-handoff.mjs';

const ribbon = '.document-ribbon:not([hidden])';
const paper = n => '.document-body .slide-surface[data-document-page="' + n + '"]:not([hidden])';
const cell = id => paper(1) + ' td[data-slide-cell="6:cell:' + id + '"]';

export async function checkTableHandoff(ctx,getPath,saveAndReopen) {
  const { activeDocument,call,evaluate,host,hit,mouseClick,openOffice,resize,savedChecklistSamples,shot,
    ui,until } = ctx;
  const original = readFileSync(getPath());
  const states = [];
  const dispatch = async (op,params = {}) => host.runtime.dispatch('document.' + op,{ id:await activeDocument(), ...params });
  const read = async selector => (await dispatch('preview',{view:'pptx-agent-ast',selector})).content.pptx;
  const observe = async (label,changed,cursor) => {
    const { revision } = await until(async () => {
      const status = await dispatch('status');
      return status.cursor === cursor && status;
    },'table history after ' + label);
    const state = await inspectTableHandoff(read,changed);
    states.push({ label, revision, cursor, ...state });
    return state;
  };
  const edit = async () => {
    await hit('enter edit mode','.document-mode[aria-label="编辑"]');
    await hit('go to the handover register','.office-nav [data-slide-number="1"]');
    await until(() => evaluate('Boolean(' + ui(cell('1:1')) + ')'),'show the merged west bay cell');
  };
  await resize(1780,1060);
  await openOffice(tableFile,paper(1));
  await edit();
  const before = await observe('before',false,0);
  if (tablePhase !== 'verify') {
    const next = tableExpected(true);
    if (tablePhase === 'B') {
      await mouseClick(cell('1:4'));
      await hit('table tools',ribbon + ' [role=tab][aria-label="表格工具"]');
      const width = ribbon + ' input[aria-label="列宽 (厘米)"]';
      await ctx.valueOf(width,String(next.width/360000));
    } else {
      await hit('home',ribbon + ' [role=tab][aria-label="开始"]');
      await mouseClick(cell('1:1') + ' [data-slide-text-offset="0"]');
      const editor = cell('1:1') + '[data-slide-inline-editor]';
      await until(() => evaluate('document.activeElement===' + ui(editor)),'edit the merged cell');
      await evaluate(selectSlideText(ui(editor),0,before.text.length));
      assert.equal(await evaluate('getSelection().toString()'),before.text);
      await call('Input.insertText',{text:next.text});
      await mouseClick(cell('0:0'));
    }
    await observe('live',true,1);
    for (const [name,changed,cursor] of [['撤销',false,0],['重做',true,1]]) {
      await hit(name,'.office-quick-actions button[aria-label="' + name + '"]:not(:disabled)');
      await observe(name,changed,cursor);
    }
    assert.deepEqual(readFileSync(getPath()),original);
    await saveAndReopen({sha256:sha256(original)});
    await edit();
  }
  const state = await observe(tablePhase === 'verify' ? 'final check' : 'reopened',true,0);
  await shot('handoff-075-' + tablePhase + '-register');
  await hit('navigate to the two remaining tables','.office-nav [data-slide-number="3"]');
  await until(() => evaluate('Boolean(' + ui(paper(3) + ' td[data-slide-cell="7:cell:2:2"]') + ')'),'show the final row');
  await shot('handoff-075-' + tablePhase + '-control');
  const final = readFileSync(getPath());
  const result = tableParts(original,final,state);
  assert.deepEqual(readFileSync(process.env.MOKREW_PPTX_EXTERNAL_SOURCE),original);
  if (savedChecklistSamples) {
    copyFileSync(getPath(),join(savedChecklistSamples,'handoff.pptx'));
    writeFileSync(join(savedChecklistSamples,'handoff.json'),JSON.stringify({
      input:sha256(original),output:sha256(final),states,result,tablePhase,saveAs:process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS === '1',
    },null,2)+'\n');
  }
  ctx.passed('PPTX External table handoff ' + tablePhase);
}
