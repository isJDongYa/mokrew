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
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { sharedFile, sharedPhase, expectedShared, inspectShared, checkSharedParts, verify } from './pptx-external-shared-handoff.mjs';

const ribbon = '.document-ribbon:not([hidden])';
const page = n => '.document-body .slide-surface[data-document-page="' + n + '"]:not([hidden])';

export async function checkSharedHandoff(ctx,getPath,saveAndReopen) {
  const { activeDocument,call,evaluate,host,hit,mouseClick,openOffice,resize,savedChecklistSamples,shot,
    ui,until,valueOf,waitForForm } = ctx;
  const original = readFileSync(getPath());
  const states = [];
  const dispatch = async (op,params = {}) => host.runtime.dispatch('document.' + op,{ id:await activeDocument(), ...params });
  const read = async selector => (await dispatch('preview',{view:'pptx-agent-ast',selector})).content.pptx;
  const observe = async (label,changed,cursor) => {
    const { revision } = await until(async () => {
      const status = await dispatch('status');
      return status.cursor === cursor && status;
    },'chart history after ' + label);
    const state = await inspectShared(read,changed);
    states.push({ label, revision, cursor, ...state });
    return state;
  };
  const navigate = async n => {
    await hit('show slide ' + n,'.office-nav [data-slide-number="' + n + '"]');
    const shape = page(n) + ' [data-slide-shape="5"]';
    await until(() => evaluate('Boolean(' + ui(shape + ' .office-chart') + ')'),'render chart on ' + n);
    return shape;
  };
  const edit = async () => {
    await hit('enter edit mode','.document-mode[aria-label="编辑"]');
    return navigate(sharedPhase === '138-B' ? 3 : 2);
  };
  await resize(1780,1060);
  await openOffice(sharedFile,page(1));
  const frame = await edit();
  await observe('before',false,0);
  if (!verify) {
    await mouseClick(frame);
    await until(() => evaluate('Boolean(' + ui(frame+'.office-active-object') + ')'),'activate page two chart');
    const next = expectedShared(2,true);
    if (sharedPhase === '138-B') {
      await hit('chart tools',ribbon + ' [role=tab][aria-label="图表工具"]');
      await valueOf(ribbon + ' select[aria-label="图例"]:not(:disabled)','r');
    } else if (sharedPhase === '137-A' || sharedPhase === '137-C') {
      await hit('select native frame tools',ribbon + ' [data-office-tab="shape"]');
      await hit('open width and height',ribbon + ' button[aria-label="位置与尺寸"]:not(:disabled)');
      const width = sharedPhase === '137-A';
      const label = width ? '宽' : '高';
      await valueOf('.form-popover input[aria-label="' + label + '（英寸）"]',String((width ? next.bounds.width : next.bounds.height)/914400));
      await hit('resize this frame only','.form-popover button[type=submit]');
      await waitForForm();
    } else {
      await hit('chart tools',ribbon + ' [role=tab][aria-label="图表工具"]');
      await mouseClick(ribbon + ' button[aria-label="编辑图表数据"]:not(:disabled)');
      const popup = '.office-slide-chart-editor';
      const point = sharedPhase === '138-A' ? 0 : 1;
      const field = sharedPhase === '137-B' ? '名称' : '数值 · ' + (point+1);
      const input = popup + ' input[aria-label="系列 1 · ' + field + '"]';
      await until(() => evaluate('Boolean(' + ui(input) + ')'),'show chart input ' + field);
      const scope = popup + ' input[name="chart-data-scope"]';
      assert.equal(await evaluate('Boolean(' + ui(scope) + ')'),next.shared);
      if (next.shared) {
        assert.equal(await evaluate(ui(scope + ':checked') + '.value'),'selection');
        await mouseClick(scope + '[value="shared"]');
        await until(() => evaluate(ui(scope + ':checked') + '.value === "shared"'),'update both referencing charts');
      }
      await mouseClick(input);
      await evaluate(ui(input) + '.select()');
      await call('Input.insertText',{ text:sharedPhase === '137-B' ? next.name : String(next.values[0][point]) });
      await shot('handoff-' + sharedPhase + '-scope');
      await mouseClick(popup + ' button[type=submit]');
      await until(() => evaluate('!' + ui(popup)),'dismiss chart data form');
    }
    await observe('live',true,1);
    for (const [name,changed,cursor] of [['撤销',false,0],['重做',true,1]]) {
      await hit(name,'.office-quick-actions button[aria-label="' + name + '"]:not(:disabled)');
      await observe(name,changed,cursor);
    }
    assert.deepEqual(readFileSync(getPath()),original);
    await saveAndReopen({ sha256:sha256(original) });
    await edit();
  }
  const state = await observe(verify ? 'final check' : 'reopened',true,0);
  if (sharedPhase === '138-B') await navigate(2);
  await shot('handoff-' + sharedPhase + '-bar');
  await navigate(3);
  await shot('handoff-' + sharedPhase + '-second');
  const final = readFileSync(getPath());
  const result = checkSharedParts(original,final,state);
  assert.deepEqual(readFileSync(process.env.MOKREW_PPTX_EXTERNAL_SOURCE),original);
  if (savedChecklistSamples) {
    copyFileSync(getPath(),join(savedChecklistSamples,'handoff.pptx'));
    writeFileSync(join(savedChecklistSamples,'handoff.json'),JSON.stringify({
      input:sha256(original), output:sha256(final), sharedPhase, states, result,
      saveAs:process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS === '1',
    },null,2)+'\n');
  }
  ctx.passed('PPTX External chart ownership ' + sharedPhase);
}
