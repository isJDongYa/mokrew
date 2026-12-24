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
import { test } from 'node:test';
import { tableStylePresets } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/ui/word-table-presets.js';

const table = (id, name, extra) => ({ type:'table', id, name, ...extra });

test('table preset selection carries the original style reference through renamed IDs', () => {
  const plain = table('base','Normal Table',{default:true});
  const neutral = table('a','Light Shading');
  const blue = table('35','Light Shading Accent 1');
  const red = table('-12','Light Shading Accent 2');
  const local = table('MediumGrid1-Accent4','网格');
  const styles = [plain,neutral,blue,red,local];
  const saved = structuredClone(styles);
  const choices = tableStylePresets(styles);
  assert.equal(choices.find('TableNormal',1),plain);
  assert.equal(choices.find('LightShading',1),blue);
  assert.equal(choices.find('LightShading',2),red);
  assert.equal(choices.find('LightShading',6),neutral);
  assert.equal(choices.find('MediumGrid1',4),local);
  assert.deepEqual(styles.map(choices.accent),[0,0,1,2,4]);
  assert.deepEqual(styles,saved);
});

test('ambiguous, conflicting and custom styles do not hijack preset commands', () => {
  const base = table('b','Light List');
  const one = table('31','Light List Accent 1');
  const copy = table('32','light list accent 1');
  const custom = table('LightList-Accent1','Light List Accent 1',{customStyle:true});
  const text = {...one,type:'paragraph'};
  assert.equal(tableStylePresets([text,custom]).find('LightList',1),undefined);
  assert.equal(tableStylePresets([custom,text,one]).find('LightList',1),one);
  for (const values of [[base,one,copy],[base,copy,one]])
    assert.equal(tableStylePresets(values).find('LightList',1),undefined);
  const mismatched = table('LightList-Accent1','Light List Accent 2');
  assert.equal(tableStylePresets([mismatched]).find('LightList',1),undefined);
  assert.equal(tableStylePresets([mismatched]).find('LightList',2),undefined);
});
