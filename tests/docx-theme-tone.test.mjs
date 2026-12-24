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
import { wordThemeTone, resolveWordThemeColor } from '../dist/tree/node_modules/@mokrew/docx-shared/dist/theme-tone.js';

test('theme bands retain their authored channel boundaries when read or selected', () => {
  assert.equal(wordThemeTone('4F81BD','3F'),'D3DFEE');
  assert.equal(wordThemeTone('4F81BD','19'),'EDF2F8');
  assert.equal(wordThemeTone('4F81BD','99'),'95B3D7');
  assert.equal(wordThemeTone('336699','CC'),'4784C1');
  assert.equal(wordThemeTone('336699',undefined,'CC'),'28517A');
  assert.equal(wordThemeTone('808080','99'),'B2B2B2');
  assert.equal(wordThemeTone('808080',undefined,'80'),'404040');
});

test('zero, identity, grayscale and absent modifiers have distinct theme semantics', () => {
  for (const value of ['0088FF','000000','FFFFFF','808080','FF0000']) {
    assert.equal(wordThemeTone(value,'00'),'FFFFFF');
    assert.equal(wordThemeTone(value,undefined,'00'),'000000');
    assert.equal(wordThemeTone(value,'FF'),value);
    assert.equal(wordThemeTone(value,undefined,'FF'),value);
    assert.equal(wordThemeTone(value,'1','invalid'),value);
  }
  assert.equal(wordThemeTone('000000','99'),'666666');
  assert.equal(wordThemeTone('FFFFFF',undefined,'BF'),'BFBFBF');
});

test('hue interpolation and luminance use their own integer boundaries', () => {
  assert.equal(wordThemeTone('4F81BD','CC'),'7299CA');
  assert.equal(wordThemeTone('4F81BD',undefined,'BF'),'365F91');
  assert.equal(wordThemeTone('8064A2','40'),'DFD8E7');
  assert.equal(wordThemeTone('F79646','80'),'FBCAA2');
  assert.equal(wordThemeTone('F79646','01'),'FFFEFE');
  assert.equal(wordThemeTone('336699','99'),'75A2D1');
  assert.equal(wordThemeTone('C0504D','33'),'F2DBDB');
  assert.equal(wordThemeTone('C0504D',undefined,'10'),'0C0404');
});

test('table previews and document surfaces resolve the same role once before applying a modifier', () => {
  const palette = Object.freeze({accent1:'4F81BD',accent2:'C0504D',dk2:'336699'});
  const theme = Object.freeze({authored:true,palette,mappings:{accent2:'accent1',accent1:'dark2'}});
  assert.equal(resolveWordThemeColor(theme,'accent2','3F'),'D3DFEE');
  assert.equal(resolveWordThemeColor(theme,'accent1',undefined,'CC'),'28517A');
  assert.equal(resolveWordThemeColor(theme,'text2'),'336699');
  assert.equal(resolveWordThemeColor({...theme,authored:false},'accent2','3F'),undefined);
  for (const token of ['none','accent6','constructor','toString',undefined])
    assert.equal(resolveWordThemeColor(theme,token),undefined);
});
