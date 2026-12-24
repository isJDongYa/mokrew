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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, strFromU8 } from 'fflate';

const name = 'pptx-49-native-office-math-and-subexpressions.pptx';
export const pptxOfficeMathFixtures = [name];

export async function checkPptxOfficeMathDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf, toggleMax,
    resize, project, savedChecklistSamples, ui, waitForForm, call, activeDocument, host, mouseClick, tree } = context;
  const surface = '.document-body .slide-surface';
  const page = index => surface + '[data-document-page="' + index + '"]:not([hidden])';
  const shape = (index,id) => page(index) + ' [data-slide-text-object="slide:' + id + '"]';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const filePath = join(project,name);
  const original = unzipSync(readFileSync(filePath));
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const formula = (index,id) => shape(index,id) + ' math[data-slide-math]';
  const observations = {};
  async function agent(shapeId, address) {
    const id = await activeDocument();
    const response = await host.runtime.dispatch('document.preview', {
      id, view: 'pptx-agent-ast', selector: { scope: 'math', page: 1, shapeId, paragraph: 0, equation: 0, address, limit: 1 },
    });
    const status = await host.runtime.dispatch('document.status', { id });
    assert.equal(response.content.revision, status.astRevision);
    assert.equal(response.document.revision, status.revision);
    assert.equal(response.content.pptx.node.address, address);
    return { revision: response.content.revision, node: response.content.pptx.node, bounds: response.content.pptx.shape.bounds };
  }
  async function jump(index) {
    await valueOf('.slide-picker',String(index));
    await exists(page(index),'equation slide ' + index);
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true)))))');
  }
  async function single() {
    await hit('single slide reader','.document-reading-controls:not([hidden]) .page-mode-controls button:nth-of-type(2)');
  }
  async function editField(selector,expected,value) {
    const target = await evaluate(ui(selector) + '.getBoundingClientRect().toJSON()');
    assert.ok(target.width > 4 && target.height > 5,JSON.stringify(target));
    const x = target.x + target.width / 2;
    const y = target.y + target.height / 2;
    await call('Input.dispatchMouseEvent',{type:'mousePressed',button:'left',x,y,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',button:'left',x,y,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mousePressed',button:'left',x,y,clickCount:2});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',button:'left',x,y,clickCount:2});
    const input = '.form-popover [aria-label="公式项内容"]';
    await exists(input,'selected native subexpression editor');
    assert.equal(await evaluate(ui(input) + '.value'),expected);
    await evaluate(ui(input) + '.value = ' + JSON.stringify(value) + ';' + ui(input) + '.closest("form").requestSubmit()');
    await waitForForm();
  }
  async function keyboardEdit(selector, expected, value) {
    await exists(selector, 'the native subexpression has a keyboard target');
    await evaluate(ui(selector) + '.focus()');
    const key = { key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...key });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...key });
    const selected = '.form-popover [aria-label="公式项内容"]';
    await exists(selected, 'keyboard editing for the selected subexpression');
    assert.equal(await evaluate(ui(selected) + '.value'), expected);
    await evaluate(ui(selected) + '.value = ' + JSON.stringify(value) + ';' + ui(selected) + '.closest("form").requestSubmit()');
    await waitForForm();
  }
  async function fractionGeometry(selector, x, exponent, denominator) {
    await exists(selector + ' mfrac msup', 'native fraction with superscript');
    await until(() => evaluate(ui(selector + ' mfrac') + '?.textContent === ' + JSON.stringify(x+exponent+denominator)),
      'native fraction renders its current parts');
    const measured = await evaluate(`(() => {
      const fraction = ${ui(selector)}.querySelector('mfrac');
      const [base, power] = fraction.querySelector('msup').children;
      const numerator = fraction.children[0];
      const denominator = fraction.children[1];
      return [base,power,numerator,denominator,fraction].map(node => [node.textContent,node.getBoundingClientRect().toJSON()]);
    })()`);
    assert.deepEqual(measured.slice(0,4).map(([text]) => text),[x,exponent,x+exponent,denominator]);
    const [base,power,num,den,fraction] = measured.map(([,rect]) => rect);
    assert.ok(fraction.height > 25 && fraction.width > 12 && power.y < base.y - 2 && den.y > num.bottom + 2,
      JSON.stringify(measured));
  }

  await resize(1536,950);
  await openOffice(name,surface);
  await single();
  await jump(1);
  await fractionGeometry(formula(1,4),'x','2','4');
  observations.source = await agent('4', '0.0.1.0.2');
  assert.equal(observations.source.node.expected, '4');
  assert.equal(await evaluate(ui(formula(1,4) + ' [data-word-math-slot]') + ' === null'),true);
  assert.doesNotMatch(await evaluate(ui(page(1)) + '.textContent'),/Compatibility equation text/u);
  await shot('checklist-pptx-49-native-fraction');
  await jump(2);
  await exists(formula(2,4) + ' msqrt','native radical');
  const matrix = await evaluate(`[...${ui(formula(2,5))}.querySelectorAll('mtr')].map(row => [...row.children]
    .map(cell => [cell.textContent,cell.querySelector('mn').getBoundingClientRect().toJSON()]))`);
  assert.deepEqual(matrix.map(row => row.map(([value]) => value)),[['1','2'],['3','4']]);
  await shot('checklist-pptx-49-native-root-matrix');
  assert.ok(matrix[0][1][1].x >= matrix[0][0][1].right && matrix[1][0][1].y >= matrix[0][0][1].bottom,JSON.stringify(matrix));
  await jump(1);
  await hit('enter equation edit mode',caption('编辑') + '.document-mode');
  const leaf = formula(1,4) + ' [data-word-math-slot="0.0.1.0.2"]';
  await exists(leaf,'focusable equation denominator');
  await shot('checklist-pptx-49-equation-terms');
  await editField(leaf,'4','7');
  await fractionGeometry(formula(1,4),'x','2','7');
  const numerator = formula(1,4) + ' [data-word-math-slot="0.0.0"]';
  await keyboardEdit(numerator, 'x^2', 'x^3');
  await fractionGeometry(formula(1,4),'x','3','7');
  observations.edited = await agent('4', '0.0.1.0.2');
  assert.equal(observations.edited.node.expected, '7');
  assert.ok(observations.edited.revision > observations.source.revision);
  await hit('show Insert controls',ribbon + '[role=tab][data-office-tab="insert"]');
  await hit('insert native equation',ribbon + caption('插入公式'));
  const newMath = '.form-popover [aria-label="公式（UnicodeMath）"]';
  await exists(newMath,'new equation input');
  await evaluate(ui(newMath) + '.value = ' + JSON.stringify('\\sqrt(y)/8') + ';' + ui(newMath) + '.closest("form").requestSubmit()');
  await waitForForm();
  await exists(formula(1,5) + ' mfrac msqrt','new formula draws as native radical in fraction');
  observations.inserted = await agent('5', '0.1');
  assert.equal(observations.inserted.node.expected, '8');
  await keyboardEdit(formula(1,5) + ' [data-word-math-slot="0.1"]', '8', '9');
  await until(() => evaluate(ui(formula(1,5) + ' mfrac') + '?.lastElementChild?.textContent === "9"'),
    'the newly inserted denominator renders its latest AST value');
  observations.insertedEdited = await agent('5', '0.1');
  assert.equal(observations.insertedEdited.node.expected, '9');
  assert.ok(observations.insertedEdited.revision > observations.inserted.revision);
  await shot('checklist-pptx-49-edited-and-inserted-equation');
  await saveDocument();
  const zip = unzipSync(readFileSync(filePath));
  for (const [part,bytes] of Object.entries(original)) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(zip[part],bytes,part);
  const native = strFromU8(zip['ppt/slides/slide1.xml']);
  assert.match(native,/<m:sup><m:r><m:t>3<\/m:t><\/m:r><\/m:sup>/u);
  assert.match(native,/<a:rPr i="0" lang="en-US" sz="2800"\/><m:t>7<\/m:t>/u);
  assert.match(native,/<a14:m xmlns:m=[^>]+><m:oMath><m:f><m:num><m:rad>/u);
  assert.match(native,/<mc:Fallback>[\s\S]*?<a:t>\(√\(y\)\)\/9<\/a:t>/u);
  const fallback = strFromU8(original['ppt/slides/slide1.xml']).match(/<mc:Fallback>[\s\S]*?Compatibility equation text[\s\S]*?<\/mc:Fallback>/u)?.[0];
  assert.ok(fallback && native.includes(fallback));
  await reopenSavedOffice(name,surface);
  await single();
  await jump(1);
  await fractionGeometry(formula(1,4),'x','3','7');
  await exists(formula(1,5) + ' mfrac msqrt','native equation after reopening saved PPTX');
  assert.equal(await evaluate(ui(formula(1,5) + ' mfrac') + '?.lastElementChild?.textContent'), '9');
  observations.coldInserted = await agent('5', '0.1');
  assert.equal(observations.coldInserted.node.expected, '9');
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  const cold = createPptxDocumentSession(filePath, readFileSync(filePath));
  try {
    observations.schema = await cold.validateSchema({});
    assert.ok(observations.schema.checkedParts > 0);
    assert.equal(observations.schema.invalidParts, 0);
  } finally { cold.close() }
  await shot('checklist-pptx-49-equation-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-49-office-math-desktop-reopened.pptx'));
  }
  await hit('edit the reopened presentation', caption('编辑') + '.document-mode');
  await hit('show the drawing deletion command', ribbon + '[role=tab][aria-label="开始"]');
  const added = page(1) + ' [data-slide-shape="5"]';
  await exists(added, 'the previously saved equation is selected for deletion');
  await evaluate(ui(added) + '.scrollIntoView({ block: "center" })');
  await mouseClick(added);
  await hit('delete the saved native equation', ribbon + caption('删除对象') + ':not(:disabled)');
  await until(() => evaluate('!' + ui(added)), 'remove the selected equation from the current canvas');
  await saveDocument();
  const afterDelete = strFromU8(unzipSync(readFileSync(filePath))['ppt/slides/slide1.xml']);
  assert.ok(afterDelete.includes(fallback));
  assert.doesNotMatch(afterDelete, /<p:cNvPr[^>]+id="5"[^>]+name="Equation"/u);
  assert.doesNotMatch(afterDelete, /<a:t>\(√\(y\)\)\/9<\/a:t>/u);
  await reopenSavedOffice(name, surface);
  await single();
  await jump(1);
  await fractionGeometry(formula(1,4), 'x', '3', '7');
  assert.equal(await evaluate('Boolean(' + ui(formula(1,5)) + ')'), false);
  observations.deletedAfterColdReopen = true;
  await shot('checklist-pptx-49-equation-deletion-reopened');
  if (savedChecklistSamples) {
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-49-office-math-deletion-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-49-office-math-desktop-evidence.json'), JSON.stringify(observations, null, 2) + '\n');
  }
  passed('PPTX-R046','PPTX-P192','PPTX-E129','PPTX-E130');
  await toggleMax(false);
}
