import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';

const name = 'pptx-49-native-office-math-and-subexpressions.pptx';
export const pptxOfficeMathFixtures = [name];

export async function checkPptxOfficeMathDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf, toggleMax,
    resize, project, savedChecklistSamples, ui, waitForForm, call } = context;
  const surface = '.document-body .slide-surface';
  const page = index => surface + '[data-document-page="' + index + '"]:not([hidden])';
  const shape = (index,id) => page(index) + ' [data-slide-text-object="slide:' + id + '"]';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const filePath = join(project,name);
  const original = unzipSync(readFileSync(filePath));
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const formula = (index,id) => shape(index,id) + ' math[data-slide-math]';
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
  await evaluate(ui(numerator) + '.focus()');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  const selected = '.form-popover [aria-label="公式项内容"]';
  await exists(selected,'keyboard editing for full numerator expression');
  assert.equal(await evaluate(ui(selected) + '.value'),'x^2');
  await evaluate(ui(selected) + '.value = "x^3";' + ui(selected) + '.closest("form").requestSubmit()');
  await waitForForm();
  await fractionGeometry(formula(1,4),'x','3','7');
  await hit('show Insert controls',ribbon + '[role=tab][data-office-tab="insert"]');
  await hit('insert native equation',ribbon + caption('插入公式'));
  const newMath = '.form-popover [aria-label="公式（UnicodeMath）"]';
  await exists(newMath,'new equation input');
  await evaluate(ui(newMath) + '.value = ' + JSON.stringify('\\sqrt(y)/8') + ';' + ui(newMath) + '.closest("form").requestSubmit()');
  await waitForForm();
  await exists(formula(1,5) + ' mfrac msqrt','new formula draws as native radical in fraction');
  await shot('checklist-pptx-49-edited-and-inserted-equation');
  await saveDocument();
  const zip = unzipSync(readFileSync(filePath));
  for (const [part,bytes] of Object.entries(original)) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(zip[part],bytes,part);
  const native = strFromU8(zip['ppt/slides/slide1.xml']);
  assert.match(native,/<m:sup><m:r><m:t>3<\/m:t><\/m:r><\/m:sup>/u);
  assert.match(native,/<a:rPr i="0" lang="en-US" sz="2800"\/><m:t>7<\/m:t>/u);
  assert.match(native,/<a14:m xmlns:m=[^>]+><m:oMath><m:f><m:num><m:rad>/u);
  assert.match(native,/<mc:Fallback>[\s\S]*?<a:t>\(√\(y\)\)\/8<\/a:t>/u);
  await reopenSavedOffice(name,surface);
  await single();
  await jump(1);
  await fractionGeometry(formula(1,4),'x','3','7');
  await exists(formula(1,5) + ' mfrac msqrt','native equation after reopening saved PPTX');
  await shot('checklist-pptx-49-equation-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-49-office-math-desktop-reopened.pptx'));
  }
  passed('PPTX-R046','PPTX-E129','PPTX-E130');
  await toggleMax(false);
}
