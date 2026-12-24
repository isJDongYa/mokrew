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
import { unzipSync } from 'fflate';

export const mathFixtures = ['docx-33-reservoir-flow-equations.docx', 'docx-34-intake-calibration-worksheet.docx'];

export async function checkDocxMath({ openOffice, reopenSavedOffice, saveDocument, activeDocument, host, evaluate, until, shot,
  passed, hit, click, valueOf, toggleMax, resize, project, savedChecklistSamples, call, mouseClick, ui }) {
  const currentWord = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.word;
  const equationIn = (word, id) => word.blocks.find(block => block.id === 'word:para:' + id)?.runs.find(run => run.math)?.math;

  // DOCX-33-NATIVE-MATH-BEGIN
  {
    const [name] = mathFixtures;
    const paragraph = number => '[data-paragraph="word:para:' + (33000000 + number) + '"]';
    const formula = (number, child = '') => paragraph(number) + ' math' + (child ? ' ' + child : '');
    const term = number => paragraph(number) + ' mfrac [data-word-math-slot]';
    const page = '.document-reading-controls:not([hidden]) .page-controls input[type="number"]';
    await resize(1536,960);
    await openOffice(name, formula(1,'msqrt'));
    const before = await currentWord();
    await until(() => evaluate(`Boolean(${ui(formula(3,'mmultiscripts mprescripts'))} && ${ui(formula(4,'mtable mtr:nth-child(2) mtd:nth-child(2)'))})`),
      'native pre-scripts and the Word matrix render on the physical first page');
    const layout = await evaluate(`(() => {
      const get = (source,path) => document.querySelector('[data-paragraph="word:para:'+source+'"] math '+path);
      const rows = [...get(33000006,'mtable').querySelectorAll('mtr')];
      const equals = rows.map(row => [...row.querySelectorAll('mo')].filter(mo => mo.textContent==='=').map(mo=>mo.getBoundingClientRect().left));
      return {
          fraction: [...get(33000001,'mfrac').children].map(node => node.textContent),
        radical: get(33000003,'mroot').textContent,
        radicalWidths: [
          get(33000003,'mroot').getBoundingClientRect().width,
          get(33000003,'mroot').firstElementChild.getBoundingClientRect().width,
        ],
        mathFont: getComputedStyle(get(33000003,'mroot')).fontFamily,
        hiddenRadical: get(33000001,'msqrt').textContent,
        prescripts:[...get(33000003,'mmultiscripts').children].map(node=>[node.tagName,node.textContent]),
        matrix: [...get(33000004,'mtable').querySelectorAll('mtr')].map(row=>[...row.children].map(cell=>cell.textContent)),
        delimiters: [...document.querySelectorAll('[data-paragraph="word:para:33000004"] mo[fence]')].map(mo=>mo.textContent),
        accent: get(33000004,'mover[accent="true"]').textContent,
        underline: get(33000004,'munder[accentunder="true"]').textContent,
        integral: get(33000005,'msub').textContent,
        sum: get(33000005,'munderover').textContent,
        alignment: rows.map(row=>[...row.children].map(cell=>cell.textContent)),
        equals,
        scriptSizes:[...document.querySelectorAll('[data-paragraph="word:para:33000007"] msup')].map(msup=>({
          depth: msup.children[1].style.getPropertyValue('math-depth'),
          explicitSize: msup.children[1].querySelector('[style*="font-size"]')?.style.fontSize || '',
        })),
      };
    })()`);
    assert.deepEqual(layout.fraction,['h+2','coefficient+3']);
    assert.deepEqual(layout.radical,'flow3');
    assert.ok(layout.mathFont.includes('STIX Two Math') && layout.radicalWidths[0] > layout.radicalWidths[1]);
    assert.deepEqual(layout.scriptSizes,[{depth:'add(1)',explicitSize:''},{depth:'add(-1)',explicitSize:'18pt'}]);
    assert.equal(layout.hiddenRadical,'h+2');
    assert.deepEqual(layout.prescripts,[['mrow','C'],['mprescripts',''],['mrow','6'],['mrow','14']]);
    assert.deepEqual(layout.matrix,[['a','2'],['3','d']]);
    assert.deepEqual(layout.delimiters,['[',',',']']);
    assert.equal(layout.accent,'q̂');
    assert.equal(layout.underline,'t_');
    assert.equal(layout.integral,'∫0');
    assert.equal(layout.sum,'∑i=1N');
    assert.deepEqual(layout.alignment,[['Q','=R','','+L','=T'],['Total','=AB+CD','','+Loss','=T']]);
    assert.ok(layout.equals[0].every((left,index) => Math.abs(left - layout.equals[1][index]) < 1),
      JSON.stringify(layout.equals));
    await shot('checklist-docx-33-first-page');
    await valueOf(page,'2');
    await shot('checklist-docx-33-aligned-arrays');
    await valueOf(page,'1');
    await click('button.document-mode[aria-label="编辑"]');
    await until(() => evaluate(`Boolean(${ui(term(1))})`),'the DOCX editor exposes native term controls');
    const denominator = formula(1,'mfrac [data-word-math-slot="0.1.0.0"]');
    const reopenEdit = (source, value) => evaluate(`(() => {
      const term = ${ui(source)};
      term.focus();
      term.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true}));
      const field = document.querySelector('.form-popover input[aria-label="公式项内容"]');
      if (!field) throw new Error('equation term field did not open');
      field.value = ${JSON.stringify(value)};
      field.form.requestSubmit();
    })()`);
    await reopenEdit(denominator,'coefficient+5');
    await until(() => evaluate(`${ui(denominator)}?.textContent === 'coefficient+5' && !${ui('.form-popover')}`),
      'the selected denominator updates without replacing its native ancestor');
    assert.equal(await evaluate(`${ui(formula(2,'mfrac'))}.textContent.includes('coefficient+3')`),true);
    await evaluate(`(() => {
      const p = ${ui(paragraph(8))};
      p.scrollIntoView({block:'center'});
      p.focus({preventScroll:true});
      const range = document.createRange(); range.selectNodeContents(p); range.collapse(false);
      const selection=window.getSelection(); selection.removeAllRanges(); selection.addRange(range);
      p.dispatchEvent(new PointerEvent('pointerup',{bubbles:true}));
    })()`);
    await hit('show Word equation insert tools','[role=tab][aria-label="插入"]');
    await hit('insert a real OMML fraction template at the source caret', 'button[aria-label="分式"]:not(:disabled)');
    await until(() => evaluate(`document.querySelectorAll(${JSON.stringify(formula(8,'[data-word-math-placeholder]'))}).length === 2`),
      'empty native fraction survives AST reprojection with two placeholders');
    await until(() => evaluate(`(() => {
      const target = ${ui(formula(8,'mfrac'))}.getBoundingClientRect();
      const viewport = document.querySelector('.document-body').getBoundingClientRect();
      return target.top >= viewport.top && target.bottom <= viewport.bottom;
    })()`), 'native equation insertion preserves the visible editable source anchor');
    await shot('checklist-docx-33-fraction-placeholders');
    const numerator = formula(8,'mfrac [data-word-math-slot="0.0.0.0"]');
    await reopenEdit(numerator,'sourceLevel');
    await until(() => evaluate(`${ui(numerator)}?.textContent === 'sourceLevel' && !${ui('.form-popover')}`),
      'typing into the first placeholder retains the other source placeholder');
    assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(formula(8,'[data-word-math-placeholder]'))}).length`),1);
    await saveDocument();
    const bytes=readFileSync(join(project,name));
    assert.equal(unzipSync(bytes)['word/document.xml'] instanceof Uint8Array,true);
    if (process.env.MOKREW_DOCX_MATH_SAVED) writeFileSync(process.env.MOKREW_DOCX_MATH_SAVED,bytes);
    await reopenSavedOffice(name, formula(1,'mfrac'));
    assert.equal(await evaluate(ui(formula(1,'mfrac')) + '.children[1].textContent'),'coefficient+5');
    await valueOf(page,'2');
    await until(() => evaluate(`${ui(formula(8,'mfrac'))}?.textContent === 'sourceLevel□'`),'saved math and the other placeholder both persist in Word preview');
    const after = await currentWord();
    for (let row = 2; row <= 7; row++) {
      const id = 33000000 + row;
      assert.deepEqual(equationIn(after, id)?.ast,equationIn(before, id)?.ast,'adjacent native formula is unchanged');
    }
    assert.equal(await evaluate(ui(formula(8,'mfrac [data-word-math-placeholder]')) + '?.textContent'),'□');
    await shot('checklist-docx-33-native-math-saved');
    if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,name));
    passed('DOCX-P263','DOCX-P264','DOCX-P265','DOCX-P266','DOCX-P267','DOCX-P268','DOCX-P269','DOCX-P270','DOCX-P271','DOCX-E195','DOCX-E196','DOCX-E199');
    await toggleMax(false);
    await resize(1280,900);
  }
  // DOCX-33-NATIVE-MATH-END

  // DOCX-34-LINEAR-MATH-BEGIN
  {
    const [, name] = mathFixtures;
    const equation = row => '[data-paragraph="word:para:' + (34000000 + row) + '"] [data-word-equation-ordinal="0"]';
    const linear = row => equation(row) + ' .word-equation-linear';
    const professional = row => equation(row) + ' math';
    const inputMode = 'button[aria-label="线性输入"]';
    const layoutMode = 'button[aria-label="专业排版"]';
    const source = '(v_(in)^2+a)/(√(3&H+1))';
    const corrected = '(v_(in)^2+b)/(√(3&H+4))';
    const amended = corrected + '+z^3';
    const originalBytes = readFileSync(join(project,name));
    await resize(1536,960);
    await openOffice(name,'.office-page mfrac');
    const before = await currentWord();
    await click('button.document-mode[aria-label="编辑"]');
    const selectEquation = async row => {
      await until(() => evaluate(`Boolean(${ui(equation(row))})`),'editor equation anchor');
      await evaluate(`(() => {
        const target=${ui(equation(row))};
        target.scrollIntoView({block:'nearest'});
        target.focus({preventScroll:true});
      })()`);
      await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
      await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
      await until(() => evaluate(`Boolean(${ui('[role=tab][aria-label="公式工具"][aria-selected=true]')} && ${ui(inputMode)})`),'actual equation context tools');
    };
    const openLinear = async (row, value) => {
      await selectEquation(row);
      await mouseClick(inputMode);
      await until(() => evaluate(`${ui(linear(row))}?.value === ${JSON.stringify(value)}
        && document.activeElement === ${ui(linear(row))}
        && ${ui(inputMode)}?.getAttribute('aria-pressed') === 'true'`), 'editable canonical UnicodeMath is shown inline and focused');
    };
    const typeLinear = async (row, value) => {
      await evaluate(`${ui(linear(row))}.focus(); ${ui(linear(row))}.select()`);
      await call('Input.insertText', { text:value });
      await until(() => evaluate(`${ui(linear(row))}?.value === ${JSON.stringify(value)}`),'actual input event replaces selected UnicodeMath');
    };
    const state = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
    await openLinear(1,source);
    assert.equal((await state()).dirty,false);
    await shot('checklist-docx-34-linear');
    await mouseClick(layoutMode);
    await until(() => evaluate(`Boolean(${ui(professional(1) + ' mfrac mroot')} && !${ui(linear(1))}
      && ${ui(layoutMode)}?.getAttribute('aria-pressed') === 'true')`), 'professional mode restores the exact native nested structure without a write');
    assert.equal((await state()).dirty,false);
    assert.deepEqual(readFileSync(join(project,name)),originalBytes);
    await openLinear(3,'[\\matrix(a&2@3&d)]');
    await mouseClick(layoutMode);
    await until(() => evaluate(`Boolean(${ui(professional(3) + ' mtable mtr:nth-child(2) mtd:nth-child(2)')})`), 'reversible matrix and enclosing native brackets');
    await selectEquation(4);
    await mouseClick(inputMode);
    await until(() => evaluate(`document.body.innerText.includes('无法在线性显示中保留')
      && !${ui(linear(4))} && ${ui(professional(4) + ' mfrac')}?.getAttribute('linethickness') === '0'`),
      'unsupported unbarred fraction remains the original professional structure with a visible reason');
    assert.equal((await state()).dirty,false);
    await openLinear(1,source);
    await typeLinear(1,'x/(');
    await mouseClick(layoutMode);
    await until(() => evaluate(`${ui(linear(1))}?.getAttribute('aria-invalid') === 'true'
      && ${ui(linear(1))}.value === 'x/('`), 'a malformed formula retains the editable draft and makes no write');
    assert.equal((await state()).dirty,false);
    await typeLinear(1,corrected);
    await mouseClick(layoutMode);
    await until(() => evaluate(`Boolean(${ui(professional(1) + ' mfrac mroot')} &&
      ${ui(professional(1))}?.textContent.includes('H+4') &&
      !${ui(professional(1))}?.textContent.includes('+z3') &&
      ${ui(professional(2))}?.textContent.includes('H+1'))`),
      'valid linear edits build up native nested terms with the witness intact');
    assert.equal((await state()).dirty,true);
    await shot('checklist-docx-34-professional');
    await openLinear(1,corrected);
    await typeLinear(1,amended);
    await mouseClick('.office-quick-actions button[aria-label="保存"]');
    await until(async () => !(await state()).dirty && await evaluate(`Boolean(
      ${ui(professional(1))}?.textContent.endsWith('+z3') && !${ui(linear(1))})`),
      'Save commits the inline draft as a new native exponent and saves the original file');
    if (process.env.MOKREW_DOCX_LINEAR_SAVED) writeFileSync(process.env.MOKREW_DOCX_LINEAR_SAVED,readFileSync(join(project,name)));
    await openLinear(1,amended);
    await mouseClick(layoutMode);
    await reopenSavedOffice(name, '.office-page mfrac');
    const reopenedFormula = '[data-paragraph="word:para:34000001"] math';
    await until(() => evaluate(`Boolean(${ui(reopenedFormula + ' mfrac mroot')} && !${ui('.word-equation-linear')}
      && ${ui(reopenedFormula)}?.textContent.endsWith('+z3'))`),
      'read-only mode paints the committed native equation');
    const after = await currentWord();
    assert.equal(equationIn(after, 34000001)?.linear,amended);
    for (const id of [34000002, 34000003, 34000004]) {
      assert.deepEqual(equationIn(after, id)?.ast,equationIn(before, id)?.ast,'unmodified or opaque formula is preserved');
    }
    if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,name));
    await shot('checklist-docx-34-reopened-professional');
    passed('DOCX-E197', 'DOCX-E198');
    await toggleMax(false);
    await resize(1280,900);
  }
  // DOCX-34-LINEAR-MATH-END
}
