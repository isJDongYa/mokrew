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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { commitSlideText, enterSlideFormat, selectSlideText, slideFormatInput, slideTextEditor } from './check-pptx-text-input.mjs';

export const pptxTextRangeFixtures = ['pptx-21-text-ranges-symbols-and-fields.pptx', 'pptx-22-paragraph-properties-and-lists.pptx'];

export async function checkPptxTextRanges(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project,
    readable, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until,
    valueOf, waitForForm } = context;
  await resize(1536, 944);
  if (savedChecklistSamples) mkdirSync(savedChecklistSamples, { recursive: true });
  // PPTX-TEXT-RANGES-BEGIN
  {
    const name = 'pptx-21-text-ranges-symbols-and-fields.pptx';
    const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
    const node = id => paper + ' [data-slide-shape="' + id + '"]';
    const control = label => 'button[aria-label="' + label + '"]:not(:disabled)';
    const tab = label => hit(label, '[role=tab][aria-label="' + label + '"]');
    const action = label => hit(label, control(label));
    const visible = selector => evaluate(`Boolean(${ui(selector)})`);
    await until(() => visible('.file-row[aria-label="' + name + '"]'), 'PPTX text fixture in explorer');
    await openOffice(name, paper);
    await action('编辑');
    let documentId = await activeDocument();
    const deck = async () => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' })).content.presentation;
    const source = async title => (await deck()).slides[0].elements.find(item => item.name === title);
    const note = await source('Working note');
    const stamp = await source('Evidence stamp');
    await until(() => visible(node(note.id)), 'the native mixed-script working note loads');
    await tab('开始');
    const runEditor = node(note.id) + ' ' + slideTextEditor;
    await evaluate(`(() => {
      const shape = ${ui(node(note.id))};
      shape.focus();
      shape.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
    })()`);
    await until(() => visible(runEditor), 'the inline text is available for real pointer selection');
    const points = await evaluate(`(() => {
      const runs = [...${ui(runEditor)}.querySelectorAll('[data-slide-text-offset]')];
      return [6, 8].map(index => {
        const span = runs.find(run => Number(run.dataset.slideTextOffset) + Number(run.dataset.slideTextLength) >= index);
        const caret = document.createRange();
        caret.setStart(span.firstChild, index - Number(span.dataset.slideTextOffset));
        caret.collapse(true);
        const box = caret.getBoundingClientRect();
        return { x: box.x, y: box.y + box.height / 2 };
      });
    })()`);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...points[0], button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...points[1], button: 'left', buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...points[1], button: 'left', clickCount: 1 });
    await until(() => evaluate("window.getSelection().toString() === 'AF'"),
      'a mouse drag selects only AF across the native run boundary');
    passed('PPTX-E131');
    await shot('checklist-pptx-inline-mouse-selection');
    const segment = node(note.id) + ' [data-slide-text-offset="6"]';
    const rendered = (query, expected) => evaluate(`Boolean(${ui(segment)}) &&
      (${query.replaceAll('$span', ui(segment))}) === ${JSON.stringify(expected)}`);
    const styled = async (id, field, expected, run, css, cssExpected) => {
      await run();
      await until(async () => {
        const view = await source('Working note');
        const rows = view.textBody.paragraphs[0].runs;
        const selected = rows.filter(item => item.text === 'A' || item.text === 'F');
        return selected.length === 2 && selected.every(item => item[field] === expected) &&
          rows.find(item => item.text === 'S')?.[field] !== expected && rows.find(item => item.text === 'E')?.[field] !== expected &&
          await rendered(css, cssExpected);
      }, 'the selected native characters render ' + field + ' while the neighboring letters keep their style');
      passed('PPTX-E' + id);
    };
    await styled(135, 'fontFamily', 'Georgia', () => enterSlideFormat(context, slideFormatInput('字体'), 'Georgia'),
      "$span.style.fontFamily.includes('Georgia')", true);
    await until(() => evaluate(`document.activeElement === ${ui(runEditor)} && window.getSelection().toString() === 'AF'`),
      'focus and selection return to the exact offsets after native formatting');
    await styled(136, 'fontSize', 32, () => enterSlideFormat(context, slideFormatInput('字号'), '32'),
      "parseFloat(getComputedStyle($span).fontSize) > parseFloat(getComputedStyle($span.previousElementSibling).fontSize) * 1.05", true);
    await styled(137, 'bold', true, () => action('加粗'), '$span.style.fontWeight', 'bold');
    await styled(138, 'italic', true, () => action('斜体'), '$span.style.fontStyle', 'italic');
    await styled(139, 'underline', 'single', () => action('下划线'), "$span.style.textDecorationLine.includes('underline')", true);
    await styled(140, 'strike', 'sngStrike', () => action('删除线'), "$span.style.textDecorationLine.includes('line-through')", true);
    await styled(141, 'baseline', 30, () => action('上标'), '$span.style.verticalAlign', '30%');
    await styled(142, 'baseline', -25, () => action('下标'), '$span.style.verticalAlign', '-25%');
    await styled(143, 'spacing', 2.25, async () => {
      await action('字距');
      await evaluate(`(() => { const input = ${ui('.form-popover input[aria-label="字距（pt）"]')};
        input.value = '2.25'; input.form.requestSubmit(); })()`);
      await waitForForm();
    }, "parseFloat(getComputedStyle($span).letterSpacing) > 0", true);
    await styled(144, 'highlight', '#FFE188', () => valueOf('input[aria-label="文字高亮"]', '#ffe188'),
      '$span.style.backgroundColor', 'rgb(255, 225, 136)');
    await styled(145, 'color', '#623D88', () => valueOf('input[aria-label="文字颜色"]', '#623d88'),
      '$span.style.color', 'rgb(98, 61, 136)');
    assert.equal((await source('Working note')).text, note.text);

    await mouseClick(node(stamp.id));
    await tab('插入');
    await action('符号');
    await evaluate(`${ui('.form-popover input[aria-label="符号字符"]')}.form.requestSubmit()`);
    await waitForForm();
    await until(async () => (await source('Evidence stamp')).text.endsWith('Ω')
      && await evaluate(`${ui(node(stamp.id))}.textContent.endsWith('Ω')`), 'the Insert Symbol character is saved and rendered');
    passed('PPTX-E127');
    const stampEditor = node(stamp.id) + ' ' + slideTextEditor;
    const fieldEdits = [];
    for (const [caption, type] of [['页码字段','slidenum'], ['日期字段','datetime1']]) {
      const prior = await source(stamp.name);
      await evaluate(`(() => {
        const shape = ${ui(node(stamp.id))};
        shape.focus();
        shape.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
      })()`);
      await until(() => visible(stampEditor), 'enter the field owner');
      await evaluate(selectSlideText(ui(stampEditor), prior.text.length));
      await tab('插入');
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      const button = ':is(.document-ribbon,.office-group-popup) ' + control(caption);
      const trigger = '.document-ribbon button.office-group-trigger[aria-label="文字与形状"]';
      if (await evaluate(`Boolean(${ui(button)}?.closest('[inert]'))`)) {
        if (await evaluate(`Boolean(${ui(trigger)}?.getClientRects().length && !${ui(trigger)}.closest('[inert]'))`)) await mouseClick(trigger);
        else {
          await mouseClick('.document-ribbon button.office-group-overflow:not([hidden])');
          await mouseClick('[role=menuitem][aria-label="文字与形状"]');
        }
      }
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
      await shot('checklist-pptx-field-'+type);
      await mouseClick(button);
      const inserted = await until(async () => {
        const run = (await source(stamp.name)).textBody.paragraphs[0].runs.at(-1);
        return run.fieldType === type && run.fieldId
          && await evaluate(`document.activeElement === ${ui(stampEditor)}
            && ${ui(stampEditor)}.textContent === ${JSON.stringify(prior.text + run.text)}`) && run;
      }, 'the canvas updates with the new field before continuing to type');
      await call('Input.insertText', { text:'Q' });
      await commitSlideText(context);
      const typed = prior.text + inserted.text + 'Q';
      await until(async () => {
        const status = await host.runtime.dispatch('document.status', {id:documentId});
        return (await source(stamp.name)).text === typed && await evaluate(
          `!${ui(stampEditor)} && !${ui(node(stamp.id)+' [data-slide-text-committing]')}
            && ${ui(paper)}?.dataset.documentRevision === ${JSON.stringify(String(status.revision))}
            && ${ui(node(stamp.id))}?.textContent === ${JSON.stringify(typed)}`);
      }, 'ordinary typing follows the field');
      fieldEdits.push([inserted.fieldType,inserted.fieldId,inserted.text]);
    }
    await action('日期字段');
    const field = node(stamp.id) + ' [data-slide-field="datetime1"]';
    await until(async () => await visible(field) && (await source('Evidence stamp')).textBody.paragraphs[0].runs.some(run =>
      run.fieldType === 'datetime1' && run.fieldId && /\d/u.test(run.text)), 'a native date field appears in the selected shape');
    await saveDocument();
    const saved = unzipSync(readFileSync(join(project, name)));
    assert.match(Buffer.from(saved['ppt/slides/slide1.xml']).toString(), /<a:fld\b[^>]*\btype="datetime1"/u);
    passed('PPTX-E128');
    await shot('checklist-pptx-rich-text-and-date-fields');
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-21-rich-text-desktop-reopened.pptx'), readFileSync(join(project, name)));
    await reopenSavedOffice(name, paper);
    documentId = await activeDocument();
    const readerNode = id => paper + ' [data-slide-text-object="slide:' + id + '"]';
    const readerField = readerNode(stamp.id) + ' [data-slide-field="datetime1"]';
    await until(async () => {
      const [label, evidence] = await Promise.all([source('Working note'), source('Evidence stamp')]);
      const selected = label?.textBody.paragraphs[0].runs.filter(item => item.text === 'A' || item.text === 'F');
      return selected?.length === 2 && selected.every(item => item.fontFamily === 'Georgia' && item.bold && item.italic
        && item.baseline === -25 && item.highlight === '#FFE188' && item.color === '#623D88') &&
        evidence?.textBody.paragraphs[0].runs.some(run => run.fieldType === 'datetime1' && run.fieldId) &&
        await visible(readerField) && await evaluate(`(() => {
          const runs = [...${ui(readerNode(note.id))}.querySelectorAll('.slide-text-paragraph span')];
          return ['A', 'F'].every(letter => runs.some(run => run.textContent === letter
            && getComputedStyle(run).color === 'rgb(98, 61, 136)'));
        })()`);
    }, 'the reopened slide renders the selected rich characters and the native field');
    const finalRuns = (await source(stamp.name)).textBody.paragraphs[0].runs;
    assert.deepEqual(finalRuns.filter(run => run.fieldType).slice(0,2).map(run => [run.fieldType,run.fieldId,run.text]), fieldEdits);
    assert.deepEqual(finalRuns.slice(-5,-1).map(run => run.fieldType ?? run.text), ['slidenum','Q','datetime1','Q']);
    await shot('checklist-pptx-rich-text-reopened');
    await toggleMax(false);
  }
  // PPTX-TEXT-RANGES-END
  // PPTX-PARAGRAPHS-BEGIN
  {
    const name = 'pptx-22-paragraph-properties-and-lists.pptx';
    const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
    const node = id => paper + ' [data-slide-text-object="slide:' + id + '"]';
    const control = label => 'button[aria-label="' + label + '"]:not(:disabled)';
    const action = label => hit(label, control(label));
    await until(() => evaluate('Boolean(' + ui('.file-row[aria-label="' + name + '"]') + ')'), 'PPTX paragraph fixture in the explorer');
    await openOffice(name, paper);
    let documentId = await activeDocument();
    const model = async title => (await host.runtime.dispatch('document.preview', { id: documentId, view: 'workbench' }))
      .content.presentation.slides[0].elements.find(item => item.name === title);
    const note = await model('Flow note');
    const steps = await model('Decision steps');
    const layout = node(note.id) + ' .slide-text-box';
    const paragraphs = id => node(id) + ' .slide-text-paragraph';
    const line = (id, index = 0) => paragraphs(id) + '[data-slide-paragraph="' + index + '"]';
    const markers = () => evaluate(`Array.from(${ui(node(steps.id))}?.querySelectorAll('.slide-paragraph-marker') || [], marker => marker.textContent)`);
    await until(async () => (await markers()).join(' ') === '3. 4. 7.', 'reader paints the authored numbering, continuation and restart');
    await action('编辑');
    await hit('powerpoint home ribbon', '[role=tab][aria-label="开始"]');
    const submit = async (name, values) => {
      await action(name);
      await evaluate(`(() => {
        const form = ${ui('.form-popover form')};
        for (const [label, value] of Object.entries(${JSON.stringify(values)})) {
          const control = [...form.elements].find(item => item.getAttribute('aria-label') === label);
          if (!control) throw new Error('Missing form field: ' + label);
          control.value = value;
        }
        form.requestSubmit();
      })()`);
      await waitForForm();
    };
    const selectText = async (id, start, end = start) => {
      await mouseClick(node(id));
      await evaluate(`(() => {
        const node = ${ui(node(id))}; node.focus({ preventScroll: true });
        node.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
      })()`);
      const input = ui(node(id) + ' :is(' + slideTextEditor + ', textarea.document-inline-input)');
      await evaluate(selectSlideText(input, start, end));
      await evaluate(`${input}.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }))`);
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    };
    await mouseClick(node(note.id));
    await submit('文本框边距', { '上边距（pt）': '18', '右边距（pt）': '21', '下边距（pt）': '11', '左边距（pt）': '23' });
    await until(async () => (await model('Flow note')).textBody.properties.leftInset === 23 && await evaluate(`(() => {
      const box = ${ui(layout)};
      const style = getComputedStyle(box);
      return parseFloat(style.paddingLeft) > parseFloat(style.paddingRight) &&
        parseFloat(style.paddingTop) > parseFloat(style.paddingBottom);
    })()`), 'asymmetric native insets affect the actual text layout');
    passed('PPTX-E157');
    const offsetTop = () => evaluate(`${ui(line(note.id))}.getBoundingClientRect().top - ${ui(layout)}.getBoundingClientRect().top`);
    const top = await offsetTop();
    await valueOf('select[aria-label="文字垂直对齐"]', 'bottom');
    await until(async () => (await model('Flow note')).textBody.properties.anchor === 'bottom' && (await offsetTop()) > top + 15,
      'vertical anchor moves the first paragraph down within the box');
    passed('PPTX-E158');
    await selectText(note.id, 8);
    await action('右对齐');
    await until(async () => (await model('Flow note')).textBody.paragraphs.map(item => item.alignment).join(' ') === 'right left' &&
      await evaluate(`getComputedStyle(${ui(line(note.id))}).textAlign === 'right'`), 'the active paragraph aligns right and its neighbor stays left');
    passed('PPTX-E159');
    await submit('段落缩进', { '左缩进（pt）': '34', '首行缩进（pt）': '-14' });
    await until(async () => (await model('Flow note')).textBody.paragraphs[0].indent === -14 && await evaluate(`(() => {
      const left = getComputedStyle(${ui(line(note.id))});
      return parseFloat(left.marginInlineStart) > 10 && parseFloat(left.textIndent) < -4;
    })()`), 'a hanging indent displays visibly in the selected paragraph');
    passed('PPTX-E160');
    await submit('行距', { '单位': 'points', '行距数值': '26.75' });
    await until(async () => (await model('Flow note')).textBody.paragraphs[0].lineSpacing?.value === 26.75 && await evaluate(`(() => {
      const height = getComputedStyle(${ui(line(note.id))}).lineHeight;
      return height.endsWith('px') && parseFloat(height) > 15;
    })()`), 'exact point spacing is applied to the selected paragraph lines');
    passed('PPTX-E162');
    await selectText(note.id, 5, note.text.indexOf('\nKeep the evening'));
    await action('清除文字格式');
    await until(async () => {
      const [prefix, range, , lineBreak, stamp] = (await model('Flow note')).textBody.paragraphs[0].runs;
      const selected = line(note.id) + ' [data-slide-text-offset="5"]';
      return prefix?.bold && range?.text === 'quay labels' && range.bold === undefined && range.hyperlink?.target === 'https://example.com/routes/18'
        && lineBreak.break && stamp.fieldType === 'datetime1' && await evaluate(`Boolean(${ui(selected)}) &&
        getComputedStyle(${ui(selected)}).fontWeight === '400' && getComputedStyle(${ui(selected)}).fontFamily.includes('Arial')`);
    }, 'cleared text returns to inherited styles while the link and the date field stay native');
    passed('PPTX-E167');
    await selectText(steps.id, 0, 'Verify manifest\nCheck trailer seal'.length);
    await submit('编号', { '编号样式': 'romanUcPeriod', '起始编号（留空续编）': '5' });
    await until(async () => (await markers()).join(' ') === 'V. VI. 7.', 'edited numbering continues across two selected paragraphs with an untouched restart below');
    passed('PPTX-E165');
    await selectText(steps.id, 36);
    await submit('项目符号', { '符号字符': '◆' });
    await until(async () => (await markers()).join(' ') === 'V. VI. ◆' &&
      (await model('Decision steps')).textBody.paragraphs[2].bullet.character === '◆' && await evaluate(`
      [...${ui(node(steps.id))}.querySelectorAll('.slide-text-paragraph')].every(paragraph => {
        const marker = paragraph.querySelector('.slide-paragraph-marker');
        const text = paragraph.querySelector('[data-slide-text-offset]');
        return text.getBoundingClientRect().left - marker.getBoundingClientRect().right >= 4;
      })`), 'the selected paragraph paints the authored character bullet and each marker leaves room for the text');
    passed('PPTX-E166');
    await saveDocument();
    const saved = readFileSync(join(project, name));
    const xml = Buffer.from(unzipSync(saved)['ppt/slides/slide1.xml']).toString();
    assert.match(xml, /<a:buAutoNum\b[^>]*type="romanUcPeriod" startAt="5"/u);
    assert.match(xml, /<a:buChar\b[^>]*char="◆"/u);
    assert.match(xml, /<a:fld\b[^>]*type="datetime1"/u);
      await shot('checklist-pptx-paragraph-edit');
    await readable('read-only slide after native paragraph edits');
    await until(async () => (await markers()).join(' ') === 'V. VI. ◆', 'the continuous reader reflects the saved native list');
    await hit('switch to the single-page slide reader', '.document-reading-controls button[aria-label="单页查看"]');
    await until(async () => (await markers()).join(' ') === 'V. VI. ◆', 'the single-page reader reflects the saved native list');
    await shot('checklist-pptx-paragraph-properties-and-lists');
    if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-22-paragraph-properties-desktop-reopened.pptx'), saved);
    await reopenSavedOffice(name, paper);
    documentId = await activeDocument();
    await until(async () => {
      const shape = await model('Flow note');
      const paragraph = shape?.textBody.paragraphs[0];
      return shape?.textBody.properties.leftInset === 23 && shape.textBody.properties.anchor === 'bottom'
        && paragraph?.alignment === 'right' && paragraph.indent === -14 && paragraph.lineSpacing.value === 26.75
        && (await markers()).join(' ') === 'V. VI. ◆'
        && await evaluate(`getComputedStyle(${ui(line(note.id))}).textAlign === 'right'`);
    }, 'the saved and independently reopened slide preserves its native paragraph geometry and list');
    await shot('checklist-pptx-paragraph-properties-reopened');
    await toggleMax(false);
  }
  // PPTX-PARAGRAPHS-END
}
