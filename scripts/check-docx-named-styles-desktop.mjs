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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'docx-18-named-style-inheritance.docx';
const strictName = 'docx-37-canal-service-notice-strict.docx';
export const namedStyleFixtures = [name];
export const strictNewStyleFixtures = [strictName];

async function submitStyleForm({ evaluate, until, ui, waitForForm }, values) {
  await until(() => evaluate('Boolean(' + ui('.form-popover form') + ')'), 'the named style form is open');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    for (const [name, value] of Object.entries(${JSON.stringify(values)})) {
      const field=form.querySelector('[aria-label="' + name + '"]');
      field.value=value;
      field.dispatchEvent(new Event('change',{bubbles:true}));
    }
    form.requestSubmit();
  })()`);
  await waitForForm();
}

export async function checkDocxNamedStyles(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, click, ui,
    shot, passed, valueOf, toggleMax, resize, project, savedChecklistSamples, host, activeDocument } = context;
  await resize(1560, 960);
  const page = '.office-page[data-document-page="1"]';
  await openOffice(name, page);
  await click('button.document-mode[aria-label="编辑"]');
  await hit('open Word formatting controls', '[role=tab][aria-label="开始"]');
  const p = prefix => `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)})))`;
  const selectParagraph = async prefix => {
    await until(() => evaluate(`(() => {
      window.getSelection().removeAllRanges();
      const paragraph = ${p(prefix)};
      if (!paragraph) return false;
      paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
      return paragraph.classList.contains('office-active-object');
    })()`), 'select paragraph ' + prefix);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  };
  const first = p('Transfer entry');
  const sibling = p('Sibling transfer entry');
  const unstyled = p('Unstyled dispatch');
  const measured = p('The recorded values');
  await until(() => evaluate(`(() => {
    const paragraph = ${first};
    const run = Array.from(paragraph?.querySelectorAll('.word-run') ?? []).find(node => node.textContent === 'reference reading');
    if (!run) return false;
    const range = document.createRange();
    range.setStart(run.firstChild, 0);
    range.setEnd(run.firstChild, 9);
    const selection = window.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
    paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
    return selection.toString() === 'reference' && paragraph.classList.contains('office-active-object');
  })()`), 'select only the first part of a named character span with local overrides');
  await until(() => evaluate(ui('input[aria-label="字号"]') + '?.value === "21"'), 'Word ribbon refreshes to the selected local font size');
  await hit('open character effects', 'button[aria-label="文字效果"]:not(:disabled)');
  await hit('clear direct character overrides', '[role=menuitem][aria-label="清除文字格式"]');
  const clearPaint = expectedSize => evaluate(`(() => {
    const runs = Array.from(${first}?.querySelectorAll('.word-run') ?? []);
    const selected = runs.find(run => run.textContent === 'reference');
    const remainder = runs.find(run => run.textContent === ' reading');
    if (!selected || !remainder) return false;
    const a = getComputedStyle(selected);
    const b = getComputedStyle(remainder);
    return a.color === 'rgb(99, 60, 150)' && a.fontStyle === 'italic' && Math.abs(parseFloat(a.fontSize) - ${expectedSize} * 4/3) < .03
      && a.backgroundColor === 'rgba(0, 0, 0, 0)' && b.color === 'rgb(173, 49, 49)' && b.fontSize === '28px'
      && b.backgroundColor === 'rgb(255, 255, 0)';
  })()`);
  await until(() => clearPaint(14), 'clearing direct overrides keeps the underlying named style and adjacent highlight');

  const styleSelect = 'select[aria-label="段落样式"]';
  await selectParagraph('Unstyled dispatch');
  await valueOf(styleSelect, 'TransferNote');
  await until(() => evaluate(`(() => {
    const paragraph = ${unstyled};
    const run = paragraph?.querySelector('.word-run');
    return run && paragraph.style.marginLeft === '8pt' && paragraph.style.marginRight === '35pt'
      && getComputedStyle(run).color === 'rgb(35, 78, 110)';
  })()`), 'selecting a paragraph style updates the paper and keeps local right indentation');

  await selectParagraph('The recorded values');
  await valueOf(styleSelect, 'MeasurementBase');
  const preview = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.word;
  // The style mutation triggers repagination and replaces the ribbon. Wait for both
  // the AST and the new picker before opening a popup anchored to the Design tab.
  await until(async () => (await preview()).blocks.some(block =>
    block.text?.startsWith('The recorded values') && block.styleId === 'MeasurementBase')
    && await evaluate(ui(styleSelect) + '?.value === "MeasurementBase"'), 'the measured paragraph adopts MeasurementBase');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');

  await hit('open Word named style settings', '[role=tab][aria-label="设计"]');
  await hit('show malformed inherited styles', 'button[aria-label="样式继承问题"]');
  await until(() => evaluate('Boolean(' + ui('[role=menuitem][aria-label="FaultLoopA → FaultLoopB → FaultLoopA"]') + ')'),
    'the named style ribbon identifies the actual import cycle');
  await click('.document-pane .office-page');

  const fillForm = values => submitStyleForm(context, values);
  const modify = async (style, values) => {
    await hit('open named style modification', 'button[aria-label="修改样式"]');
    await hit('edit ' + style, '[role=menuitem][aria-label="' + style + ' · 段落"]');
    await fillForm(values);
  };
  await hit('create a native paragraph style', 'button[aria-label="新建样式"]');
  await fillForm({ '样式名称': 'Night Dispatch' });
  await until(() => evaluate('Boolean(' + ui(styleSelect + ' option[value="NightDispatch"]') + ')'), 'new style is offered immediately');

  await modify('MeasurementBase', { '样式字号（pt）': '20', '样式字体颜色（#RRGGBB）': '#0088C1', '样式段后距（pt）': '24' });
  await until(() => evaluate(`[ ${first}, ${sibling} ].every((p, index) => {
    const span = p?.querySelector('.word-run');
    const run = span && getComputedStyle(span);
    return run && Math.abs(parseFloat(run.fontSize) - 80/3) < .03 && run.color === 'rgb(0, 136, 193)'
      && p.style.marginBottom === (index ? '24pt' : '5pt');
  })`), 'editing the native parent style instantly restyles derived paragraphs with their local overrides');
  const measurementPaint = () => evaluate(`(() => {
    const paragraph = ${measured};
    const run = paragraph?.querySelector('.word-run');
    if (!run) return false;
    const css = getComputedStyle(run);
    return paragraph.style.marginBottom === '24pt' && css.color === 'rgb(0, 136, 193)' && Math.abs(parseFloat(css.fontSize) - 80/3) < .03;
  })()`);
  await until(measurementPaint, 'the MeasurementBase paragraph paints the edited source style');

  await modify('TransferNote', { '父样式': 'ReleaseBase' });
  const adoptionPaint = () => evaluate(`[ ${first}, ${sibling}, ${unstyled} ].every(p => {
    const span = p?.querySelector('.word-run');
    const run = span && getComputedStyle(span);
    return run && run.fontFamily.includes('Georgia') && Math.abs(parseFloat(run.fontSize) - 68/3) < .03
      && run.fontStyle === 'italic' && p.style.marginLeft === '28pt';
  }) && ${unstyled}?.style.marginRight === '35pt'`);
  await until(adoptionPaint, 'changing the named parent applies the new font and layout and preserves local indentation');
  await until(() => clearPaint(17), 'the cleared run follows the new paragraph font size and the adjacent highlight stays');

  await hit('delete an unused native style', 'button[aria-label="删除未使用样式"]');
  await fillForm({ '要删除的样式': 'SpareJacket' });
  await until(() => evaluate('!' + ui(styleSelect + ' option[value="SpareJacket"]')), 'deleted style leaves the paragraph picker');
  await selectParagraph('The signed record');
  await valueOf(styleSelect, 'NightDispatch');
  await until(async () => (await preview()).blocks.some(block => block.text?.startsWith('The signed record') && block.styleId === 'NightDispatch'),
    'the independently named style is applied to the selected paragraph');
  await shot('docx-18-named-styles-before-save');
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project, name)));
  for (const part of ['word/styles.xml', 'word/stylesWithEffects.xml']) {
    const styles = Buffer.from(saved[part]).toString();
    assert.doesNotMatch(styles, /w:styleId="SpareJacket"/u);
    assert.match(styles, /w:styleId="NightDispatch"/u);
    assert.match(styles, /w:styleId="TransferNote"[^>]*>(?:(?!<\/w:style>)[\s\S])*?<w:basedOn w:val="ReleaseBase"/u);
  }
  await reopenSavedOffice(name, page);
  await until(() => clearPaint(17), 'the split run and its inherited style reopen with the same highlights');
  await until(adoptionPaint, 'the reopened page uses the changed ancestor and keeps local indentation');
  await until(measurementPaint, 'the saved source style paints the original colors and layout selected in the editor');
  const reopened = await preview();
  assert.ok(reopened.styleSheet.inheritanceCycles.some(cycle => cycle.includes('FaultLoopA') && cycle.includes('FaultLoopB')));
  assert.equal(reopened.styleSheet.styles.find(style => style.id === 'TransferNote').basedOn, 'ReleaseBase');
  assert.equal(reopened.styleSheet.styles.some(style => style.id === 'SpareJacket'), false);
  assert.ok(reopened.blocks.some(block => block.text?.startsWith('Unstyled dispatch') && block.styleId === 'TransferNote'));
  assert.ok(reopened.blocks.some(block => block.text?.startsWith('The signed record') && block.styleId === 'NightDispatch'));
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-18-named-styles-saved.docx'));
  await shot('docx-18-named-styles-reopened');
  passed('DOCX-P130', 'DOCX-E100', 'DOCX-E101', 'DOCX-E102', 'DOCX-E103', 'DOCX-E104', 'DOCX-E105');
  await toggleMax(false);
  await resize(1280, 900);
}

export async function checkDocxStrictNewStyleParts(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, valueOf,
    shot, passed, toggleMax, project, savedChecklistSamples, host, activeDocument } = context;
  const page = '.office-page[data-document-page="1"]';
  await resize(1560, 960);
  await openOffice(strictName, page);
  await hit('open Strict DOCX editing', 'button.document-mode[aria-label="编辑"]');
  const preview = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.word;
  const source = await preview();
  assert.equal(source.documentFamily, 'strict');
  const title = source.blocks[0].id;
  const titleRun = ui(`${page} p[data-paragraph="${title}"] > span`);
  const nativePaint = () => evaluate(`(() => {
    const run = ${titleRun};
    if (!run) return false;
    const css = getComputedStyle(run);
    return css.fontFamily.includes('Georgia') && css.color === 'rgb(154, 33, 12)';
  })()`);
  await hit('open Strict Word Design tools', '[role=tab][aria-label="设计"]');
  await hit('open the Strict theme palette', '.document-ribbon button[data-office-command-id="Theme colors"]:not(:disabled)');
  await submitStyleForm(context, { '颜色方案名称': 'Canal Signals', '强调色 1': '#9a210c' });
  await hit('create a named style in the Strict file', 'button[aria-label="新建样式"]');
  await submitStyleForm(context, { '样式名称': 'Strict Signal' });
  await hit('open the Strict style modification list', 'button[aria-label="修改样式"]');
  await hit('open the Strict Signal name', '[role=menuitem][aria-label="Strict Signal · 段落"]');
  await submitStyleForm(context, { '样式字体': 'Georgia', '样式字体颜色（#RRGGBB）': '#9A210C' });
  await until(() => evaluate(`(() => {
    const paragraph = ${ui(`${page} p[data-paragraph="${title}"]`)};
    if (!paragraph) return false;
    window.getSelection().removeAllRanges();
    paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
    return paragraph.classList.contains('office-active-object');
  })()`), 'select the Strict title in the Word viewport');
  await valueOf('select[aria-label="段落样式"]', 'StrictSignal');
  await until(async () => (await preview()).blocks.find(block => block.id === title)?.styleId === 'StrictSignal',
    'the Strict title adopts the new style in the committed AST');
  const current = (await preview()).blocks.find(block => block.id === title).runs[0];
  assert.deepEqual([current.fontFamily, current.color], ['Georgia', '#9A210C']);
  await until(nativePaint, 'a style defined in the new Strict package part paints the current document');
  await saveDocument();
  const file = join(project, strictName);
  const saved = unzipSync(readFileSync(file));
  const registrations = Buffer.from(saved['[Content_Types].xml']).toString();
  const relations = Buffer.from(saved['_rels/brief.xml.rels']).toString();
  assert.match(registrations, /PartName="\/styles\.xml"\s+ContentType="application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.styles\+xml"/u);
  assert.match(registrations, /PartName="\/theme\/theme1\.xml"\s+ContentType="application\/vnd\.openxmlformats-officedocument\.theme\+xml"/u);
  assert.match(relations, /Type="http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships\/styles"\s+Target="styles\.xml"/u);
  assert.match(relations, /Type="http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships\/theme"\s+Target="theme\/theme1\.xml"/u);
  await reopenSavedOffice(strictName, page);
  await until(nativePaint, 'theme and style package relationships still provide the same Strict title after reopening');
  const reopened = await preview();
  assert.equal(reopened.themePalette.palette.accent1, '9A210C');
  assert.equal(reopened.themePalette.colorName, 'Canal Signals');
  assert.equal(reopened.blocks.find(block => block.id === title).styleId, 'StrictSignal');
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-37-strict-style-theme-saved.docx'));
  await shot('docx-37-strict-style-theme-reopened');
  passed('DOCX-E289', 'DOCX-E290');
  await toggleMax(false);
  await resize(1280, 900);
}

export async function checkDocxStyleAlignment(context) {
  const { localDocxDriver }=await import('./check-docx-visual-desktop.mjs');
  const { resize, mouseClick, valueOf, evaluate, until, shot, saveDocument, reopenSavedOffice, passed }=context;
  const { scenario, word, clickGlyph, line, observe, roundtrip, record, press, status }=localDocxDriver(context);
  await resize(1920,980);
  await scenario(name);
  const ribbon='.document-ribbon:not([hidden])';
  const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
  const action=label=>ribbon+' button[aria-label="'+label+'"]';
  const pane='.word-style-pane:not([hidden])';
  const field=key=>'.form-popover form [aria-label="'+key+'"]';
  const confirm='.form-popover form button[type=submit]';
  const close=()=>press('Escape','Escape',27);
  const target=line('E0000004');
  const block=w=>w.blocks.find(b=>b.id==='word:para:E0000004');
  const base=await word(), before=(await status()).cursor;
  await clickGlyph(target,2);
  await mouseClick(tab('home'));
  await mouseClick(action('样式窗格'));
  await observe(pane);
  await mouseClick(pane+' [aria-label="新建样式"]');
  await observe(field('父样式'));
  await valueOf(field('样式名称'),'TransferNote');
  await observe(confirm+':disabled');
  assert.match(await evaluate('document.querySelector(".form-popover output").textContent'),/同名/);
  await shot('docx-t104-duplicate');
  assert.equal((await status()).cursor,before);
  await submitStyleForm(context,{'样式名称':'Desk Memo','父样式':'MeasurementBase','后续段落样式':'Normal','创建后':'apply'});
  const style=w=>w.styleSheet.styles.find(s=>s.id==='DeskMemo');
  const changed=w=>style(w)?.basedOn==='MeasurementBase' && style(w).next==='Normal' && block(w).styleId==='DeskMemo';
  await until(async()=>changed(await word()),'create and apply a paragraph style in one transaction');
  await observe(pane+' [data-word-pane-style=DeskMemo][aria-pressed=true]');
  await shot('docx-t104-applied');
  await roundtrip(w=>!style(w)&&block(w).styleId===block(base).styleId,changed);
  await valueOf(pane+' select[aria-label="显示"]','used');
  await mouseClick(pane+' input[aria-label="显示预览"]');
  assert.equal(await evaluate('!!document.querySelector(".word-style-pane [data-word-pane-style=SpareJacket]")'),false);
  await mouseClick(pane+' [aria-label="关闭样式窗格"]');
  await mouseClick(tab('design'));
  await mouseClick(action('删除未使用样式'));
  await observe(field('要删除的样式'));
  const reasons={};
  for (const [id,message] of [['Normal',/内置/],['MeasurementBase',/继承/],['DeskMemo',/正文/],['FooterGuard',/页脚/]]) {
    await valueOf(field('要删除的样式'),id);
    await observe(confirm+':disabled');
    reasons[id]=await evaluate('document.querySelector(".form-popover output").textContent');
    assert.match(reasons[id],message);
  }
  await shot('docx-t107-protected');
  await valueOf(field('要删除的样式'),'SpareJacket');
  await observe(confirm+':enabled');
  await close();
  assert.equal((await status()).cursor,before+1);
  await saveDocument();
  await reopenSavedOffice(name,target);
  assert.ok(changed(await word()));
  await mouseClick('button.document-mode[aria-label="编辑"]');
  await observe(tab('home'));
  await mouseClick(tab('home'));
  await mouseClick(action('样式窗格'));
  await observe(pane);
  assert.equal(await evaluate('document.querySelector(".word-style-pane select").value'),'used');
  assert.equal(await evaluate('document.querySelector(".word-style-pane input[type=checkbox]").checked'),false);
  await observe(pane+' [data-word-pane-style=DeskMemo]');
  await shot('docx-t105-reopen');
  await mouseClick(pane+' [aria-label="关闭样式窗格"]');
  const {clickWordRibbon}=await import('./docx-ribbon-controls.mjs');
  const homeControl=label=>clickWordRibbon(context,'button[aria-label="'+label+'"]');
  const untouched=(await status()).cursor;
  await clickGlyph(target,2);
  await mouseClick(tab('design'));
  await homeControl('样式图库');
  const gallery='.word-style-gallery[role=dialog]';
  await observe(gallery+' [aria-label="段落样式分类"]');
  await valueOf(gallery+' [aria-label="段落样式分类"]','custom');
  await observe(gallery+' [data-word-paragraph-style="DeskMemo"]');
  assert.equal(await evaluate('document.querySelector(".word-style-gallery [data-word-paragraph-style=Normal]")!==null'),false);
  await shot('docx-t101-custom');
  await close();
  await mouseClick(tab('home'));
  await clickGlyph(target,2);
  await homeControl('选择');
  await mouseClick('[role=menuitem][aria-label="选择格式相似的文本"]');
  const collected=await until(()=>evaluate('CSS.highlights.get("word-copy-selection")?.size'),'matching run highlights');
  assert.ok(collected>=2);
  await observe('.word-collected-status:not([hidden])');
  assert.equal((await status()).cursor,untouched);
  await shot('docx-t115-similar');
  passed('DOCX-T101-custom-styles','DOCX-T115-similar-text');
  record('docx-style-alignment',name,{style:style(await word()).id,reasons,collected});
  passed('DOCX-T104-new-style-relations','DOCX-T105-filter-preview-memory','DOCX-T107-usage-diagnostics');
}
