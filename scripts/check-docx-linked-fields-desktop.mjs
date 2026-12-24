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
import { clearance, currentConditions, externalContents, linkedFieldFixtures } from './docx-linked-field-cases.mjs';

export { linkedFieldFixtures };

export async function checkDocxLinkedFields(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, toggleMax,
    resize, project, savedChecklistSamples, ui } = context;
  const [master, appendix, picture, notes] = linkedFieldFixtures;
  const q = JSON.stringify;
  const body = '.document-body .office-page';
  const pane = '.office-page';
  const picker = '.path-picker[open]';
  const here = picker + ' .path-picker-toolbar input';
  const tool = label => '.document-ribbon:not([hidden]) button[aria-label=' + q(label) + ']:not(:disabled)';
  const ready = (selector, label) => until(() => evaluate('Boolean(' + ui(selector) + ')'), label);
  const pick = async name => {
    await ready(here, 'Workstation file picker opens for ' + name);
    const idle = picker + ' .path-picker-list[aria-busy="false"]';
    await ready(idle, 'Initial picker directory has loaded');
    if (await evaluate(ui(here) + '.value') !== project) {
      await evaluate('(() => { const address = ' + ui(here) + '; address.value = ' + q(project)
        + '; address.form.requestSubmit(); })()');
    }
    const row = idle + ' .path-picker-row[data-path=' + q(join(project, name)) + ']';
    await hit('Select exact file named by the DOCX field', row);
    await ready(row + '[aria-selected="true"]', 'The requested native linked file is selected');
    await hit('Confirm selected linked file', picker + ' .path-picker-accept:not(:disabled)');
    await until(() => evaluate('!' + ui(picker)), 'The selected local source is accepted');
  };
  const refresh = async (code, name) => {
    await context.mouseClick(tool('查找命令'));
    await ready('.office-command-search input','command search ready');
    await context.call('Input.insertText',{text:'从文件刷新链接域'});
    await context.mouseClick('.office-command-result[aria-label="从文件刷新链接域"]');
    const label = '[role=menuitem][aria-label^=' + q(code + ' ') + '][aria-label*=' + q(name) + ']';
    await hit('Choose original native field ' + code, label);
    await pick(name);
  };
  const painted = (wanted, detail) => until(() => evaluate(`(() => {
    const n = value => value.replace(/\\s+/gu, ' ').trim();
    const text = [...document.querySelectorAll(${q(body + ' p[data-paragraph]')})]
      .filter(p => p.getBoundingClientRect().height > 0).map(p => n(p.innerText));
    return ${q(wanted)}.every(value => text.includes(n(value)));
  })()`), detail);
  const imagePainted = () => until(() => evaluate(`(() => {
    const image = ${ui(body + ' img[alt=' + q(picture) + ']')};
    if (!image) return false;
    const box = image.getBoundingClientRect();
    return image.naturalWidth === 510 && image.naturalHeight === 270 && box.width > 300 && Math.abs(box.width / box.height - 510 / 270) < .03;
  })()`), 'Visible native linked picture cache paints the selected source at its aspect ratio');
  const richPainted = () => until(() => evaluate(`(() => {
    const p = [...document.querySelectorAll(${q(body + ' p[data-paragraph]')})].find(p => p.innerText.startsWith('Cleared excerpt:'));
    if (!p) return false;
    const runs = [...p.querySelectorAll('span')];
    const bold = runs.find(run => run.textContent === 'South gangway');
    const italic = runs.find(run => run.textContent === ' opens at 07:15.');
    return bold && italic && Number(getComputedStyle(bold).fontWeight) >= 600 && getComputedStyle(italic).fontStyle === 'italic';
  })()`), 'The refreshed bookmarked passage retains visible bold and italic runs');

  await resize(1840, 1050);
  await openOffice(appendix, pane);
  await painted(['Harbour access checklist', 'Valve inspection checkpoints'], 'The source DOCX headings paint across both authored pages');
  const sourceLabels = await evaluate(`[...document.querySelectorAll(${q(body + '[data-page-label]')})].map(p => p.dataset.pageLabel)`);
  assert.deepEqual(sourceLabels, ['41', '42']);
  await shot('docx-72-reference-source');
  await toggleMax(false);

  await openOffice(master, pane);
  await painted(['Cleared excerpt: Previous approved excerpt', 'Linked copy: Previous copied excerpt', 'Current conditions: Previous conditions'],
    'Opening the DOCX presents existing caches before any user selected linked source');
  await hit('Enter native Word edit mode', 'button.document-mode[aria-label="编辑"]');
  await hit('Open References ribbon', '[role=tab][aria-label="引用"]');
  await refresh('INCLUDETEXT', appendix);
  await refresh('INCLUDETEXT', notes);
  await refresh('LINK', appendix);
  await refresh('INCLUDEPICTURE', picture);
  await painted(['Cleared excerpt: ' + clearance, 'Linked copy: ' + clearance, 'Current conditions: ' + currentConditions],
    'Refreshed native text caches paint only the approved file text');
  await richPainted();
  await imagePainted();
  await shot('docx-72-linked-field-cache');

  await hit('Refresh the RD-generated contents', tool('从文件更新引用目录'));
  await pick(appendix);
  await painted(externalContents, 'Actual measured source page labels 41 and 42 appear in the generated Word table of contents');
  await saveDocument();
  const archive = readFileSync(join(project, master));
  const entries = unzipSync(archive);
  const document = Buffer.from(entries['word/document.xml']).toString();
  const route = Object.entries(entries).find(([name]) => name.startsWith('word/media/') && name.endsWith('.png'));
  assert.deepEqual(Buffer.from(route[1]), readFileSync(join(project, picture)));
  assert.match(document, /<w:fldSimple w:instr="INCLUDEPICTURE[^>]+><w:r><w:drawing/u);
  assert.match(document, /<w:instrText>INCLUDETEXT "docx-72-inspection-appendix.docx" ClearanceExtract/u);
  assert.match(document, /<w:instrText>LINK Word.Document.12/u);
  assert.match(document, /w:instr="RD [^>]+><w:r><w:rPr><w:vanish/u);
  assert.match(document, /<w:t xml:space="preserve">Harbour access checklist<\/w:t>.*<w:t xml:space="preserve">41<\/w:t>/u);
  assert.match(document, /<w:t xml:space="preserve">Valve inspection checkpoints<\/w:t>.*<w:t xml:space="preserve">42<\/w:t>/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-72-saved-linked-fields.docx'), archive);
  }
  await reopenSavedOffice(master, pane);
  await painted([...externalContents, 'Cleared excerpt: ' + clearance, 'Linked copy: ' + clearance, 'Current conditions: ' + currentConditions],
    'Refreshed Word caches and referenced TOC remain visible after reopening the newly saved native file');
  await richPainted();
  await imagePainted();
  await shot('docx-72-reopened-linked-fields');
  await toggleMax(false);
  passed('DOCX-V047', 'DOCX-V048', 'DOCX-V052', 'DOCX-V070');
}
