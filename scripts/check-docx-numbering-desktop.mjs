import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const numberingFixtures = ['docx-19-operating-procedures-numbering.docx'];

export async function checkDocxNumbering(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, click, ui,
    shot, passed, toggleMax, project, savedChecklistSamples, waitForForm } = context;
  const [name] = numberingFixtures;
  await openOffice(name, '.office-page[data-document-page="2"]');
  const p = prefix => `(Array.from(document.querySelectorAll('.office-page p[data-paragraph]')).find(node => node.textContent.startsWith(${JSON.stringify(prefix)})))`;
  const label = prefix => `${p(prefix)}?.querySelector('.word-list-marker')?.dataset.listMarker`;
  await until(() => evaluate(`(() => {
    const paragraph = ${p('The overnight')};
    const bullet = paragraph?.querySelector('.word-list-marker img');
    return bullet?.complete && bullet.naturalWidth === 24 && bullet.style.width === '9pt'
      && getComputedStyle(bullet).width === '12px';
  })()`), 'authored PNG picture bullet is visible in read-only mode at its native size');
  assert.ok(await evaluate(`${label('一号泵')} === '三、' && ${label('二号泵')} === '四、' && ${label('Third inspection')} === 'iii.'`));
  passed('DOCX-P135', 'DOCX-P136');

  await click('button.document-mode[aria-label="编辑"]');
  await hit('open Word list tools', '[role=tab][aria-label="开始"]');
  const selectParagraph = async (firstPrefix, endPrefix = firstPrefix) => {
    await until(() => evaluate(`(() => {
      const first = ${p(firstPrefix)};
      const last = ${p(endPrefix)};
      if (!first || !last) return false;
      const selection = window.getSelection();
      selection.removeAllRanges();
      if (first !== last) {
        const range = document.createRange();
        range.setStart(first.querySelector('.word-run').firstChild, 5);
        range.setEnd(last.querySelector('.word-run').firstChild, 8);
        selection.addRange(range);
        if (!selection.toString().includes(${JSON.stringify(endPrefix.slice(0, 8))})) return false;
      }
      last.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
      return last.classList.contains('office-active-object');
    })()`), 'select DOCX paragraph range ' + firstPrefix + ' through ' + endPrefix);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  };
  const listButton = async caption => hit(caption, 'button[aria-label="' + caption + '"]:not(:disabled)');
  const numberIs = (prefix, expected) => until(() => evaluate(`${label(prefix)} === ${JSON.stringify(expected)}`), prefix + ' appears with marker ' + expected);
  await selectParagraph('Draft note Alpha', 'Draft note Charlie');
  await listButton('项目符号');
  await numberIs('Draft note Alpha', '•');
  await numberIs('Draft note Bravo', '•');
  await numberIs('Draft note Charlie', '•');
  assert.ok(await evaluate(`!${label('The signed checklist')} && ${p('Draft note Alpha')}.style.marginLeft === '7pt'`));
  passed('DOCX-E106');

  await selectParagraph('Draft note Bravo', 'Draft note Charlie');
  await listButton('编号');
  await numberIs('Draft note Bravo', '1.');
  await numberIs('Draft note Charlie', '2.');
  assert.ok(await evaluate(`${label('Draft note Alpha')} === '•'`));
  passed('DOCX-E107');

  await selectParagraph('Confirm the suction');
  await listButton('提升列表级别');
  await numberIs('Confirm the suction', '2.');
  assert.ok(await evaluate(`${p('Confirm the suction')}.style.marginLeft === '24pt'`));
  passed('DOCX-E108');
  await selectParagraph('Confirm the suction');
  await listButton('降低列表级别');
  await numberIs('Confirm the suction', '1.A)');
  await selectParagraph('Confirm the suction');
  await listButton('降低列表级别');
  await numberIs('Confirm the suction', 'i.');
  assert.ok(await evaluate(`${p('Confirm the suction')}.style.marginLeft === '72pt'`));
  passed('DOCX-E109');

  await selectParagraph('Begin the external');
  await listButton('继续编号');
  await numberIs('Begin the external', '4.');
  await numberIs('Record the standby', '5.');
  passed('DOCX-E110');

  await selectParagraph('Record the standby');
  await listButton('重新编号');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    form.querySelector('[aria-label="起始编号"]').value = '12';
    form.requestSubmit();
  })()`);
  await waitForForm();
  await numberIs('Record the standby', '12.');
  assert.ok(await evaluate(`${label('Begin the external')} === '4.'`));
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project, name)));
  const savedNumbering = Buffer.from(saved['word/numbering.xml']).toString();
  assert.match(savedNumbering, /<w:abstractNumId w:val="91"\s*\/>\s*<w:lvlOverride w:ilvl="0">\s*<w:startOverride w:val="12"/u);
  assert.match(savedNumbering, /<w:numFmt w:val="chineseCounting"/u);
  assert.ok(saved['word/media/commissioning-alert.png'].length > 80);
  passed('DOCX-E111');
  await reopenSavedOffice(name, '.office-page[data-document-page="2"]');
  for (const [prefix, expected] of [
    ['Draft note Alpha', '•'], ['Draft note Bravo', '1.'], ['Draft note Charlie', '2.'],
    ['Confirm the suction', 'i.'], ['Begin the external', '4.'], ['Record the standby', '12.'],
    ['一号泵', '三、'], ['二号泵', '四、'],
  ]) await numberIs(prefix, expected);
  assert.ok(await evaluate(`${p('The overnight')}.querySelector('.word-list-marker img')?.naturalWidth === 24`));
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-19-numbering-reopened.docx'));
  await evaluate(`${p('Confirm the suction')}?.scrollIntoView({ block: 'start' })`);
  await shot('docx-19-native-numbering-reopened');
  await toggleMax(false);
}
