import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { autoTextName, autoTextValue, interactiveFieldFixtures, routingAnswer, terminalDefault } from './docx-interactive-field-cases.mjs';

export { interactiveFieldFixtures };

export async function checkDocxInteractiveFields({ openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
  toggleMax, resize, project, savedChecklistSamples, waitForForm, ui }) {
  const [name] = interactiveFieldFixtures;
  const surface = '.office-page[data-document-page="1"]';
  const paragraphs = '.document-body ' + surface + ' p[data-paragraph]';
  const command = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const option = label => '[role="menuitem"][aria-label=' + JSON.stringify(label) + ']';
  const form = ui('.form-popover form');
  const autoSelector = '.document-body [data-word-auto-text-field]';
  const line = prefix => '[...document.querySelectorAll(' + JSON.stringify(paragraphs) + ')].find(p => p.textContent.startsWith(' + JSON.stringify(prefix) + '))';
  const waitForLine = (prefix, expected) => until(() => evaluate('(' + line(prefix) + ')?.innerText.trim() === '
    + JSON.stringify(expected)), 'Word paints ' + expected);

  async function answer(prompt, value) {
    const fieldCommand = command('回答域提示');
    await until(() => evaluate('Boolean(' + ui(fieldCommand) + ')'), 'the answer field command is available');
    const group = await evaluate(ui(fieldCommand) + '?.closest("[data-office-group]")?.dataset.officeGroup');
    if (group === 'hidden') {
      await hit('open the ribbon overflow', '.office-group-overflow:not([hidden])');
      await hit('open the Fields group', option('域'));
    } else if (group === 'compact') {
      await hit('open the compact Fields group', '.office-group-trigger[aria-label="域"]:not([inert])');
    }
    await hit('open the native field prompt form', (group === 'inline' ? '' : '.office-group-popup ') + fieldCommand);
    await until(() => evaluate('Boolean(' + form + ')'), 'the authoring prompt form is visible');
    await evaluate('(() => {const form = ' + form + ';const choices = form.querySelector(\'select[aria-label="域提示"]\');const option = '
      + '[...choices.options].find(item => item.text === ' + JSON.stringify(prompt) + ');if (!option) throw new Error("unknown native prompt");'
      + ' choices.value = option.value; form.querySelector(\'textarea[aria-label="回答"]\').value = ' + JSON.stringify(value)
      + ';form.requestSubmit();})()');
    await waitForForm();
  }
  async function verify() {
    await waitForLine('Reporting-period prompt', 'Reporting-period prompt');
    await waitForLine('Confirmed reporting period:', 'Confirmed reporting period: ' + routingAnswer);
    await waitForLine('Repeated reporting period:', 'Repeated reporting period: ' + routingAnswer);
    await waitForLine('Frozen reporting period:', 'Frozen reporting period: Signed earlier');
    await waitForLine('Terminal assignment:', 'Terminal assignment: ' + terminalDefault);
    await waitForLine('Instruction:', 'Instruction: ' + autoTextValue);
  }

  await resize(1840, 1000);
  await openOffice(name, surface);
  await waitForLine('Confirmed reporting period:', 'Confirmed reporting period: Awaiting period');
  await waitForLine('Terminal assignment:', 'Terminal assignment: Station 2');
  await hit('switch into the native Word editor', 'button.document-mode[aria-label="编辑"]');
  await hit('use the Word References field commands', '[role=tab][aria-label="引用"]');
  await answer('Which reporting week?', routingAnswer);
  await waitForLine('Confirmed reporting period:', 'Confirmed reporting period: ' + routingAnswer);
  await waitForLine('Reporting-period prompt', 'Reporting-period prompt');
  await answer('Which terminal is inspected?', '');
  await waitForLine('Terminal assignment:', 'Terminal assignment: ' + terminalDefault);

  const autos = ui(autoSelector);
  assert.equal(await evaluate(autos + '?.title'), 'Choose a routing note');
  await evaluate(autos + '.dispatchEvent(new MouseEvent("contextmenu",{bubbles:true,cancelable:true,button:2}))');
  await until(() => evaluate('Boolean(' + ui(option(autoTextName)) + ')'), 'the style-matched AutoText context menu');
  assert.equal(await evaluate('Boolean(' + ui(option('Office-only note')) + ')'), false);
  await hit('apply the selected native glossary entry', option(autoTextName));
  await verify();
  await saveDocument();
  await reopenSavedOffice(name, surface);
  await verify();
  await shot('docx-59-interactive-field-results');
  const file = join(project, name);
  const parts = unzipSync(readFileSync(file));
  const word = Buffer.from(parts['word/document.xml']).toString();
  assert.match(word, /w:name="RoutingPeriod"/u);
  assert.match(word, /w:instr="ASK [^"]+"[\s\S]{0,130}<w:vanish w:val="1"\/>/u);
  assert.match(word, /w:instr="FILLIN [^"]+"[\s\S]{0,90}>Station 4<\/w:t>/u);
  assert.match(word, /w:instr="AUTOTEXTLIST [^"]+"[\s\S]{0,100}>Check the central landing\.<\/w:t>/u);
  assert.ok(parts['word/glossary/document.xml']);
  if (savedChecklistSamples) copyFileSync(file, join(savedChecklistSamples, 'docx-59-interactive-field-edited.docx'));
  passed('DOCX-V023', 'DOCX-V026', 'DOCX-V039');
  await toggleMax(false);
  await resize(1280, 900);
}
