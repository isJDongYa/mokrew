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

export async function checkPromptAnswer(context) {
  const {setup}=await import('./check-docx-region-transfer-desktop.mjs');
  const d=await setup(context,interactiveFieldFixtures[0],'prompt-answer');
  const {shot,passed,evaluate,until,mouseClick}=context;
  const form='.form-popover form';
  const verify=async value=>{
    const expected=['Confirmed reporting period: '+value,'Repeated reporting period: '+value,
      'Frozen reporting period: Signed earlier','Terminal assignment: Station 2'];
    const lines=()=>evaluate('Array.from(document.querySelectorAll(".document-body .office-page p[data-paragraph]"),n=>n.innerText.trim()).filter(s=>/^(Confirmed reporting|Repeated reporting|Frozen reporting|Terminal assignment)/.test(s))');
    await until(async()=>JSON.stringify(await lines())===JSON.stringify(expected),'prompt updates both unlocked references only');
    assert.equal(await evaluate('document.querySelectorAll("[data-word-missing-reference]").length'),0);
    await d.step('values',{lines:await lines()});
  };
  const open=async value=>{
    await mouseClick('[role=tab][aria-label="引用"]');
    await d.command('回答域提示');
    await d.observe(form+' textarea[aria-label="回答"]');
    const match=await evaluate('Array.from(document.querySelector('+
      JSON.stringify(form+' select[aria-label="域提示"]')+').options).find(o=>o.text==="Which reporting week?")?.value');
    assert.ok(match);
    await evaluate('('+function(value){
      const select=document.querySelector('.form-popover form select[aria-label="域提示"]');
      select.value=value;
      select.dispatchEvent(new Event('change',{bubbles:true}));
    }+')('+JSON.stringify(match)+')');
    await mouseClick(form+' textarea[aria-label="回答"]');
    await d.typing(value);
    assert.equal(await evaluate('document.querySelector('+JSON.stringify(form+' textarea')+').value'),value);
  };
  const old='Awaiting period';
  await verify(old);
  const rev=(await d.status()).revision;
  await open('Unsent period');
  await shot('prompt-answer-draft');
  await d.press('Escape','Escape',27);
  await until(()=>evaluate('!document.querySelector(".form-popover form")'),'cancel reporting week prompt');
  assert.equal((await d.status()).revision,rev);
  await d.count(0);
  await verify(old);
  await open(routingAnswer);
  await mouseClick(form+' button[type=submit]');
  await d.count(1);
  await verify(routingAnswer);
  await shot('prompt-answer-period');
  await d.back('撤销',0);
  await verify(old);
  await d.back('重做',1);
  await verify(routingAnswer);
  const parts=await d.save(/^word\/document\.xml$/u);
  const xml=Buffer.from(parts['word/document.xml']).toString();
  assert.match(xml,/w:name="RoutingPeriod"/u);
  assert.match(xml,/w:instr="ASK [^"]+"[\s\S]{0,130}<w:vanish w:val="1"\/>/u);
  assert.ok(xml.includes('Signed earlier')&&!xml.includes('Unsent period')&&!xml.includes(old));
  await verify(routingAnswer);
  passed('UI-E071');
}

export const brokenRefFixtures=['mokrew-docx-visual-missing-bookmark-20261211-01.docx'];
export async function checkBrokenRef(context) {
  const {setup}=await import('./check-docx-region-transfer-desktop.mjs');
  const {evaluate,mouseClick,call,mousePoint,until,shot,passed}=context;
  const d=await setup(context,brokenRefFixtures[0],'broken-ref');
  const field='[data-word-field-id][data-word-missing-reference="MissingCalibration"]';
  const warning='[data-word-format-mark="missing-reference"]';
  const button=n=>' button[aria-label="'+n+'"]';
  const original=await d.status();
  const unchanged=async label=>{
    await until(()=>evaluate('getSelection().toString()==="Old result" && !!getSelection().focusNode?.parentElement?.closest(\'[data-paragraph="word:para:7B0C0002"]\')'),'stale result remains in the original field');
    await d.observe(field+'[data-word-field-focused]');
    await d.observe(warning);
    const {cursor,revision,dirty}=await d.status();
    assert.equal(cursor,original.cursor);
    assert.equal(revision,original.revision);
    assert.equal(dirty,false);
    const w=await d.word();
    assert.deepEqual(w.fields,d.original.fields);
    assert.deepEqual(w.blocks.map(p=>p.text),d.original.blocks.map(p=>p.text));
    await d.step(label,{text:await d.text(field),selected:await evaluate('getSelection().toString()')});
  };
  await d.observe(warning);
  assert.equal(await d.text(field),'Old result');
  await d.command('定位失效引用');
  await unchanged('locate');
  await shot('broken-ref-original');
  const point=await mousePoint(field);
  const modifiers=await evaluate('navigator.platform.startsWith("Mac")?4:2');
  for(const type of ['mousePressed','mouseReleased']) {
    await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1,modifiers});
  }
  const alert='.word-missing-reference';
  await d.observe(alert+' [role=alert]');
  const message=await d.text(alert+' [role=alert]');
  assert.match(message,/找不到引用源.*MissingCalibration/u);
  await d.step('jump',{message});
  await shot('broken-ref-jump');
  await mouseClick(alert+button('返回原域'));
  await unchanged('jump closed');
  await d.command('更新选定域');
  const panel='.form-popover form';
  await d.observe(panel+' select');
  const active=await evaluate('document.querySelector(".form-popover form select").value');
  assert.equal(active,d.original.fields.find(f=>f.result==='Old result').id);
  await mouseClick(panel+' button[type=submit]');
  await d.observe(panel+' .word-ref-update-error:not([hidden])');
  const result=await d.text(panel+' .word-ref-update-error');
  assert.match(result,/未更新.*MissingCalibration/u);
  await d.step('refresh',{result});
  await shot('broken-ref-refresh');
  await mouseClick(panel+button('返回原域'));
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  await unchanged('refresh closed');
  await shot('broken-ref-return');
  passed('UI-E070');
}
