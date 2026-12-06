import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { controlDesignFixtures, boundStoreId, boundPath, namedStation, enteredOperator } from './docx-control-design-cases.mjs';

export { controlDesignFixtures };

export async function checkDocxControlDesign(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click,
    valueOf, toggleMax, resize, project, savedChecklistSamples, ui, waitForForm, activeDocument, host } = context;
  const [mapping, protectedForm] = controlDesignFixtures;
  const q = JSON.stringify;
  const pane = '.office-page';
  const root = '.document-body ' + pane;
  const controls = '[role=tab][aria-label="开发工具"]';
  const mode = '.document-ribbon button[aria-label="控件设计模式"]';
  const target = '.word-xml-mapping';
  const control = (name, scope = target) => scope + ' [aria-label=' + q(name) + ']';
  const expectText = (wanted, reason) => until(() => evaluate(`[...document.querySelectorAll(${q(root)})]
      .some(page => page.innerText.includes(${q(wanted)}))`), reason);
  const openDesign = async () => {
    await hit('Edit Word contents', 'button.document-mode[aria-label="编辑"]');
    await hit('Open Developer ribbon', controls);
  };
  const openMapping = async () => {
    await hit('Open XML mapping pane', '.document-ribbon button[aria-label="XML 映射窗格"]:not(:disabled)');
    await until(() => evaluate(`(() => {
      const p = ${ui(target)};
      return p && getComputedStyle(p).visibility === 'visible' && Number(getComputedStyle(p).opacity) > .98;
    })()`), 'The actual XML mapping pane is displayed');
  };
  const copy = (name, native) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, name), native);
  };

  await resize(1750, 1000);
  await openOffice(mapping, pane);
  await openDesign();
  assert.equal(await evaluate(`document.querySelectorAll(${q(root + ' [data-word-control-design]')}).length`), 0);
  await hit('Enable control design mode', mode);
  await until(() => evaluate(`(() => {
    const node = ${ui(root + ' [data-word-control-design="Inspection station"]')};
    return node && getComputedStyle(node).outlineStyle === 'dashed'
      && getComputedStyle(node, '::before').content.includes('Inspection station')
      && ${ui(mode)}?.getAttribute('aria-pressed') === 'true';
  })()`), 'Authoring mode visibly marks the true content control and displays its label');
  await shot('docx-76-control-design');
  await hit('Disable control design mode', mode);
  await until(() => evaluate(`!${ui(root + ' [data-word-control-design]')} && ${ui(mode)}?.getAttribute('aria-pressed') === 'false'`),
    'Leaving design mode removes its visual tags');

  await openMapping();
  const controlsList = control('内容控件');
  const ids = await evaluate(`Object.fromEntries([...${ui(controlsList)}.options].map(option => [option.text, option.value]))`);
  await valueOf(controlsList, ids['Dispatch reference']);
  assert.equal(await evaluate(`${ui('[data-word-xml-bound-path]')}.textContent`), '/fac:inspection[1]/fac:dispatch[1]/fac:reference[1]');
  await valueOf(controlsList, ids['Inspection station']);
  await valueOf(control('XML 部件'), boundStoreId);
  const targets = await evaluate(`[...${ui(control('绑定目标'))}.options].map(option => option.value)`);
  assert.ok(targets.includes(boundPath) && targets.includes(boundPath + '/@zone'));
  await valueOf(control('绑定目标'), boundPath);
  assert.equal(await evaluate(`${ui('[data-word-xml-target-preview]')}.textContent`), namedStation);
  await shot('docx-76-xml-mapping-targets');
  await hit('Bind native XML target to the selected content control', target + ' button[aria-label="绑定到控件"]:not(:disabled)');
  await expectText('Inspection station: ' + namedStation, 'The actual paper paints the newly bound store value');
  await saveDocument();
  const mappedNative = readFileSync(join(project, mapping));
  const mappedArchive = unzipSync(mappedNative);
  const mappedXml = Buffer.from(mappedArchive['word/document.xml']).toString();
  assert.ok(mappedXml.includes('w:storeItemID="' + boundStoreId + '"'));
  assert.ok(mappedXml.includes('w:xpath="' + boundPath + '"'));
  assert.match(Buffer.from(mappedArchive['customXml/item76.xml']).toString(), /Dry dock console West/u);
  copy('docx-76-saved-xml-mapping.docx', mappedNative);
  await reopenSavedOffice(mapping, pane);
  await expectText('Inspection station: ' + namedStation, 'Reopened native control reads the new underlying XML mapping');
  await openDesign();
  await openMapping();
  await valueOf(controlsList, ids['Inspection station']);
  assert.equal(await evaluate(`${ui('[data-word-xml-bound-path]')}.textContent`), boundPath);
  await shot('docx-76-reopened-xml-mapping');
  await click(target + ' [aria-label="关闭"]');
  await toggleMax(false);

  await openOffice(protectedForm, pane);
  await openDesign();
  const allowed = name => root + ' [data-word-fill-control][aria-label=' + q(name) + ']';
  const fill = async (label, value) => {
    await hit('Fill ' + label, allowed(label));
    const field = control(label, '.form-popover');
    await until(() => evaluate('Boolean(' + ui(field) + ')'), 'Allowed control has a single value editor');
    await valueOf(field, value);
    await evaluate(ui('.form-popover form') + '.requestSubmit()');
    await waitForForm();
  };
  assert.equal(await evaluate(`Boolean(${ui(allowed('Supervisory approval'))} || ${ui(root + ' [contenteditable="true"]')})`), false);
  await fill('Shift operator', enteredOperator);
  await fill('Handover complete', 'true');
  await expectText('Shift operator: ' + enteredOperator, 'The permitted text field paints the new value');
  await expectText('☒', 'The permitted checkbox paints the checked state');
  await expectText('Fixed review record', 'Protected supervisory content remains present');
  await shot('docx-76-filled-protected-form');
  await saveDocument();
  const filled = readFileSync(join(project, protectedForm));
  const entries = unzipSync(filled);
  assert.match(Buffer.from(entries['word/settings.xml']).toString(), /w:documentProtection w:edit="forms" w:enforcement="1"/u);
  assert.match(Buffer.from(entries['word/document.xml']).toString(), /w14:checked w14:val="1"/u);
  assert.match(Buffer.from(entries['customXml/item76.xml']).toString(), /<fac:operator>Elena Mercer<\/fac:operator>/u);
  copy('docx-76-saved-protected-form.docx', filled);
  await reopenSavedOffice(protectedForm, pane);
  await expectText('Shift operator: ' + enteredOperator, 'The native reopened protected control retains the stored text');
  await expectText('☒', 'The native reopened checkbox retains its checked state');
  await expectText('Fixed review record', 'The native locked supervisory control is preserved');
  await shot('docx-76-reopened-protected-form');
  await toggleMax(false);

  const linkedRepeat = 'sample1-content-controls-e2e.docx';
  await openOffice(linkedRepeat, pane);
  await expectText('Book', 'Original linked order title appears on the page');
  await expectText('Pen', 'The other linked order title appears on the page');
  await openDesign();
  const id = await activeDocument();
  const controlsForFile = async () => (await host.runtime.dispatch('document.preview', { id })).content.word.contentControls;
  const group = (await controlsForFile()).find(control => control.id === '8200');
  await hit('Insert a repeat item with the actual Developer ribbon', 'button[aria-label="添加重复记录"]:not(:disabled)');
  const position = '.form-popover [aria-label="在第几条记录后"]';
  await until(() => evaluate('Boolean(' + ui(position) + ')'), 'The add-record dialog opens');
  await valueOf(position, '1');
  await evaluate(ui('.form-popover form') + '.requestSubmit()');
  await waitForForm();
  const inserted = (await controlsForFile()).find(control => control.title === '订单标题' && control.repeatingSectionItemIndex === 1);
  assert.equal(inserted.dataBinding.value, '');
  await host.runtime.dispatch('document.command', { id, command: { kind: 'word.updateContentControl',
    contentControlId: inserted.contentControlId, value: 'Sensor clip' } });
  await expectText('Sensor clip', 'The inserted record displays the current bound value');
  await host.runtime.dispatch('document.command', { id, command: { kind: 'word.deleteRepeatingSectionItem',
    contentControlId: group.contentControlId, itemIndex: 0 } });
  const verifyRepeat = () => until(() => evaluate(`(() => {
    const titles = [...document.querySelectorAll(${q(root + ' p[data-paragraph]')})]
      .filter(p => ['Book', 'Pen', 'Sensor clip'].includes(p.innerText) && p.getBoundingClientRect().height > 0)
      .map(p => p.innerText);
    return titles.join('|') === 'Sensor clip|Pen';
  })()`), 'The render shows exactly the two current bound records in source order');
  await verifyRepeat();
  await saveDocument();
  const repeated = readFileSync(join(project, linkedRepeat));
  const repeatEntries = unzipSync(repeated);
  const data = Buffer.from(repeatEntries['customXml/item1.xml']).toString();
  const repeatXml = Buffer.from(repeatEntries['word/document.xml']).toString();
  assert.match(data, /<c:title>Sensor clip<\/c:title>/u);
  assert.doesNotMatch(data, /<c:title>Book<\/c:title>/u);
  assert.equal(repeatXml.match(/<w15:repeatingSectionItem\s*\/>/gu).length, 2);
  copy('sample1-content-controls-saved-repeat.docx', repeated);
  await reopenSavedOffice(linkedRepeat, pane);
  await verifyRepeat();
  await evaluate(`[...document.querySelectorAll(${q(root + ' p[data-paragraph]')})]
    .find(p => p.innerText === 'Sensor clip').scrollIntoView({ block: 'center', behavior: 'instant' })`);
  await shot('sample1-content-controls-reopened-repeat');
  await toggleMax(false);
  passed('DOCX-E219', 'DOCX-E220', 'DOCX-E221', 'DOCX-E231');
  passed('DOCX-E230', 'DOCX-P218');
}
