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
import { commitSlideText, selectSlideText, slideTextEditor } from './check-pptx-text-input.mjs';

const fixture = 'pptx-13-native-text-replacement.pptx';
const equationFixture = 'pptx-mokrew-113-adjacent-inline-equation.pptx';
export const pptxProtectedInlineFixtures = [fixture, equationFixture];
const cellFixture = 'pptx-mokrew-113-protected-inline-table-cell.pptx';
const timingFixture = 'pptx-48-timing-contexts-and-transition-gallery.pptx';
export const pptxProtectedContextFixtures = [cellFixture, timingFixture];

export async function checkPptxProtectedInline(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const surface = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const shape = surface + ' [data-slide-shape="3"]';
  const editor = shape + ' > ' + slideTextEditor;
  const path = join(project, fixture);
  const original = unzipSync(readFileSync(path));
  const textBody = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' }))
    .content.presentation.slides[0].elements.find(item => item.id === '3').textBody;
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  await resize(1536, 944);
  await openOffice(fixture, surface);
  await hit('edit the native mixed text', '.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(shape) + ')'), 'the editable shape has loaded');
  await evaluate(ui(shape) + '.focus()');
  await key('F2', 113);
  await until(() => evaluate('document.activeElement === ' + ui(editor)), 'the text with native nodes has a real canvas caret');
  const before = await textBody();
  const runs = before.paragraphs[0].runs;
  const protectedMarkers = () => evaluate(`[...${ui(editor)}.querySelectorAll('[data-slide-text-protected]')].map(span =>
    [span.textContent, span.getAttribute('href'), span.getAttribute('contenteditable')])`);
  const markers = await protectedMarkers();
  assert.equal(markers.length, 3);
  assert.ok(markers.some(([text, href]) => text.includes('bration') && href));
  assert.ok(markers.every(([, , editable]) => editable === 'false'));

  await evaluate(selectSlideText(ui(editor), 3));
  await call('Input.insertText', { text: '✓' });
  const afterLink = runs.slice(0, 3).reduce((sum, run) => sum + run.text.length, 0) + 2;
  await evaluate(selectSlideText(ui(editor), afterLink));
  await call('Input.insertText', { text: '！' });
  const draft = await evaluate(ui(editor) + '.textContent');
  assert.match(draft, /Bef✓ore /u);
  assert.match(draft, /C！alibration after/u);
  assert.deepEqual(await protectedMarkers(), markers);
  await evaluate(selectSlideText(ui(editor), 1, afterLink + 2));
  await call('Input.insertText', { text: 'This crosses the hyperlink' });
  assert.equal(await evaluate(ui(editor) + '.textContent'), draft);
  assert.deepEqual(await textBody(), before);
  await shot('pptx-113-neighbor-text-with-live-native-nodes');
  await commitSlideText(context);
  const after = await until(async () => {
    const body = await textBody();
    return body.text.includes('✓') && body;
  }, 'write the edited neighbors using native character edits');
  for (const index of [2, 4, 5]) assert.deepEqual(after.paragraphs[0].runs[index], runs[index]);
  assert.deepEqual(after.paragraphs[1], before.paragraphs[1]);
  const history = caption => hit(caption, `.office-quick-actions button[aria-label="${caption}"]:not(:disabled)`);
  await history('撤销');
  await until(async () => (await textBody()).text === before.text, 'undo both neighbor edits as one canvas transaction');
  await history('重做');
  await until(async () => (await textBody()).text === after.text, 'redo the canvas edit without rewriting the native nodes');
  await saveDocument();
  await reopenSavedOffice(fixture, surface);
  assert.deepEqual(await textBody(), after);
  const saved = unzipSync(readFileSync(path));
  const changed = Object.keys(original).filter(part => !Buffer.from(original[part]).equals(saved[part]));
  assert.deepEqual(changed, ['ppt/slides/slide1.xml']);
  const nativeMarkup = entries => Buffer.from(entries['ppt/slides/slide1.xml']).toString().match(
    /<a:(?:br|hlinkClick)\b[^>]*\/>|<a:fld\b[^>]*>[\s\S]*?<\/a:fld>/gu);
  assert.deepEqual(nativeMarkup(saved), nativeMarkup(original));
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, fixture));
  await shot('pptx-113-reopened-preserved-native-nodes');
  passed('PPTX-113 neighboring text and native links, fields and breaks');
  await toggleMax(false);

  await openOffice(equationFixture, surface);
  await hit('edit a native equation with plain text on both sides', '.document-mode[aria-label="编辑"]');
  const equationShape = surface + ' [data-slide-shape="2"]';
  const equationEditor = equationShape + ' > ' + slideTextEditor;
  const equationPath = join(project, equationFixture);
  const originalEquation = unzipSync(readFileSync(equationPath));
  const getEquation = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' }))
    .content.presentation.slides[0].elements.find(item => item.id === '2').textBody.paragraphs[0];
  const expression = await getEquation();
  const [lead, formula, trail] = expression.runs;
  assert.ok(formula.math);
  await until(() => evaluate('Boolean(' + ui(equationShape) + ')'), 'the formula shape has mounted');
  await evaluate(ui(equationShape) + '.focus()');
  await key('F2', 113);
  await until(() => evaluate('Boolean(' + ui(equationEditor + ' [data-slide-text-protected] [data-slide-math]') + ')'),
    'keep the native equation rendered in the editable paragraph');
  await evaluate(selectSlideText(ui(equationEditor), lead.text.length + formula.text.length + 3));
  await call('Input.insertText', { text: '✓' });
  await shot('pptx-113-equation-with-live-neighbor');
  await commitSlideText(context);
  const revised = await until(async () => {
    const line = await getEquation();
    return line.runs[2].text === trail.text.slice(0, 3) + '✓' + trail.text.slice(3) && line;
  }, 'change only the text alongside the centered equation');
  assert.deepEqual(revised.runs.slice(0, 2), [lead, formula]);
  await history('撤销');
  await until(async () => (await getEquation()).text === expression.text, 'undo neighboring equation text');
  await history('重做');
  await until(async () => (await getEquation()).text === revised.text, 'redo neighboring equation text');
  await saveDocument();
  await reopenSavedOffice(equationFixture, surface);
  assert.deepEqual(await getEquation(), revised);
  const formulaMarkup = entries => Buffer.from(entries['ppt/slides/slide1.xml']).toString().match(
    /<a14:m\b[^>]*>[\s\S]*?<\/a14:m>/u)?.[0];
  assert.ok(formulaMarkup(originalEquation));
  assert.equal(formulaMarkup(unzipSync(readFileSync(equationPath))), formulaMarkup(originalEquation));
  if (savedChecklistSamples) copyFileSync(equationPath, join(savedChecklistSamples, equationFixture));
  await shot('pptx-113-equation-reopened');
  passed('PPTX-113 native equation and unchanged adjoining runs');
  await toggleMax(false);
}

export async function checkPptxProtectedContexts(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const canvas = page => `.document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
  const shape = (page, id) => canvas(page) + ` [data-slide-shape="${id}"]`;
  const edit = '.document-mode[aria-label="编辑"]';
  const editing = '.document-mode[aria-label="只读"]:not([aria-busy])';
  const live = '.office-slideshow[open]';
  const history = label => hit(label, `.office-quick-actions button[aria-label="${label}"]:not(:disabled)`);
  const visible = (selector, label) => until(() => evaluate(`Boolean(${ui(selector)})`), label);
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const revision = async () => (await host.runtime.dispatch('document.status', { id: await activeDocument() })).revision;
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const enterEditor = async () => {
    if (await evaluate(`Boolean(${ui(edit)})`)) await hit('enter the document editor', edit);
    await visible(editing, 'finish switching presentation mode');
  };
  const painted = async page => {
    const current = String(await revision());
    await until(() => evaluate(`${ui(canvas(page))}?.dataset.documentRevision === ${JSON.stringify(current)}`), 'paint the current native projection');
  };
  const goTo = async n => {
    const thumbnail = `.office-nav:not([hidden]) [data-slide-number="${n}"]`;
    await hit('select the desired slide in the editor thumbnail pane', thumbnail);
    await visible(thumbnail + '[aria-current="page"]', 'navigate to the native slide selected in the pane');
    await painted(n);
  };
  const snapshot = file => unzipSync(readFileSync(join(project, file)));
  const changedParts = (before, after) => {
    assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
    return Object.keys(before).filter(part => !Buffer.from(before[part]).equals(Buffer.from(after[part])));
  };
  const editShape = async (page, id) => {
    await evaluate(`${ui(shape(page,id))}.focus({ preventScroll: true })`);
    await key('F2', 113);
    const field = shape(page, id) + ' > ' + slideTextEditor;
    await visible(field, 'start editing on the actual canvas');
    return field;
  };
  const present = async () => {
    await hit('open presentation commands', '.document-ribbon:not([hidden]) [role=tab][aria-label="放映"]');
    await hit('play the current slide', '.document-ribbon:not([hidden]) button[aria-label="从当前页放映"]');
    await visible(live, 'open the real slideshow');
  };

  await resize(1600, 960);
  await openOffice(cellFixture, canvas(1));
  const originalCell = snapshot(cellFixture);
  await enterEditor();
  await painted(1);
  const cells = async () => (await deck()).slides[0].elements.find(item => item.type === 'table').rows[0].cells;
  const [source, neighbor] = await cells();
  const original = source.textBody.paragraphs[0].runs;
  assert.deepEqual(original.map(run => run.text), ['Check ', 'Permit', ' at gate.', '\n', '12/2/2026', ' with ', 'x^2', ' on record.']);
  const cell = canvas(1) + ` [data-slide-cell="${source.id}"]`;
  const editor = cell + slideTextEditor;
  await mouseClick(cell);
  if (!(await evaluate(`Boolean(${ui(editor)})`))) await key('F2', 113);
  await visible(editor, 'edit ordinary text inside the cell with authored native nodes');
  const protectedRuns = () => evaluate(`Array.from(${ui(editor)}.querySelectorAll('[data-slide-text-protected]'), run => ({
    text: run.textContent, href: run.getAttribute('href'), field: run.dataset.slideField,
    equation: Boolean(run.querySelector('[data-slide-math]')), editable: run.contentEditable,
  }))`);
  const native = await protectedRuns();
  assert.equal(native.length, 4);
  assert.ok(native.some(run => run.href === 'https://example.com/permit-table'));
  assert.ok(native.some(run => run.field === 'datetime1' && run.text === '12/2/2026'));
  assert.ok(native.some(run => run.equation));
  assert.ok(native.every(run => run.editable === 'false'));
  const enter = async (offset, insert) => {
    await evaluate(selectSlideText(ui(editor), offset));
    await call('Input.insertText', { text: insert });
  };
  const startOf = index => original.slice(0, index).reduce((sum, run) => sum + run.text.length, 0);
  const committed = await revision();
  await enter(2, '✓');
  await enter(startOf(5) + 3, '审');
  await enter(startOf(7) + 6, '签');
  const draft = await evaluate(`${ui(editor)}.textContent`);
  assert.match(draft, /Ch✓eck/u);
  assert.match(draft, /w审ith/u);
  assert.match(draft, /on 签record/u);
  await evaluate(selectSlideText(ui(editor), 2, startOf(5) + 3));
  await call('Input.insertText', { text: 'replace protected content' });
  assert.equal(await evaluate(`${ui(editor)}.textContent`), draft);
  assert.deepEqual(await protectedRuns(), native);
  assert.deepEqual(await cells(), [source, neighbor]);
  assert.equal(await revision(), committed);
  await shot('pptx-113-native-cell-neighbor-draft');
  await commitSlideText(context);
  const revised = await until(async () => {
    const current = (await cells())[0];
    return current.text.includes('签') && current;
  }, 'write the three permitted edits as one native cell change');
  const newRuns = revised.textBody.paragraphs[0].runs;
  for (const index of [1,2,3,4,6]) assert.deepEqual(newRuns[index], original[index]);
  assert.deepEqual((await cells())[1], neighbor);
  await history('撤销');
  await until(async () => (await cells())[0].text === source.text, 'undo the one cell transaction');
  await history('重做');
  await until(async () => (await cells())[0].text === revised.text, 'restore the adjacent contents without changing the native runs');
  await saveDocument();
  await reopenSavedOffice(cellFixture, canvas(1));
  assert.deepEqual(await cells(), [revised, neighbor]);
  const savedCell = snapshot(cellFixture);
  assert.deepEqual(changedParts(originalCell, savedCell), ['ppt/slides/slide1.xml']);
  const protectedXml = value => Buffer.from(value['ppt/slides/slide1.xml']).toString().match(
    /<a:(?:br|hlinkClick)\b[^>]*\/>|<a:fld\b[^>]*>[\s\S]*?<\/a:fld>|<a14:m\b[^>]*>[\s\S]*?<\/a14:m>/gu);
  assert.deepEqual(protectedXml(savedCell), protectedXml(originalCell));
  await enterEditor();
  await present();
  const shownCell = live + ` [data-slide-cell="${source.id}"]`;
  await visible(shownCell + ' [data-slide-math]', 'paint the saved formula on the actual audience stage');
  assert.match(await evaluate(`${ui(shownCell)}.textContent`), /Ch✓eck.*12\/2\/2026 w审ith.*on 签record/su);
  await shot('pptx-113-native-cell-reopened-show');
  await key('Escape', 27);
  await toggleMax(false);

  await openOffice(timingFixture, canvas(1));
  const originalTiming = snapshot(timingFixture);
  await enterEditor();
  const timing = (await deck()).slides.findIndex(page => page.partPath === 'ppt/slides/slide5.xml') + 1;
  assert.ok(timing > 0);
  await goTo(timing);
  const findTiming = async () => (await deck()).slides[timing - 1];
  const authored = await findTiming();
  const originalTitle = authored.elements.find(element => element.id === '2').text;
  const originalParagraph = authored.elements.find(element => element.id === '6').text;
  const nativeTiming = bytes => Buffer.from(bytes['ppt/slides/slide5.xml']).toString()
    .match(/<p:timing\b[^>]*>[\s\S]*?<\/p:timing>/u)?.[0].replace(/<([\w:.-]+)([^<>]*?)><\/\1>/gu, '<$1$2/>');
  const timingXml = nativeTiming(originalTiming);
  assert.match(timingXml, /<p:charRg st="1" end="4"\s*\/>/u);
  assert.match(timingXml, /<p:pRg st="0" end="0"\s*\/>/u);
  const titleField = await editShape(timing, '2');
  await evaluate(selectSlideText(ui(titleField), originalTitle.length));
  await call('Input.insertText', { text: ' · cleared' });
  await commitSlideText(context);
  const title = originalTitle + ' · cleared';
  await until(async () => (await findTiming()).elements.find(element => element.id === '2').text === title, 'commit after the character animation range');
  await painted(timing);
  const paragraphField = await editShape(timing, '6');
  await evaluate(selectSlideText(ui(paragraphField), originalParagraph.length));
  await call('Input.insertText', { text: ' Cleared.' });
  await commitSlideText(context);
  const paragraph = originalParagraph + ' Cleared.';
  await until(async () => (await findTiming()).elements.find(element => element.id === '6').text === paragraph, 'edit within the same animated paragraph');
  assert.deepEqual((await findTiming()).animations, authored.animations);
  await history('撤销');
  await until(async () => (await findTiming()).elements.find(element => element.id === '6').text === originalParagraph, 'undo the paragraph content without rewriting timing');
  await history('撤销');
  await until(async () => (await findTiming()).elements.find(element => element.id === '2').text === originalTitle, 'undo the character-range neighbor edit');
  assert.deepEqual((await findTiming()).animations, authored.animations);
  await history('重做');
  await until(async () => (await findTiming()).elements.find(element => element.id === '2').text === title, 'redo the character-range neighbor edit');
  await history('重做');
  await until(async () => (await findTiming()).elements.find(element => element.id === '6').text === paragraph, 'redo the paragraph content');
  await saveDocument();
  await reopenSavedOffice(timingFixture, canvas(1));
  const reopened = await findTiming();
  assert.deepEqual(reopened.animations, authored.animations);
  assert.deepEqual(reopened.elements.filter(element => ['2','6'].includes(element.id)).map(element => element.text), [title, paragraph]);
  const savedTiming = snapshot(timingFixture);
  assert.deepEqual(changedParts(originalTiming, savedTiming), ['ppt/slides/slide5.xml']);
  assert.equal(nativeTiming(savedTiming), timingXml);
  await enterEditor();
  await goTo(timing);
  await present();
  const playedTitle = live + ' [data-presentation-shape="2"]';
  await until(() => evaluate(`${ui(playedTitle)}?.textContent === ${JSON.stringify(title)}`), 'render the edited animated slide in real playback');
  assert.equal(await evaluate(`${ui(live + ' [data-presentation-shape="6"]')}?.textContent`), paragraph);
  await until(() => evaluate(`(() => {
    const title = ${ui(playedTitle)};
    const stage = title?.closest('.office-slideshow-stage');
    return Boolean(stage && stage.getAnimations({ subtree: true }).every(animation => animation.playState !== 'running')
      && getComputedStyle(title).opacity === '0');
  })()`), 'finish the page transition before displaying the title entrance');
  await key('ArrowRight', 39);
  await until(() => evaluate(`(() => {
    const title = ${ui(playedTitle)};
    const paper = title?.closest('.slide-surface');
    return Boolean(paper && title.getBoundingClientRect().width && getComputedStyle(title).opacity === '1'
      && getComputedStyle(paper).opacity === '1');
  })()`), 'complete the actual entrance and visibly show the edited title');
  await shot('pptx-113-animated-text-reopened-show');
  await key('Escape', 27);
  if (savedChecklistSamples) {
    copyFileSync(join(project, cellFixture), join(savedChecklistSamples, 'pptx-113-protected-cell-reopened.pptx'));
    copyFileSync(join(project, timingFixture), join(savedChecklistSamples, 'pptx-113-animated-text-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-113-protected-contexts-proof.json'), JSON.stringify({
      cell: { sourceId: source.id, native, text: revised.text, unaffectedCell: neighbor.text },
      animated: { page: timing, title, paragraph, animationTargets: authored.animations,
        characterRange: [1, 4], paragraphRange: [0, 0], sameNativeTimingStructure: true },
    }, null, 2) + '\n');
  }
  passed('PPTX-113 protected cell fields, hyperlink, break and equation, and retained native paragraph/character timing ranges');
  await toggleMax(false);
}
