import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const file = 'pptx-57-handout-paper-slide-fields-and-notes.pptx';
const ribbon = '.document-ribbon:not([hidden])';
const show = '.office-slideshow[open]';
const surface = '.slide-surface[data-document-page="1"]';
const presenter = show + ' .office-slide-presenter';
const showCommand = title => ribbon + ` button[aria-label="${title}"]`;
export const pptxPresenterFixtures = [file];

export async function checkPptxPresenterDesktop(context) {
  const { hit, mouseClick, until, call, evaluate, ui, shot, openOffice, resize, activeDocument, host, valueOf,
    saveDocument, reopenSavedOffice, toggleMax, project, savedChecklistSamples, passed } = context;
  const visible = selector => evaluate('Boolean(' + ui(selector) + ')');
  const current = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const edit = async () => {
    await hit('edit the native slideshow fixture', '.document-mode[aria-label="编辑"]');
    await hit('open the Slide show ribbon', ribbon + ' [role=tab][aria-label="放映"]');
  };
  await resize(1536, 944);
  await openOffice(file, surface);
  await edit();
  const initial = await current();
  const shown = initial.slides.filter(page => !page.hidden);
  assert.ok(shown.length >= 2);
  const first = shown[0], second = shown[1];
  assert.ok(typeof first.notes.text === 'string' && first.notes.text.trim());
  await evaluate(`(() => {
    const open = window.open.bind(window);
    window.open = (...args) => {
      const view = open(...args);
      if (args[1]?.startsWith('mokrew-presentation-')) window.pptxAudienceForTest = view;
      return view;
    };
  })()`);
  await mouseClick(showCommand('演讲者视图'));
  const display = '.form-popover select[aria-label="放映屏幕"]';
  await until(() => visible(display), 'display picker lists native OS screens');
  const displays = await evaluate('window.mokrew.presentationDisplays()');
  assert.ok(displays.length > 0);
  const requestedDisplay = process.env.MOKREW_PPTX_AUDIENCE_DISPLAY;
  const controllerDisplay = displays.find(entry => entry.current);
  if (requestedDisplay) {
    const secondary = displays.find(entry => entry.label === requestedDisplay);
    assert.ok(secondary && controllerDisplay && secondary.id !== controllerDisplay.id, JSON.stringify(displays));
    await valueOf(display, String(secondary.id));
  }
  const selected = await evaluate('Number(' + ui(display) + '.value)');
  const nativeDisplay = displays.find(entry => entry.id === selected);
  assert.ok(nativeDisplay?.width > 0 && nativeDisplay.height > 0);
  await mouseClick('.form-popover button[type=submit]');
  await until(() => visible(presenter + ' .office-presenter-current .slide-surface'), 'show the presenter preview after opening the target window');
  const titles = async () => evaluate(`(() => {
    const current = ${ui(presenter + ' .office-presenter-current')};
    const next = ${ui(presenter + ' .office-presenter-next')};
    const audience = window.pptxAudienceForTest?.document;
    return { current: current?.textContent, next: next?.textContent, audience: audience?.body?.textContent,
      slide: audience?.querySelector('.office-slideshow-stage')?.dataset.slideId, notes: audience?.querySelector('.office-presenter-notes') !== null,
      origins: [[window.screenX, window.screenY], [window.pptxAudienceForTest?.screenX, window.pptxAudienceForTest?.screenY]],
      bounds: [window.pptxAudienceForTest?.outerWidth, window.pptxAudienceForTest?.outerHeight] };
  })()`);
  const opened = await until(async () => { const result = await titles(); return result.slide === first.id && result; },
    'project the actual first slide into the selected native window');
  const visibleText = shape => shape.elements.find(node => node.text?.trim() && node.text !== shape.notes.text)?.text;
  assert.ok(opened.current.includes(visibleText(first)));
  assert.ok(opened.next.includes(visibleText(second)));
  assert.ok(opened.audience.includes(visibleText(first)));
  assert.equal(opened.notes, false);
  assert.ok(!opened.audience.includes(first.notes.text));
  assert.deepEqual(opened.bounds, [nativeDisplay.width, nativeDisplay.height]);
  if (requestedDisplay) {
    assert.notDeepEqual(opened.origins[0], opened.origins[1]);
    assert.equal(nativeDisplay.current, false);
    console.log('Actual macOS presentation screens', JSON.stringify({ controllerDisplay, nativeDisplay, positions: opened.origins }));
  }
  await until(() => evaluate(ui(presenter + ' .office-presenter-notes p') + '?.textContent === ' + JSON.stringify(first.notes.text)), 'only presenter notes contain the saved text');
  await until(() => evaluate(ui(presenter + ' .office-presenter-timer') + '?.dateTime !== "PT0S"'), 'presenter elapsed timer is moving');
  await shot('checklist-pptx-presenter-current-next-and-notes');
  await mouseClick(show + ' button[aria-label="下一页"]');
  await until(async () => (await titles()).slide === second.id, 'advance the exact native audience slide through presenter controls');
  if (requestedDisplay) {
    assert.equal((await titles()).notes, false);
    if (second.notes?.text) assert.ok(!(await titles()).audience.includes(second.notes.text));
    passed('PPTX-V138');
  }
  await hit('close both windows from presenter controls', show + ' button[aria-label="关闭"]');
  await until(() => evaluate('Boolean(window.pptxAudienceForTest?.closed)'), 'closing the presenter closes the audience window');
  await hit('start rehearsing without existing automatic advance', showCommand('排练计时'));
  await until(() => visible(show + ' .office-slideshow-stage'), 'show the rehearsal canvas');
  await mouseClick(show + ' button[aria-label="下一页"]');
  await until(() => evaluate(ui(show + ' .office-slideshow-stage') + '?.dataset.slideId === ' + JSON.stringify(second.id)), 'record measured time on the first slide');
  await mouseClick(show + ' button[aria-label="应用排练计时"]');
  await until(async () => (await current()).slides.find(page => page.id === first.id).transition?.advanceAfterMs > 0,
    'write rehearsed slide times to the native AST');
  await saveDocument();
  const parts = unzipSync(readFileSync(join(project, file)));
  assert.match(Buffer.from(parts[first.partPath]).toString(), /<p:transition\b[^>]*advTm="\d+"/u);
  assert.match(Buffer.from(parts[second.partPath]).toString(), /<p:transition\b[^>]*advTm="\d+"/u);
  await reopenSavedOffice(file, surface);
  await until(async () => (await current()).slides.find(page => page.id === second.id).transition?.advanceAfterMs > 0,
    'reopen the saved rehearsal timing');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, 'pptx-57-rehearsal-desktop-reopened.pptx'));
  }
  await toggleMax(false);
  passed('PPTX-R062', 'PPTX-R063', 'PPTX-R064', 'PPTX-R065', 'PPTX-R066', 'PPTX-E310');
}
