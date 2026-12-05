import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const graph = 'pptx-09-authoritative-presentation-graph.pptx';
const guided = 'pptx-10-saved-view-and-guides.pptx';
export const pptxPresentationGraphFixtures = ['regressions/parser-source/' + graph, guided];
const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
const element = (number, id) => page(number) + ' [data-slide-text-object="slide:' + id + '"]';
const print = '.office-slide-print-preview[open]';
const paper = print + ' .office-slide-print-paper[data-slide-print-layout="notes"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const replacement = 'Verified slide #257';

export async function checkPptxPresentationGraphDesktop({ activeDocument, evaluate, hit, host, openOffice, passed, project,
  reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until }) {
  const dispatch = (action, fields) => host.runtime.dispatch(action, fields);
  const preview = async () => dispatch('document.preview', { id: await activeDocument() });
  const current = async () => (await preview()).content.presentation;
  const apply = async command => {
    const snapshot = await preview();
    return dispatch('document.command', { id: snapshot.document.id, revision: snapshot.document.revision, command });
  };
  const shotText = async (name, selector, content) => {
    const selected = ui(selector);
    await until(() => evaluate(`(() => {
      const target = ${selected};
      if (!target?.textContent.includes(${JSON.stringify(content)})) return false;
      const range = document.createRange();
      range.selectNodeContents(target);
      const visible = [...range.getClientRects()].some(rect => {
        if (!rect.width || !rect.height) return false;
        const x = rect.left + rect.width / 2, y = rect.top + rect.height / 2;
        return y > 80 && y < innerHeight - 45 && target.contains(document.elementFromPoint(x, y));
      });
      if (!visible) target.scrollIntoView({block:'center', behavior:'instant'});
      return visible;
    })()`), 'paint visible title ' + content);
    await shot(name);
  };
  const edit = () => hit('enter native presentation editing', 'button.document-mode[aria-label="编辑"]');
  const write = (fixture, artifact) => {
    if (savedChecklistSamples) copyFileSync(join(project, fixture), join(savedChecklistSamples, artifact));
  };

  async function graphState(firstTitle) {
    const deck = await current();
    assert.deepEqual(deck.slides.map(slide => slide.id), ['257', '256', '258', '259', '260']);
    assert.equal(deck.slides[2].hidden, true);
    assert.equal(deck.slides[0].partPath, 'ppt/slides/slide2.xml');
    assert.equal(deck.slides[0].notes.partPath, 'ppt/notesSlides/notesSlide2.xml');
    assert.equal(deck.slides[0].elements.find(item => item.id === '2').text, firstTitle);
    assert.deepEqual(deck.notesSize, { width: 7_772_400, height: 10_058_400 });
    assert.deepEqual(deck.sections.map(item => item.slideIds), [['257', '256', '258'], ['259', '260']]);
    assert.deepEqual(deck.customShows[0].slideIds, ['256', '259', '260']);
    assert.deepEqual(deck.showProperties.selection, { kind: 'range', start: 2, end: 4 });
    assert.equal(deck.showProperties.mode, 'browse');
    assert.equal(deck.showProperties.loop, true);
    assert.equal(deck.printProperties.colorMode, 'gray');
    await until(() => evaluate(`(() => { const bounds = ${ui(page(1))}?.getBoundingClientRect();
      return bounds?.width > 100 && Math.abs(bounds.width / bounds.height - 9700000/7200000) < .003;
    })()`), 'the page renders at the authored presentation aspect ratio');
    await until(() => evaluate(`${ui(element(1, 2))}?.textContent.trim() === ${JSON.stringify(firstTitle)}`), 'render the native first page title');
  }
  await resize(1536, 970);
  await openOffice(graph, page(1));
  const original = unzipSync(readFileSync(join(project, graph)));
  await graphState('Section A main');
  await hit('open the authored Notes print configuration', '.document-reading-controls button[aria-label="打印预览"]');
  await until(() => evaluate(`(() => {
    const first = ${ui(paper)};
    return first?.textContent.includes('Speaker note 2 / Section A main')
      && Math.abs(parseFloat(first.style.inlineSize) - 7772400/9525) < .01
      && Math.abs(parseFloat(first.style.blockSize) - 10058400/9525) < .01
      && getComputedStyle(first).filter === 'grayscale(1)' && document.querySelectorAll(${JSON.stringify(paper)}).length === 5;
  })()`), 'actual gray notes pages use their own authored dimensions and include the hidden slide');
  await shot('pptx-09-authored-notes-preview');
  await hit('close print preview', print + ' button[aria-label="关闭"]');
  await edit();
  await until(() => evaluate(`Array.from(document.querySelectorAll('.office-nav [data-slide-section]')).map(section => section.textContent).join(' ').includes('Field checks')`),
    'parse and render native section headings');
  await hit('open the slide show controls', ribbon + ' [role=tab][aria-label="放映"]');
  await hit('start the stored range', 'button[aria-label="从头放映"]');
  const stage = '.office-slideshow[open] .office-slideshow-stage';
  const showContains = content => until(() => evaluate(`${ui(stage)}?.textContent.includes(${JSON.stringify(content)})`), 'show paints ' + content);
  await showContains('Section A opening');
  await hit('go to the next in the authored range', '.office-slideshow[open] button[aria-label="下一页"]');
  await showContains('Section B opening');
  await hit('loop past the final shown page', '.office-slideshow[open] button[aria-label="下一页"]');
  await showContains('Section A opening');
  await shot('pptx-09-authored-show-range-and-loop');
  await hit('leave playback', '.office-slideshow[open] button[aria-label="关闭"]');
  await hit('choose an authored custom show', 'button[aria-label="放映指定方案"]');
  await hit('play the authored three-item gallery', '[role="menuitem"][aria-label="Short briefing"]');
  await showContains('Section A opening');
  const gotoMember = '.office-slideshow[open] select[aria-label="跳转幻灯片"]';
  assert.deepEqual(await evaluate(`Array.from(${ui(gotoMember)}.options, option => option.text.split(' · ')[0])`), ['2', '4', '5']);
  await shot('pptx-09-authoritative-custom-show');
  await hit('leave custom playback', '.office-slideshow[open] button[aria-label="关闭"]');
  await apply({ kind: 'presentation.replaceText', slideId: '257', search: 'Section A main', replacement });
  await shotText('pptx-09-current-reordered-canvas', element(1, 2), replacement);
  await saveDocument();
  const archived = unzipSync(readFileSync(join(project, graph)));
  assert.deepEqual(Object.keys(archived).filter(part => !Buffer.from(archived[part]).equals(original[part])), ['ppt/slides/slide2.xml']);
  await reopenSavedOffice(graph, page(1));
  await graphState(replacement);
  await shotText('pptx-09-reordered-graph-native-reopened', element(1, 2), replacement);
  write(graph, 'pptx-09-presentation-graph-desktop-reopened.pptx');
  passed('PPTX-P066', 'PPTX-P067', 'PPTX-P068', 'PPTX-P069', 'PPTX-P070', 'PPTX-P071', 'PPTX-P072',
    'PPTX-P073', 'PPTX-P078', 'PPTX-P079', 'PPTX-P080', 'PPTX-P102');
  await toggleMax(false);

  await openOffice(guided, page(1));
  const originalView = (await current()).viewProperties;
  assert.equal(originalView.lastView, 'sldSorterView');
  assert.equal(originalView.normalView.left.percentage, 21);
  assert.deepEqual(originalView.sorterViewport.scale, { x: { numerator: 3, denominator: 8 }, y: { numerator: 1, denominator: 2 } });
  assert.deepEqual(originalView.slideViewport.origin, { x: -310, y: 620 });
  const guide = direction => page(1) + ' .office-slide-guide[data-orientation="' + direction + '"]';
  const renderedGuide = (direction, coordinate, percent) => until(() => evaluate(`(() => {
    const line = ${ui(guide(direction))};
    return Math.abs(parseFloat(line?.style.${coordinate}) - ${percent}) < .0001;
  })()`), 'render ' + direction + ' guide at ' + percent + '%');
  await edit();
  await renderedGuide('vertical', 'left', 15);
  await renderedGuide('horizontal', 'top', 1_220_787.5 / 6_858_000 * 100);
  await shot('pptx-10-authored-view-guide-positions');
  const guides = [{ orientation: 'vertical', position: 2_133_600 }, originalView.guides[1]];
  await apply({ kind: 'presentation.setViewProperties', ...originalView, guides });
  await renderedGuide('vertical', 'left', 17.5);
  await saveDocument();
  await reopenSavedOffice(guided, page(1));
  assert.deepEqual((await current()).viewProperties, { ...originalView, guides });
  await edit();
  await renderedGuide('vertical', 'left', 17.5);
  await renderedGuide('horizontal', 'top', 1_220_787.5 / 6_858_000 * 100);
  await shot('pptx-10-authored-view-and-guides-reopened');
  write(guided, 'pptx-10-presentation-view-desktop-reopened.pptx');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-10-authored-view-proof.json'),
    JSON.stringify({ before: originalView, reopen: (await current()).viewProperties }, null, 2) + '\n');
  passed('PPTX-P074', 'PPTX-P075', 'PPTX-P076', 'PPTX-P077', 'PPTX-P081');
  await toggleMax(false);
}
