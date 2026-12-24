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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-14-sections-outline-and-notes.pptx';
export const pptxSlideRosterFixtures = [name];
const first = '.document-body .slide-surface[data-document-page="1"]';
const ribbon = '.document-ribbon:not([hidden])';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage';
const nav = '.office-nav';
const form = '.form-popover form';
const option = title => '[role=menuitem][aria-label=' + JSON.stringify(title) + ']';
const control = title => ribbon + ' [aria-label=' + JSON.stringify(title) + ']:not(:disabled)';
const tab = title => ribbon + ' [role=tab][aria-label=' + JSON.stringify(title) + ']';

export async function checkPptxSlideRosterDesktop(context) {
  const { activeDocument, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, ui, until, waitForForm, valueOf } = context;
  const path = join(project, name);
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const observed = (test, label) => until(test, label);
  const edit = async () => {
    const button = '.document-mode[aria-label="编辑"]';
    if (await evaluate('Boolean(' + ui(button) + ')')) await hit('open native slide tools', button);
    await hit('show native home ribbon', tab('开始'));
  };
  const navRow = page => nav + ' [data-slide-number="' + page + '"]';
  const sectionHeading = sectionId => nav + ' [data-slide-section=' + JSON.stringify(sectionId) + ']';
  const pick = async id => {
    const deck = await read();
    const index = deck.slides.findIndex(slide => slide.id === id);
    assert.ok(index >= 0);
    const state = await host.runtime.dispatch('document.status', { id: await activeDocument() });
    await observed(() => evaluate(ui('.document-body') + '?.dataset.previewDocumentRevision === ' + JSON.stringify(String(state.revision))),
      'load the current slide roster into the editor');
    const section = deck.sections.find(item => item.slideIds.includes(id));
    const header = section && sectionHeading(section.id);
    if (header && await evaluate(ui(header) + '?.getAttribute("aria-expanded") === "false"')) {
      await hit('expand the section containing the selected slide', header);
    }
    const row = navRow(index + 1) + ':has(.slide-surface[data-slide-id=' + JSON.stringify(id) + '])';
    const sectionControl = control('新建分节');
    const changedPage = await evaluate(`(() => {
      if (${ui(row)}?.getAttribute('aria-current') === 'page') return false;
      ${ui(sectionControl)}?.setAttribute('data-test-previous-slide', '');
      return true;
    })()`);
    await hit('select the native slide in the navigator', row);
    await observed(() => evaluate(ui(row) + '?.getAttribute("aria-current") === "page"'), 'show the selected native slide');
    const canvas = '.document-body .slide-surface[data-slide-id=' + JSON.stringify(id) + ']:not([hidden])';
    await observed(() => evaluate('Boolean(' + ui(canvas) + '?.dataset.documentRevision)'), 'paint the selected native slide');
    if (changedPage) {
      await observed(() => evaluate(ui(sectionControl) + '?.hasAttribute("data-test-previous-slide") === false'),
        'bind the rebuilt ribbon command to the selected native slide');
    }
    if (deck.slides[index].layout?.partPath) {
      await observed(() => evaluate(ui(control('版式')) + '?.dataset.layoutPart === ' + JSON.stringify(deck.slides[index].layout.partPath)),
        'update the layout control for the selected native slide');
    }
  };
  const nameForm = async value => {
    await valueOf(form + ' input', value);
    await evaluate(ui(form) + '.requestSubmit()');
    await waitForForm();
  };
  const snapshot = async (suffix, verify) => {
    await saveDocument();
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      copyFileSync(path, join(savedChecklistSamples, 'pptx-14-' + suffix + '-cold.pptx'));
    }
    await reopenSavedOffice(name, first);
    const deck = await read();
    verify(deck, unzipSync(readFileSync(path)));
    await edit();
    return deck;
  };
  const showNext = async expected => {
    await hit('open the slideshow ribbon', tab('放映'));
    await hit('start the show from its first visible slide', control('从头放映'));
    await observed(() => evaluate(ui(stage) + '?.dataset.slideId === "256"'), 'render the real first slideshow page');
    await hit('advance the live slideshow', show + ' button[aria-label="下一页"]:not(:disabled)');
    await observed(() => evaluate(ui(stage) + '?.dataset.slideId === ' + JSON.stringify(expected)), 'render the expected next slideshow page');
    await shot('pptx-14-sideshow-next-' + expected);
    await hit('leave the slideshow', show + ' button[aria-label="关闭"]');
    await edit();
  };

  await resize(1580, 974);
  await openOffice(name, first);
  await edit();
  const source = await read();
  const authoredIds = source.slides.map(slide => slide.id);
  const nativeLayout = source.layouts.find(layout => layout.name === 'Section Header');
  assert.ok(nativeLayout);
  await pick('256');
  await hit('open the native slide layout menu', control('新建幻灯片选项'));
  await hit('insert a slide with the native Section Header placeholders', option('Section Header'));
  const created = await observed(async () => (await read()).slides.find(slide => !authoredIds.includes(slide.id)),
    'see the exact new slide in the current AST');
  assert.equal(created.layout.partPath, nativeLayout.partPath);
  const placeholders = slide => slide.directElements.map(node => [node.placeholder?.type, node.placeholder?.index ?? 0]);
  assert.deepEqual(placeholders(created), [['title', 0], ['body', 1]]);
  await pick(created.id);
  await shot('pptx-14-inserted-blank-native-layout');
  const laidOut = await snapshot('selected-layout', (deck, zip) => {
    const slide = deck.slides.find(slide => slide.id === created.id);
    assert.equal(slide.layout.partPath, nativeLayout.partPath);
    assert.deepEqual(placeholders(slide), placeholders(created));
    assert.ok(zip[slide.partPath]);
  });
  const physicalSlide = laidOut.slides.find(slide => slide.id === created.id).partPath;
  passed('PPTX-E045');

  await pick(created.id);
  await hit('hide the selected slide', control('隐藏幻灯片'));
  await observed(async () => (await read()).slides.find(slide => slide.id === created.id)?.hidden, 'hide the slide in the AST');
  await snapshot('hidden', deck => assert.equal(deck.slides.find(slide => slide.id === created.id).hidden, true));
  await showNext('257');
  passed('PPTX-E049');
  await pick(created.id);
  await hit('unhide the selected slide', control('取消隐藏幻灯片'));
  await observed(async () => (await read()).slides.find(slide => slide.id === created.id)?.hidden === false, 'unhide the slide in the AST');
  await snapshot('shown', deck => assert.equal(deck.slides.find(slide => slide.id === created.id).hidden, false));
  await showNext(created.id);
  passed('PPTX-E050');
  await pick(created.id);
  await hit('delete the selected blank slide', control('删除幻灯片'));
  await observed(async () => !(await read()).slides.some(slide => slide.id === created.id), 'remove the selected slide from the roster');
  await snapshot('deleted', (deck, zip) => {
    assert.deepEqual(deck.slides.map(slide => slide.id), authoredIds);
    assert.equal(zip[physicalSlide], undefined);
  });
  passed('PPTX-E048');

  await pick('257');
  await hit('add the selected slide to a new section', control('新建分节'));
  await nameForm('Supplemental inspection');
  const section = await observed(async () => (await read()).sections.find(item => item.name === 'Supplemental inspection'),
    'create a section starting on the selected native slide');
  assert.deepEqual(section.slideIds, ['257', '258']);
  await observed(() => evaluate('Boolean(' + ui(sectionHeading(section.id)) + ')'), 'render the new section heading');
  await snapshot('section-created', deck => assert.deepEqual(deck.sections.find(item => item.id === section.id).slideIds, ['257', '258']));
  passed('PPTX-E051');

  const manage = async title => {
    await pick('257');
    await hit('open actions for the selected section', control('管理分节'));
    await hit(title, option(title));
  };
  await manage('重命名分节');
  await nameForm('Calibration extras');
  await observed(() => evaluate(ui(sectionHeading(section.id)) + '?.textContent.includes("Calibration extras")'), 'render the renamed section');
  await snapshot('section-renamed', deck => assert.equal(deck.sections.find(item => item.id === section.id).name, 'Calibration extras'));
  passed('PPTX-E052');

  await manage('分节上移');
  const moved = ['257', '258', '256', '259', '260'];
  await observed(async () => (await read()).sections[0].id === section.id, 'move the selected section with its slides');
  await observed(() => evaluate(ui(nav + ' [data-slide-section]') + '?.dataset.slideSection === ' + JSON.stringify(section.id)),
    'paint the moved section as the first section');
  await snapshot('section-moved', deck => {
    assert.equal(deck.sections[0].id, section.id);
    assert.deepEqual(deck.slides.map(slide => slide.id), moved);
  });
  passed('PPTX-E053');
  await manage('合并到下一节');
  await observed(async () => !(await read()).sections.some(item => item.id === section.id), 'merge the selected section with its neighbor');
  const merged = await snapshot('section-merged', deck => {
    assert.equal(deck.sections[0].name, 'Calibration floor');
    assert.deepEqual(deck.sections[0].slideIds, ['257', '258', '256']);
    assert.deepEqual(deck.slides.map(slide => slide.id), moved);
  });
  await observed(() => evaluate('Boolean(' + ui(sectionHeading(merged.sections[0].id)) + ')'), 'paint the merged section after reopen');
  await shot('pptx-14-native-merged-sections-after-cold-reopen');
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples, 'pptx-14-actual-roster.json'),
    JSON.stringify({ original: authoredIds, created: created.id, layout: nativeLayout.partPath,
      final: merged.slides.map(slide => slide.id), sections: merged.sections }, null, 2) + '\n');
  passed('PPTX-E054');
}
