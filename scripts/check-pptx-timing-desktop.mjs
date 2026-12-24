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
import { timingReader } from './pptx-timing-inspection.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { timingClauses } from './pptx-timing-cases.mjs';

const name = 'pptx-48-timing-contexts-and-transition-gallery.pptx';
export const pptxTimingFixtures = [name];
const effects = ['blinds', 'checker', 'circle', 'comb', 'cover', 'cut', 'diamond', 'dissolve', 'fade', 'newsflash',
  'plus', 'pull', 'push', 'random', 'randomBar', 'split', 'strips', 'wedge', 'wheel', 'wipe', 'zoom'];
const captions = ['Breakwater sound cue', 'Push transition', 'Mooring plan morph', 'Timing end marker',
  ...effects.map(effect => 'Breakwater cue · ' + effect)];
const slidePart = number => 'ppt/slides/slide' + number + '.xml';

export async function checkPptxTimingDesktop(context) {
  const { openOffice, saveDocument, reopenSavedOffice, evaluate, until, hit, valueOf, resize, waitForForm,
    ui, shot, toggleMax, mouseClick, project, savedChecklistSamples, tree, passed } = context;
  const readPptxTimingAst = await timingReader(tree);
  const timingPart = slidePart(5);
  const parse = (pkg, part = timingPart) => readPptxTimingAst(new Map(Object.entries(pkg)), part);
  const rowType = { name: '原生类型', path: '结构位置', value: '值' };
  const flatten = nodes => nodes.flatMap(node => [node, ...flatten(node.children)]);
  const readRows = roots => roots.flatMap(node => [{
    name: node.name.qualifiedName, type: node.kind, path: node.path,
    fields: [
      [rowType.name, node.kind === 'extension' ? '扩展标记' : node.kind],
      [rowType.path, node.path],
      ...node.attributes.map(({ name, value }) => [name.qualifiedName, value]),
      ...(node.text ? [[rowType.value, node.text]] : []),
    ],
  }, ...readRows(node.children)]);

  const canvas = '.document-body .slide-surface';
  const page = index => canvas + '[data-document-page="' + index + '"]:not([hidden])';
  const ribbon = '.document-ribbon:not([hidden])';
  const tab = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
  const control = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
  const picker = '.document-reading-controls .slide-picker';
  const locator = number => '.office-nav [data-slide-number="' + number + '"]';
  const dialog = '.presentation-timing-dialog[open]';
  const search = dialog + ' input[type=search]';
  const close = () => hit('close the timeline inspection', dialog + ' button[aria-label="关闭"]');
  const file = join(project, name);
  const original = unzipSync(readFileSync(file));
  const edit = () => hit('open the native editor', '.document-mode[aria-label="编辑"]');
  const contains = (selector, text) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(text) + ')'), 'render ' + text);
  const selectInReader = async number => {
    await valueOf(picker, String(number));
    await until(() => evaluate('Boolean(' + ui(page(number)) + ')'), 'render numbered slide ' + number);
  };
  const selectInEditor = async number => {
    await hit('activate slide ' + number, locator(number));
    await until(() => evaluate(ui(locator(number)) + '?.getAttribute("aria-current") === "page"'), 'selected slide ' + number);
    await until(() => evaluate('Boolean(' + ui(page(number)) + '?.dataset.documentRevision)'), 'paint editor slide ' + number);
    await contains(page(number), captions[number - 1]);
  };
  const timeline = async (number = 5) => {
    await hit('open Animation ribbon', tab('动画'));
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    await hit('inspect the selected slide timing', control('查看时间轴'));
    await contains(dialog + ' header', slidePart(number));
  };
  const captureRows = async (expected, phase) => {
    const entry = dialog + ' article[data-pptx-timing-type]';
    const next = dialog + ' footer button[aria-label="下页"]';
    const rows = [];
    for (let offset = 0; offset < expected.length; offset += 50) {
      const count = Math.min(50, expected.length - offset);
      const firstPath = expected[offset].path;
      const page = await until(() => evaluate(`(() => {
        const elements = [...document.querySelectorAll(${JSON.stringify(entry)})];
        const location = elements[0]?.querySelector('dd:nth-of-type(2)')?.textContent;
        if (elements.length !== ${count} || location !== ${JSON.stringify(firstPath)}) return;
        return elements.map(node => {
          const fields = [...node.querySelectorAll('dt')].map(term => [term.textContent, term.nextElementSibling.textContent]);
          return { name: node.querySelector('strong').textContent, type: node.dataset.pptxTimingType, path: fields[1][1], fields };
        });
      })()`), phase + ' native timing rows ' + (offset + 1) + '–' + (offset + count));
      assert.deepEqual(page, expected.slice(offset, offset + count));
      rows.push(...page);
      if (offset === 0 || offset + count === expected.length) await shot('checklist-pptx-48-' + phase + '-timing-' + offset);
      if (offset + count < expected.length) await hit('read the next timing page', next + ':not([disabled])');
    }
    assert.equal(await evaluate(ui(next) + '.disabled'), true);
    return rows;
  };
  const query = async name => {
    await valueOf(search, name);
    await hit('search authored timing nodes', dialog + ' button[aria-label="查找"]');
  };
  const types = (qname, expected) => until(() => evaluate(`(() => {
    const nodes = [...document.querySelectorAll(${JSON.stringify(dialog + ' [data-pptx-timing-type]')})];
    const kinds = [...new Set(nodes.filter(node => node.querySelector('strong')?.textContent === ${JSON.stringify(qname)})
      .map(node => node.dataset.pptxTimingType))].sort();
    return JSON.stringify(kinds) === ${JSON.stringify(JSON.stringify([...expected].sort()))};
  })()`), 'qualified native context of ' + qname);

  const galleryOrder = [5, ...captions.map((_, index) => index + 1).filter(number => number !== 5)];
  const sourceNodes = galleryOrder.flatMap(number => flatten(parse(original, slidePart(number))));
  const expectedWitnesses = timingClauses.map(([localName, nativeType, parentType], index) => {
    const node = sourceNodes.find(candidate => candidate.name.qualifiedName === 'p:' + localName
      && candidate.kind === nativeType && (!parentType || candidate.parentType === parentType));
    const item = 'PPTX-V' + String(index + 23).padStart(3, '0');
    assert.ok(node, item + ' has an authored witness');
    return { item, clause: '19.5.' + (index + 1), name: node.name.qualifiedName, nativeType, parentType: node.parentType,
      part: node.partPath, path: node.path };
  });
  const witnessParts = new Set(expectedWitnesses.map(witness => witness.part));
  const captureGallery = async (pkg, phase, primaryRows) => {
    const rowsByPart = { [timingPart]: primaryRows };
    for (const index of captions.keys()) {
      const number = index + 1;
      const part = slidePart(number);
      if (!witnessParts.has(part) || part === timingPart) continue;
      await selectInEditor(number);
      await timeline(number);
      rowsByPart[part] = await captureRows(readRows(parse(pkg, part)), phase + '-slide-' + number);
      await close();
    }
    return rowsByPart;
  };

  await resize(1536, 944);
  await openOffice(name, canvas);
  await hit('read one complete presentation slide at a time', '.document-reading-controls button[aria-label="单页查看"]');
  for (const [index, name] of captions.entries()) {
    await selectInReader(index + 1);
    await contains(page(index + 1), name);
  }
  await selectInReader(5);
  const player = page(5) + ' video';
  await until(() => evaluate('Boolean(' + ui(page(5) + ' .office-chart') + ')'), 'render the native chart timing target');
  const play = page(5) + ' .office-slide-play[aria-label="播放媒体"]';
  await until(() => evaluate('Boolean(' + ui(play) + ')'), 'render the video-backed native timing target');
  await mouseClick(play);
  try {
    await until(() => evaluate(ui(player) + '?.currentTime > 0.12'), 'play authored local video');
  } catch (cause) {
    const state = await evaluate(`(() => {
      const video = ${ui(player)};
      return video ? { ready: video.readyState, duration: video.duration, paused: video.paused,
        mediaError: video.error?.code, detail: video.error?.message } : { attached: false };
    })()`);
    throw new Error('PPTX embedded video state: ' + JSON.stringify(state), { cause });
  }
  await shot('checklist-pptx-48-native-art-and-video');
  await edit();
  await selectInEditor(5);
  await timeline();
  const sourceRows = await captureRows(readRows(parse(original)), 'source');
  await query('p:to');
  await types('p:to', ['CT_TLPoint', 'CT_TLAnimVariant', 'a:CT_Color']);
  await shot('checklist-pptx-48-identical-qname-different-context');
  await query('CT_TLTimeNodeExclusive');
  await types('p:excl', ['CT_TLTimeNodeExclusive']);
  await close();
  const sourceByPart = await captureGallery(original, 'source', sourceRows);
  await selectInEditor(5);
  await hit('open Transitions ribbon', tab('切换'));
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  await hit('edit the slide timing through the ordinary ribbon', control('效果和计时'));
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const values = ['slow', '1250', 'no', '1850'];
    [...form.querySelectorAll('select,input')].forEach((field, index) => { field.value = values[index] });
    form.requestSubmit();
  })()`);
  await waitForForm();
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  const changed = new TextDecoder().decode(saved[timingPart]);
  const timingNode = pkg => parse(pkg).find(node => node.kind === 'CT_SlideTiming');
  assert.ok(timingNode(original));
  assert.deepEqual(timingNode(saved), timingNode(original));
  assert.match(changed, /advClick="0"[^>]*advTm="1850"[^>]*:dur="1250"/u);
  for (const [part, bytes] of Object.entries(original)) if (part !== timingPart) assert.deepEqual(saved[part], bytes, part);

  await reopenSavedOffice(name, canvas);
  if (!await evaluate('Boolean(' + ui(picker) + ')')) {
    await hit('restore single slide display', '.document-reading-controls button[aria-label="单页查看"]');
  }
  await selectInReader(5);
  await contains(page(5), 'Breakwater cue · blinds');
  await edit();
  await selectInEditor(5);
  await timeline();
  const reopenedRows = await captureRows(readRows(parse(saved)), 'reopened');
  await query('p:to');
  await types('p:to', ['CT_TLPoint', 'CT_TLAnimVariant', 'a:CT_Color']);
  await query('CT_OrientationTransition');
  await types('p:blinds', ['CT_OrientationTransition']);
  await query('CT_SlideTransition');
  await contains(dialog, '1850');
  await shot('checklist-pptx-48-reopened-timing-structure');
  await close();
  const reopenedByPart = await captureGallery(saved, 'reopened', reopenedRows);
  const witnesses = expectedWitnesses.map(witness => {
    const before = sourceByPart[witness.part].find(row => row.path === witness.path);
    const after = reopenedByPart[witness.part].find(row => row.path === witness.path);
    assert.ok(before && after, witness.item + ' appears in the actual desktop inspector before and after reopening');
    assert.equal(before.type, witness.nativeType, witness.item);
    assert.equal(before.name, witness.name, witness.item);
    assert.deepEqual(after, before, witness.item);
    return { ...witness, observed: before };
  });
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-48-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-48-rendered-timing-rows.json'),
      JSON.stringify({ part: timingPart, sourceRows, reopenedRows }, null, 2) + '\n');
    writeFileSync(join(savedChecklistSamples, 'pptx-48-timing-clause-witnesses.json'),
      JSON.stringify({ sourceByPart, reopenedByPart, witnesses }, null, 2) + '\n');
  }
  for (const witness of witnesses) passed(witness.item);
  await toggleMax(false);
  console.log('PPTX timing rendered all 25 slides and compared ' + sourceRows.length
    + ' actual timing inspector rows with the independent native decoder both before and after cold reopen.');
}
