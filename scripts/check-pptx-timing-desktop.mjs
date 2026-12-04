import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'pptx-48-timing-contexts-and-transition-gallery.pptx';
export const pptxTimingFixtures = [name];
const effects = ['blinds', 'checker', 'circle', 'comb', 'cover', 'cut', 'diamond', 'dissolve', 'fade', 'newsflash',
  'plus', 'pull', 'push', 'random', 'randomBar', 'split', 'strips', 'wedge', 'wheel', 'wipe', 'zoom'];

export async function checkPptxTimingDesktop(context) {
  const { openOffice, saveDocument, reopenSavedOffice, evaluate, until, hit, valueOf, resize, waitForForm,
    ui, shot, toggleMax, mouseClick, project, savedChecklistSamples, tree } = context;
  const { parseOoxmlXml, findOoxmlElements } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/document/dist/opc/ooxml/xmlAst.js')));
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
  };
  const timeline = async () => {
    await hit('open Animation ribbon', tab('动画'));
    await hit('inspect the selected slide timing', control('查看时间轴'));
    await contains(dialog + ' header', 'ppt/slides/slide5.xml');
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

  await resize(1536, 944);
  await openOffice(name, canvas);
  await hit('read one complete presentation slide at a time', '.document-reading-controls button[aria-label="单页查看"]');
  for (const [index, name] of ['Breakwater sound cue', 'Push transition', 'Mooring plan morph', 'Timing end marker',
    ...effects.map(effect => 'Breakwater cue · ' + effect)].entries()) {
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
  await query('p:to');
  await types('p:to', ['CT_TLPoint', 'CT_TLAnimVariant', 'a:CT_Color']);
  await shot('checklist-pptx-48-identical-qname-different-context');
  await query('CT_TLTimeNodeExclusive');
  await types('p:excl', ['CT_TLTimeNodeExclusive']);
  await close();
  await hit('open Transitions ribbon', tab('切换'));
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
  const part = 'ppt/slides/slide5.xml';
  const changed = new TextDecoder().decode(saved[part]);
  const xml = new TextDecoder().decode(original[part]);
  const timingNode = source => findOoxmlElements(parseOoxmlXml(source, part),
    'http://schemas.openxmlformats.org/presentationml/2006/main', 'timing')[0];
  assert.ok(timingNode(xml));
  assert.deepEqual(timingNode(changed), timingNode(xml));
  assert.match(changed, /advClick="0"[^>]*advTm="1850"[^>]*:dur="1250"/u);
  for (const [name, bytes] of Object.entries(original)) if (name !== part) assert.deepEqual(saved[name], bytes, name);

  await reopenSavedOffice(name, canvas);
  if (!await evaluate('Boolean(' + ui(picker) + ')')) {
    await hit('restore single slide display', '.document-reading-controls button[aria-label="单页查看"]');
  }
  await selectInReader(5);
  await contains(page(5), 'Breakwater cue · blinds');
  await edit();
  await selectInEditor(5);
  await timeline();
  await query('p:to');
  await types('p:to', ['CT_TLPoint', 'CT_TLAnimVariant', 'a:CT_Color']);
  await query('CT_OrientationTransition');
  await types('p:blinds', ['CT_OrientationTransition']);
  await query('CT_SlideTransition');
  await contains(dialog, '1850');
  await shot('checklist-pptx-48-reopened-timing-structure');
  await close();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-48-desktop-reopened.pptx'));
  }
  await toggleMax(false);
  console.log('PPTX timing rendered all 25 slides and reopened the native timing edit and authored structures.');
}
