import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-47-transition-directions-and-morph.pptx';
const wave = 'pptx-53-harbor-cue.wav';
export const pptxTransitionSoundFixtures = [name, wave];

export async function checkPptxTransitionSoundDesktop(context) {
  const { openOffice, saveDocument, reopenSavedOffice, evaluate, until, hit, mouseClick, resize, passed,
    ui, shot, toggleMax, project, savedChecklistSamples, activeDocument, host } = context;
  const ribbon = '.document-ribbon:not([hidden])';
  const page = '.document-body .slide-surface[data-document-page="1"]';
  const activeTab = title => ribbon + ' [role=tab][aria-label=' + JSON.stringify(title) + ']';
  const sound = ribbon + ' button[aria-label="切换声音"]';
  const show = '.office-slideshow[open]';
  const canvas = show + ' .office-slideshow-stage';
  const audio = show + ' audio.office-slideshow-transition-audio';
  const next = show + ' button[aria-label="下一页"]';
  const path = join(project, name);
  const bytes = unzipSync(readFileSync(path));
  const status = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides;
  const slide = async index => {
    const row = '.office-nav [data-slide-number="' + index + '"]';
    const waitForRibbon = await evaluate(`(() => {
      window.previousTransitionSoundControl = ${ui(sound)};
      return Boolean(window.previousTransitionSoundControl && ${ui(row)}?.getAttribute('aria-current') !== 'page');
    })()`);
    await hit('select slide ' + index, row);
    await until(() => evaluate(ui(row) + '?.getAttribute("aria-current") === "page"'), 'active editor slide ' + index);
    if (waitForRibbon) await until(() => evaluate('!window.previousTransitionSoundControl.isConnected'), 'replace the sound controls for the selected slide');
  };
  const option = async label => {
    await hit('open transition sound settings', sound);
    await hit(label, '[role=menuitem][aria-label=' + JSON.stringify(label) + ']');
  };
  const contains = text => until(() => evaluate(ui(canvas) + '?.textContent.includes(' + JSON.stringify(text) + ')'), 'show ' + text);
  const edit = () => hit('open editing mode', '.document-mode[aria-label="编辑"]');

  await resize(1490, 920);
  await openOffice(name, page);
  await edit();
  await slide(2);
  await hit('open native transition tools', activeTab('切换'));
  const duration = ribbon + ' input[aria-label="切换时长 (秒)"]';
  const summary = value => until(() => evaluate(ui(sound) + '?.title === ' + JSON.stringify(value)),
    'show sound summary ' + value);
  await summary('[无声音]');
  const originalDuration = await evaluate(ui(duration) + '.value');
  await option('选择循环 WAV 声音');
  const picker = '.path-picker[open]';
  const row = picker + ' .path-picker-row[data-path=' + JSON.stringify(join(project, wave)) + ']';
  await hit('select the WAV from the workspace', row);
  await hit('confirm the WAV file', picker + ' .path-picker-accept:not(:disabled)');
  await until(async () => (await status())[1].transition.sound?.name === wave, 'create an embedded native slide sound');
  await until(() => evaluate('!' + ui(picker)), 'sound picker closes');
  await summary('循环 · ' + wave);
  await slide(4);
  await option('停止上一段声音');
  await summary('停止上一段声音');
  await until(async () => (await status())[3].transition.stopSound === true, 'store the native stop action');
  await saveDocument();
  const saved = unzipSync(readFileSync(path));
  const decode = (parts, key) => new TextDecoder().decode(parts[key]);
  assert.match(decode(saved, 'ppt/slides/slide2.xml'), /<p:stSnd loop="1"><p:snd[^>]+name="pptx-53-harbor-cue\.wav"/u);
  assert.match(decode(saved, 'ppt/slides/slide4.xml'), /<p:endSnd\s*\/>/u);
  assert.deepEqual(saved['ppt/slides/slide1.xml'], bytes['ppt/slides/slide1.xml']);
  assert.deepEqual(saved['ppt/slides/slide3.xml'], bytes['ppt/slides/slide3.xml']);

  await reopenSavedOffice(name, page);
  await edit();
  await slide(1);
  await hit('open Slide show tools', activeTab('放映'));
  await mouseClick(ribbon + ' button[aria-label="从当前页放映"]');
  await contains('Breakwater sound cue');
  await until(() => evaluate(`(() => {
    const media = ${ui(audio)};
    return media?.currentSrc.startsWith('blob:') && !media.loop && media.currentTime > .02;
  })()`), 'play the original single-shot transition cue after cold reopen');
  await hit('go to the new looping transition cue', next);
  await contains('Push transition');
  const playing = await until(() => evaluate(`(() => {
    const media = ${ui(audio)};
    return media?.loop && !media.paused && media.currentTime > .02 && media.currentSrc;
  })()`), 'play the saved transition WAV');
  assert.ok(playing.startsWith('blob:'));
  await hit('advance to a slide without a sound action', next);
  await contains('Mooring plan morph');
  assert.equal(await evaluate(ui(audio) + '.currentSrc'), playing);
  assert.equal(await evaluate(ui(audio) + '.paused'), false);
  await shot('checklist-pptx-53-transition-sound-crosses-pages');
  await hit('advance to the authored stop sound', next);
  await contains('Timing end marker');
  await until(() => evaluate(ui(audio) + '.paused && !' + ui(audio) + '.hasAttribute("src")'), 'stop the looping sound');
  await hit('close the presentation', show + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(path, join(savedChecklistSamples, 'pptx-53-transition-sound-desktop-reopened.pptx'));
  }
  await hit('check saved slide sound', activeTab('切换'));
  await slide(2);
  await summary('循环 · ' + wave);
  assert.equal(await evaluate(ui(duration) + '.value'), originalDuration);
  await option('清除本页声音操作');
  await summary('[无声音]');
  assert.ok(!(await status())[1].transition.sound?.resourceId);
  assert.equal(await evaluate(ui(duration) + '.value'), originalDuration);
  passed('TR-08');
  await toggleMax(false);
  passed('PPTX-P202', 'PPTX-E273', 'PPTX-P226');
}
