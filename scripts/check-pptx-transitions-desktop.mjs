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
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-47-transition-directions-and-morph.pptx';
export const pptxTransitionFixtures = [name];
const unmatched = 'pptx-47-without-matching-shapes.pptx';
export function preparePptxMorphFallback(project) {
  const parts=unzipSync(readFileSync(join(project,name)));
  const path='ppt/slides/slide2.xml';
  const original=strFromU8(parts[path]);
  const renamed=original.replace(/(<p:cNvPr\b[^>]*\bname=")/gu,'$1Unmatched ');
  assert.notEqual(renamed,original);
  parts[path]=strToU8(renamed);
  writeFileSync(join(project,unmatched),zipSync(parts));
}

export async function checkPptxTransitionsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed,
    hit, mouseClick, mousePoint, valueOf, toggleMax, resize, project, savedChecklistSamples, waitForForm,
    call, ui, activeDocument, host } = context;
  const surface = page => '.document-body .slide-surface[data-document-page="' + page + '"]';
  const show = '.office-slideshow[open]';
  const stage = show + ' .office-slideshow-stage';
  const ribbon = '.document-ribbon:not([hidden])';
  const tab = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
  const control = (label, tag = 'button') => ribbon + ' ' + tag + '[aria-label=' + JSON.stringify(label) + ']';
  const picker = control('切换效果', 'select');
  const gallery = '.office-slide-transition-gallery';
  const choice = type => gallery + ' button[data-transition-choice=' + JSON.stringify(type) + ']';
  const stopPreview = control('停止切换预览') + ':not(:disabled)';
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const quick = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const direction = control('切换方向', 'select');
  const form = '.form-popover form';
  const file = join(project, name);
  const entry = (parts, path) => new TextDecoder().decode(parts[path]);
  const original = unzipSync(readFileSync(file));
  const edit = () => hit('open the native slide editor', '.document-mode[aria-label="编辑"]');
  const transitions = () => hit('open the Transitions ribbon', tab('切换'));
  const navigate = page => hit('select presentation page ' + page, '.office-nav [data-slide-number="' + page + '"]');
  const fieldValue = selector => evaluate(ui(selector) + '?.value');
  const select = (selector, expected) => until(async () => await fieldValue(selector) === expected, 'show ' + expected + ' in ' + selector);
  const setSelect = async (selector, expected) => {
    await evaluate('window.previousTransitionControl = ' + ui(selector));
    await valueOf(selector, expected);
    await until(() => evaluate('!window.previousTransitionControl.isConnected'), 'the ribbon reloads the edited native property');
    await select(selector, expected);
  };
  const content = (where, label) => until(() => evaluate(ui(where) + '?.textContent.includes(' + JSON.stringify(label) + ')'), 'render ' + label);
  const timing = () => hit('open native slide timing', control('效果和计时'));
  const dismiss = async () => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
    await waitForForm();
  };
  const values = () => evaluate(`Array.from(${ui(form)}.querySelectorAll('select,input'), input => input.value)`);
  const configure = desired => evaluate(`(() => {
    const form = ${ui(form)};
    const fields = Array.from(form.querySelectorAll('select,input'));
    ${JSON.stringify(desired)}.forEach((value, index) => { fields[index].value = value });
    form.requestSubmit();
  })()`);
  const start = async () => {
    await hit('open the Slide show ribbon', tab('放映'));
    await hit('start from the current slide', control('从当前页放映'));
  };
  const stop = () => hit('close the slide show', show + ' button[aria-label="关闭"]');
  const paintSample = async page => {
    const clip = await evaluate(`(() => {
      const box = ${ui(surface(page))}.getBoundingClientRect();
      return { x: Math.round(box.left + box.width / 4), y: Math.round(box.top + box.height / 4), width: 2, height: 2, scale: 1 };
    })()`);
    const { data } = await call('Page.captureScreenshot', { format: 'png', clip });
    const bitmap = await loadImage(Buffer.from(data, 'base64'));
    const canvas = createCanvas(bitmap.width, bitmap.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(bitmap, 0, 0);
    return [...ctx.getImageData(0, 0, 1, 1).data];
  };

  await resize(1536, 944);
  await openOffice(name, surface(1));
  await content(surface(1), 'Breakwater sound cue');
  await edit();
  await transitions();
  await select(picker, 'push');
  await select(direction, 'u');
  await timing();
  assert.deepEqual(await values(), ['med', '750', 'no', '']);
  await dismiss();
  await start();
  await content(stage, 'Breakwater sound cue');
  const lockedPage = await evaluate(ui(stage) + '.dataset.slideId');
  await evaluate(ui(stage) + '.click()');
  assert.equal(await evaluate(ui(stage) + '.dataset.slideId'), lockedPage, 'disabled click advance keeps the slide in the show');
  await stop();

  await transitions();
  const beforeGallery = await status();
  await mouseClick(control('切换图库'));
  await until(() => evaluate(ui(choice('push')) + '?.getAttribute("aria-pressed") === "true"'), 'show the current transition in the visual gallery');
  await until(() => evaluate('getComputedStyle(' + ui(gallery) + ').opacity === "1"'), 'finish the visual gallery entrance');
  const hover = await mousePoint(choice('wipe'));
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...hover });
  const sampleTiming = await until(() => evaluate(`(() => {
    const tile = ${ui(choice('wipe'))};
    const sample = tile?.querySelector('.office-slide-transition-sample');
    const motion = sample?.getAnimations()[0];
    if (!motion) return;
    motion.pause();
    motion.currentTime = 175;
    return { duration: motion.effect.getTiming().duration, clip: motion.effect.getKeyframes()[0].clipPath };
  })()`), 'play an actual wipe in the hovered transition thumbnail');
  assert.equal(sampleTiming.duration, 480);
  assert.match(sampleTiming.clip, /^inset\(/u);
  assert.equal((await status()).revision, beforeGallery.revision);
  await shot('pptx-ui-102-transition-gallery');
  await mouseClick(choice('wipe'));
  await until(() => evaluate('!' + ui(gallery)), 'select the thumbnail and close the gallery');
  await select(picker, 'wipe');
  assert.equal((await status()).cursor, beforeGallery.cursor + 1);
  await setSelect(direction, 'd');
  await timing();
  await configure(['slow', '1250', 'yes', '']);
  await waitForForm();
  await mouseClick(control('预览切换'));
  const preview = await evaluate(`(() => {
    const surface = ${ui(surface(1))};
    const effect = surface.getAnimations()[0];
    if (!effect) return null;
    effect.pause();
    effect.currentTime = 850;
    window.editorTransitionForTest = { surface, effect, audio: surface.querySelector('audio') };
    return { duration: effect.effect.getTiming().duration, frames: effect.effect.getKeyframes() };
  })()`);
  assert.equal(preview?.duration, 1250);
  assert.match(preview.frames[0].clipPath, /^inset\(0(?:px)? 0(?:px)? 100%(?: 0(?:px)?)?\)$/u);
  const previewSource = await until(() => evaluate(`(() => {
    const audio = window.editorTransitionForTest.audio;
    return audio?.currentTime > .02 && audio.currentSrc;
  })()`), 'the authored transition audio plays with the editor preview');
  assert.ok(previewSource.startsWith('blob:'));
  await shot('checklist-pptx-47-wipe-preview');
  await mouseClick(stopPreview);
  const releasedPreview = () => until(() => evaluate(`(() => {
    const { surface, effect, audio } = window.editorTransitionForTest;
    return effect.playState === 'idle' && !surface.hasAttribute('data-slide-editor-preview')
      && !surface.getAnimations({subtree: true}).length && !surface.querySelector('[data-slide-transition-outgoing]')
      && audio.paused && !audio.isConnected && !audio.hasAttribute('src');
  })()`), 'release the transition effect and its audio resource');
  await releasedPreview();
  await mouseClick(control('预览切换'));
  await until(() => evaluate(`(() => {
    const surface = ${ui(surface(1))};
    const effect = surface.getAnimations()[0];
    const audio = surface.querySelector('audio');
    if (!effect || !audio) return false;
    effect.pause();
    window.editorTransitionForTest = { surface, effect, audio };
    return true;
  })()`), 'start a separate temporary preview before changing page');
  await navigate(2);
  await releasedPreview();
  await select(picker, 'push');
  await navigate(1);
  await select(picker, 'wipe');
  await timing();
  await configure(['slow', '1250', 'yes', '1600']);
  await waitForForm();

  await navigate(2);
  await select(picker, 'push');
  await hit('open selected-slide transition application', control('应用到指定页'));
  const targets = await evaluate(`Array.from(${ui(form + ' select')}.options, option => [option.text, option.value])`);
  assert.deepEqual(targets.map(([label]) => label), ['所有其他幻灯片（3 页）', '第 1 页', '第 3 页', '第 4 页']);
  const fourth = targets.find(([label]) => label === '第 4 页');
  assert.ok(fourth);
  await configure([fourth[1]]);
  await waitForForm();
  await navigate(4);
  await select(picker, 'push');
  await select(direction, 'l');
  await navigate(3);
  await select(picker, 'morph');
  await timing();
  await configure(['slow', '1050', 'no', '']);
  await waitForForm();
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  assert.deepEqual(saved['ppt/media/harbor-cue.wav'], original['ppt/media/harbor-cue.wav']);
  assert.match(entry(saved, 'ppt/slides/slide1.xml'),
    /<p:transition(?=[^>]*advClick="1")(?=[^>]*advTm="1600")(?=[^>]*:dur="1250")[^>]*><p:wipe dir="d"/u);
  assert.match(entry(saved, 'ppt/slides/slide1.xml'), /<p:snd r:embed="rIdHarborCue" name="harbor-cue.wav"/u);
  assert.deepEqual(saved['ppt/slides/slide2.xml'], original['ppt/slides/slide2.xml']);
  assert.match(entry(saved, 'ppt/slides/slide3.xml'), /<mc:Choice Requires="p159">[\s\S]+?<p159:morph option="byWord"\s*\/>[\s\S]+?<mc:Fallback>[\s\S]+?<p:fade thruBlk="1"/u);
  assert.match(entry(saved, 'ppt/slides/slide4.xml'), /advTm="3500"[^>]*><p:push dir="l"/u);

  await reopenSavedOffice(name, surface(1));
  await content(surface(1), 'Breakwater sound cue');
  await edit();
  await navigate(1);
  await transitions();
  await select(picker, 'wipe');
  await select(direction, 'd');
  await timing();
  assert.deepEqual(await values(), ['slow', '1250', 'yes', '1600']);
  await shot('checklist-pptx-47-reopened-timing');
  await dismiss();
  await start();
  await content(stage, 'Breakwater sound cue');
  await content(stage, 'Push transition');
  await content(stage, 'Mooring plan morph');
  await stop();
  await navigate(3);
  await transitions();
  await select(picker, 'morph');
  await content(surface(3), 'Mooring plan morph');
  await shot('checklist-pptx-47-reopened-morph');
  const textPreview = await evaluate(`(() => {
    ${ui(control('预览切换'))}.click();
    const panel=${ui(surface(3))};
    const animation=panel.getAnimations()[0];
    return { duration:animation?.effect.getTiming().duration, mode:panel.dataset.transitionPlayback,
      tokens:panel.querySelectorAll('[data-morph-token]').length };
  })()`);
  assert.equal(textPreview.duration,1050);
  assert.equal(textPreview.mode,'word');
  assert.ok(textPreview.tokens>0);
  await hit('stop the by-word preview', stopPreview);
  await until(()=>evaluate('!'+ui(surface(3)+' [data-morph-token]')),'restore original words');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-47-desktop-reopened.pptx'));
  }
  await navigate(1);
  await select(picker, 'wipe');
  const toCompare = async () => (await deck()).map(slide => {
    const t = slide.transition;
    return [t?.type, t?.direction, t?.durationMs, t?.advanceOnClick, t?.advanceAfterMs, t?.sound?.name];
  });
  const beforeApplyAll = await toCompare();
  const allWipes = beforeApplyAll.map(() => beforeApplyAll[0]);
  const beforeBatch = await status();
  await hit('apply the current effect to the displayed page range', control('应用到指定页'));
  const beforeSubmission = await values();
  assert.deepEqual(beforeSubmission, ['*']);
  await shot('pptx-ui-102-transition-apply-all');
  await configure(['*']);
  await waitForForm();
  assert.deepEqual(await toCompare(), allWipes);
  assert.equal((await status()).cursor, beforeBatch.cursor + 1);
  await hit('undo the entire other-slide range', quick('撤销'));
  await until(async () => (await status()).cursor === beforeBatch.cursor, 'undo every copied transition in one action');
  assert.deepEqual(await toCompare(), beforeApplyAll);
  await hit('redo the entire other-slide range', quick('重做'));
  await until(async () => (await status()).cursor === beforeBatch.cursor + 1, 'redo every transition in one action');
  assert.deepEqual(await toCompare(), allWipes);
  await saveDocument();
  await reopenSavedOffice(name, surface(1));
  assert.deepEqual(await toCompare(), allWipes);
  await edit();
  await navigate(2);
  await hit('open the Slide show ribbon', tab('放映'));
  await mouseClick(control('从当前页放映'));
  await content(stage, 'Push transition');
  const stageEffectDuration = await until(() => evaluate(`(() => {
    const surface = ${ui(stage + ' .slide-surface')};
    const animation = surface?.getAnimations().find(candidate => candidate.effect.getKeyframes()[0].clipPath);
    if (!animation) return;
    window.showTransitionForTest = { surface, animation, audio: ${ui(show + ' audio.office-slideshow-transition-audio')} };
    return animation.effect.getTiming().duration;
  })()`), 'measure the newly copied effect on the actual show stage');
  assert.equal(stageEffectDuration, 1250);
  await mouseClick(show + ' button[aria-label="下一页"]');
  await content(stage, 'Mooring plan morph');
  assert.equal(await evaluate('window.showTransitionForTest.animation.playState'), 'idle');
  await until(() => evaluate(`!${ui(stage)}?.querySelector('.office-slide-transition-layer,[data-transition-playback]') &&
    !window.showTransitionForTest.surface.isConnected`), 'remove the interrupted transition surface and the outgoing layer');
  await stop();
  await until(() => evaluate('window.showTransitionForTest.audio.paused && !window.showTransitionForTest.audio.hasAttribute("src")'),
    'release the active show audio on close');
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-47-transition-all-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'transition-ui-evidence.json'), JSON.stringify({
      targets, beforeApplyAll, afterApplyAll: allWipes, sampleTiming, stageEffectDuration, textPreview,
    }, null, 2) + '\n');
  }
  await toggleMax(false);
  await openOffice(unmatched, surface(1));
  if (!await evaluate('Boolean('+ui(ribbon)+')')) await edit();
  await navigate(3);
  await transitions();
  await select(picker,'morph');
  await content(surface(3),'Mooring plan morph');
  const beforeFallback = await paintSample(3);
  assert.ok(beforeFallback.slice(0, 3).some(channel => channel > 64));
  const fallbackDuration = await evaluate(`(() => {
    ${ui(control('预览切换'))}.click();
    const animation = ${ui(surface(3))}.getAnimations()[0];
    if (!animation) return null;
    const duration = animation.effect.getTiming().duration;
    animation.pause();
    animation.currentTime = duration / 2;
    return duration;
  })()`);
  assert.equal(fallbackDuration, 1000, 'the authored fallback uses its own slow duration');
  await until(async () => (await paintSample(3)).slice(0, 3).every(channel => channel <= 4),
    'the actual rendered Morph fallback fades through black');
  await shot('checklist-pptx-47-reopened-morph-fallback-black');
  await evaluate(ui(surface(3)) + '.getAnimations().forEach(animation => animation.finish())');
  await until(async () => (await paintSample(3)).every((channel, index) => channel === beforeFallback[index]),
    'the transition returns to the same rendered slide');
  await toggleMax(false);
  passed('By-word morph on matched drawings and authored black fade on unpaired drawings');
  passed('PPTX-P200', 'PPTX-P201', 'PPTX-P202', 'PPTX-P203', 'PPTX-P204', 'PPTX-P205',
    'PPTX-E270', 'PPTX-E271', 'PPTX-E272', 'PPTX-E274', 'PPTX-E275', 'PPTX-E276', 'PPTX-E277');
}
export const pptxPresetFixtures = ['pptx-01-operations-briefing.pptx'];
const presets = ['none','morph','fade','cut','wipe','wedge','dissolve','newsflash','wheel','blinds','comb','pull',
  'split','randomBar','checker','push','cover','prism','box','airplane','doors','peelOff','random'];
const durations = [1500,2000,700,100,1000,1000,1200,750,1000,1600,1000,750,1500,1000,2500,1000,1000,1200,1600,1250,1400,2000,1500];

export async function checkPptxTransitionPresetsDesktop(context) {
  const { activeDocument, call, evaluate, host, hit, mouseClick, openOffice, passed, project, reopenSavedOffice,
    resize, savedChecklistSamples, saveDocument, shot, ui, until, valueOf } = context;
  const [file] = pptxPresetFixtures;
  const ribbon = '.document-ribbon:not([hidden]) ';
  const btn = label => ribbon+'button[aria-label="'+label+'"]';
  const select = label => ribbon+'select[aria-label="'+label+'"]';
  const timing = ribbon+'input[aria-label="切换时长 (秒)"]';
  const gallery = '.office-slide-transition-gallery';
  const card = type => gallery+' [data-transition-choice="'+type+'"]';
  const paper = '.document-body .slide-surface[data-document-page="2"]';
  const nav = '.office-nav [data-slide-number="2"]';
  const status = async () => host.runtime.dispatch('document.status', {id:await activeDocument()});
  const read = async () => (await host.runtime.dispatch('document.preview',{ id:await activeDocument(),
    view:'pptx-agent-ast',selector:{ scope:'timing',page:2,detail:true } })).content.pptx;
  const quick = label => hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
  const samples = [];
  const edit = async () => {
    await hit('edit presentation','.document-mode[aria-label="编辑"]');
    await hit('use page 2',nav);
    await hit('Transitions tab',ribbon+'[role=tab][aria-label="切换"]');
    await until(()=>evaluate(ui(nav)+'?.getAttribute("aria-current")==="page" && Boolean('+ui(btn('切换图库'))+')'),'page and gallery button are current');
    await evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
  };
  const waitForPaint = async () => {
    const {revision} = await status();
    await until(() => evaluate(ui(paper)+'?.dataset.documentRevision === '+JSON.stringify(String(revision))),'page 2 revision '+revision);
  };
  async function checkPreview(tag, effect) {
    const play = btn('预览切换'), stop = btn('停止切换预览');
    assert.equal(await evaluate(ui(play)+'.disabled'),effect.type==='none');
    if (effect.type==='none') return { disabled:true };
    await mouseClick(play);
    const instant = effect.type==='cut' && !effect.throughBlack;
    const readFrames = () => evaluate(`(() => {
      const root=${ui(paper)}, layer = document.querySelector('[data-slide-transition-outgoing]');
      const target = ${effect.type==='pull'} ? layer : root;
      const anim=target?.getAnimations().find(a=>a.effect.getTiming().duration===${effect.durationMs});
      if (!anim) return;
      anim.pause();
      anim.currentTime=${effect.durationMs}/2;
      const exiting=layer?.getAnimations().find(a=>a.effect.getTiming().duration===${effect.durationMs});
      if (exiting) { exiting.pause(); exiting.currentTime=${effect.durationMs}/2 }
      const frames = anim.effect.getKeyframes();
      const css = getComputedStyle(target);
      return { mode:root.dataset.transitionPlayback, outgoing:layer?.querySelector('.slide-surface')?.dataset.slideId,
        exitFrames:exiting?.effect.getKeyframes().length, tokens:[...root.querySelectorAll('[data-morph-token]')].filter(t=>t.getAnimations().length).length,
        frames:frames.length, first:frames[0],last:frames.at(-1),
        midpoint:[css.transform,css.translate,css.clipPath,css.opacity,css.filter,css.scale,css.maskImage] };
    })()`);
    if (instant) { assert.ok(!await readFrames()); return {instant}; }
    const frames = await until(readFrames,tag+' render the transition in the page canvas');
    assert.ok(frames.frames>=2);
    assert.equal(frames.outgoing,'256',tag+' previous page');
    if (['push','prism'].includes(effect.type)) assert.ok(frames.exitFrames>=2);
    if (effect.type==='morph' && effect.morphOption!=='byObject') {
      assert.equal(frames.mode,effect.morphOption==='byChar' ? 'character' : 'word');
      assert.ok(frames.tokens>0,tag+' animates matched inline text');
    }
    await shot('pptx-transition-'+tag);
    await mouseClick(stop);
    await until(() => evaluate(ui(stop)+'?.disabled && !'+ui(paper)+'.dataset.transitionPlayback'),tag+' stop preview');
    assert.equal(await evaluate(ui(paper)+'.querySelectorAll("[data-morph-token]").length'),0);
    return frames;
  }
  const change = async (tag,preset,action,expected) => {
    const before = (await read()).transition, start = await status();
    await action();
    await until(async () => (await status()).cursor===start.cursor+1,tag+' one change').catch(async cause => {
      throw new Error(tag+' '+JSON.stringify([await read(),await evaluate(ui('#notice')+'?.textContent')]),{cause});
    });
    await waitForPaint();
    const current = await read();
    const effect = current.transition;
    assert.equal(current.transitionPlayback.writable,true);
    for (const [k,v] of Object.entries(expected)) assert.equal(effect[k],v,tag+' '+k);
    assert.equal(await evaluate(ui(select('切换效果'))+'.value'),preset,tag);
    assert.equal(Number(await evaluate(ui(timing)+'.value'))*1000,effect.durationMs,tag+' clock');
    const options = await evaluate(`Array.from(document.querySelectorAll('${ribbon}select'),c=> [c.getAttribute('aria-label'),c.value,Array.from(c.options,o=>o.value)])`);
    if (['none','dissolve','newsflash','random'].includes(preset)) {
      assert.equal(await evaluate(ui(btn('效果选项'))+'?.disabled'),true);
      assert.equal(options.some(([label]) => ['切换方向','辐条数','分割方向','形状效果','黑场切换','平滑匹配方式'].includes(label)),false);
    }
    assert.equal(await evaluate('Boolean('+ui(nav+' [data-slide-thumbnail-status="transition"]')+')'),effect.type!=='none',tag+' thumbnail');
    const preview = await checkPreview(tag,effect);
    assert.equal((await status()).revision,start.revision+1);
    await quick('撤销');
    await until(async () => (await status()).cursor===start.cursor,tag+' undo');
    assert.deepEqual((await read()).transition,before);
    await waitForPaint();
    await quick('重做');
    await until(async () => (await status()).cursor===start.cursor+1,tag+' redo');
    assert.deepEqual((await read()).transition,effect);
    await waitForPaint();
    await saveDocument();
    await reopenSavedOffice(file,'.document-body .slide-surface');
    const cold = await read();
    assert.deepEqual(cold.transition,effect,tag+' after cold reopen');
    assert.deepEqual(cold.transitionFallback,current.transitionFallback);
    samples.push({tag,effect,options,preview,fallback:cold.transitionFallback});
    if (savedChecklistSamples) {
      copyFileSync(join(project,file),join(savedChecklistSamples,tag+'.pptx'));
      writeFileSync(join(savedChecklistSamples,'transition-presets.json'), JSON.stringify(samples,null,2)+'\n');
    }
    passed(tag+' '+preset+' preview undo redo cold');
    await edit();
  };
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await resize(1620,974);
  await openOffice(file,'.document-body .slide-surface');
  await edit();
  for (const index of [...presets.keys()].slice(1).concat(0)) {
    const key = presets[index], tag = 'U-F'+String(index+3).padStart(2,'0');
    const type = key==='box' ? 'prism' : ['peelOff','airplane'].includes(key) ? 'prstTrans' : key;
    const expected = { type, durationMs:durations[index], ...(key==='box' ? {isInverted:true} : type==='prstTrans' ? {preset:key} : {}) };
    await change(tag,key,async () => {
      const last = await evaluate(ui(select('切换效果'))+'.value');
      await mouseClick(btn('切换图库'));
      await until(() => evaluate(ui(card(last))+'?.getAttribute("aria-pressed")==="true"'),'current gallery item '+last);
      const all = await evaluate('Array.from(document.querySelectorAll("'+gallery+' [data-transition-choice]"), el=>el.dataset.transitionChoice)');
      assert.deepEqual(all,presets);
      await until(() => evaluate('getComputedStyle('+ui(gallery)+').opacity==="1"'),'gallery visible').catch(async cause => {
        throw new Error(tag+' '+JSON.stringify(await evaluate('['+ui(gallery)+'?.isConnected,document.hasFocus(),document.activeElement?.className]')),{cause});
      });
      if (index===1) {
        const rows=await evaluate(`[...document.querySelectorAll('${gallery} [data-transition-choice]')].reduce((groups,c)=>{
          const y=c.offsetTop; groups[y]=(groups[y]??0)+1; return groups;
        },{})`);
        assert.deepEqual(Object.values(rows),[10,10,3]);
        const fill=type=>evaluate('getComputedStyle('+ui(card(type))+').backgroundColor');
        assert.notEqual(await fill(last),await fill('blinds'));
        await shot('pptx-transition-gallery-23');
      }
      await evaluate(ui(card(key))+'.scrollIntoView({block:"nearest"})');
      await mouseClick(card(key));
    },expected);
    const directions = {
      wipe:['d','r','u','ld','lu','rd','ru','l'], pull:['d','r','u','ld','lu','rd','ru','l'],
      cover:['l','r','u','ld','lu','rd','ru','d'], push:['l','r','d','u'], prism:['u','r','d','l'], box:['u','r','d','l'],
      doors:['horz','vert'], randomBar:['horz','vert'], blinds:['vert','horz'], checker:['vert','horz'], comb:['vert','horz'],
    };
    const variants = {
      ...Object.fromEntries(Object.entries(directions).map(([type,values])=>[type,values.map(value=>['切换方向',value,
        {direction:value,...(type==='wipe' ? {type:value.length===1?'wipe':'strips'} : {})}])])),
      morph:['byWord','byChar','byObject'].map(morphOption=>['平滑匹配方式',morphOption,{morphOption}]),
      fade:[['黑场切换','black',{throughBlack:true}]], cut:[['黑场切换','black',{throughBlack:true}]],
      wedge:['zoom-out','zoom-in','circle','diamond','plus','wedge'].map(value=>['形状效果',value,
        value.startsWith('zoom') ? { type:'zoom',direction:value.slice(5),durationMs:1200 } : {type:value,durationMs:1000}]),
      wheel:[4,3,2,1,8].map(spokes=>['辐条数',String(spokes),{spokes}]),
      airplane:[['切换方向','reverse',{invX:true}]], peelOff:[['切换方向','reverse',{invX:true}]],
      split:[['切换方向','out',{orientation:'vert',direction:'out'}],['分割方向','horz',{orientation:'horz',direction:'out'}],
        ['切换方向','in',{orientation:'horz',direction:'in'}]],
    };
    for (const [label,option,fields] of variants[key] ?? []) {
      const suffix = label==='分割方向' ? 'axis-'+option : option;
      await change(tag+'-'+suffix,key,()=>valueOf(select(label),option),fields);
    }
  }
  await context.toggleMax(false);
}
export async function checkPptxTransitionClockDesktop(context) {
  const { activeDocument, call, evaluate, host, hit, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, savedChecklistSamples, saveDocument, ui, until, valueOf } = context;
  const ribbon = '.document-ribbon:not([hidden]) ';
  const tool = (label,tag='button') => ribbon + tag + '[aria-label="'+label+'"]';
  const clock = tool('切换时长 (秒)','input');
  const delay = tool('间隔 (秒)','input');
  const automatic = tool('自动换页','input');
  const manual = tool('单击换页','input');
  const paper = '.document-body .slide-surface[data-document-page="1"]';
  const tab = label => hit(label,tool(label,'[role=tab]'));
  const status = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read = async () => {
    const id = await activeDocument();
    const { slides } = (await host.runtime.dispatch('document.preview',{id})).content.presentation;
    return Promise.all(slides.map(async (_,i) => (await host.runtime.dispatch('document.preview',{id,
      view:'pptx-agent-ast',selector:{ scope:'timing',page:i+1,detail:true } })).content.pptx.transition));
  };
  const edit = async () => {
    await hit('enable edit','.document-mode[aria-label="编辑"]');
    await hit('first slide','.office-nav [data-slide-number="1"]');
    await tab('切换');
  };
  const quick = label => hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
  const property = (selector,key='value') => evaluate(ui(selector)+'?.'+key);
  const wait = async (cursor,tag) => until(async () => {
    const state = await status();
    return state.cursor===cursor && await evaluate(ui(paper)+'?.dataset.documentRevision === '+JSON.stringify(String(state.revision)));
  },tag);
  const checks = [];
  const step = async (tag,action,verify) => {
    const original = await read(), before = await status();
    await action();
    await wait(before.cursor+1,tag+' single transaction').catch(async cause => {
      throw new Error(JSON.stringify([tag,await read(),await evaluate(ui('#notice')+'?.textContent'),await property(clock)]),{cause});
    });
    const actual = await read();
    verify(actual[0],actual);
    if (tag!=='U-F30') assert.deepEqual(actual.slice(1),original.slice(1),tag+' untouched neighbors');
    await quick('撤销');
    await wait(before.cursor,tag+' undo');
    assert.deepEqual(await read(),original);
    await quick('重做');
    await wait(before.cursor+1,tag+' redo');
    assert.deepEqual(await read(),actual);
    checks.push({tag,actual, duration:await property(clock),after:await property(delay),
      automatic:await property(automatic,'checked'),manual:await property(manual,'checked')});
    passed(tag+' single history step, undo and redo');
  };
  const reopen = async tag => {
    const expected = await read();
    await saveDocument();
    await reopenSavedOffice(name,paper);
    assert.deepEqual(await read(),expected,tag+' persisted projections on all four pages');
    if (savedChecklistSamples) {
      copyFileSync(join(project,name),join(savedChecklistSamples,tag+'.pptx'));
      writeFileSync(join(savedChecklistSamples,'clock-checks.json'),JSON.stringify(checks,null,2)+'\n');
    }
    await edit();
    passed(tag+' saved, closed and reopened');
  };
  const type = async (selector,text) => {
    await mouseClick(selector);
    await evaluate(ui(selector)+'.select()');
    await call('Input.insertText',{text});
    await evaluate(ui(selector)+'.blur()');
  };
  const click = label => () => mouseClick(tool(label));
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await resize(1630,982);
  await openOffice(name,paper);
  await edit();
  await step('U-F26-wipe',()=>valueOf(tool('切换效果','select'),'wipe'), t => assert.equal(t.durationMs,1000));
  await step('U-F26-down',click('减少 切换时长'),t=>assert.equal(t.durationMs,750));
  await reopen('U-F26-down');
  await step('U-F26-repeat',async () => {
    const p = await mousePoint(tool('增加 切换时长'));
    const send = down => call('Input.dispatchMouseEvent',{type:down?'mousePressed':'mouseReleased',...p,
      button:'left',buttons:down?1:0,clickCount:1});
    await send(true);
    try { await until(async () => Number(await property(clock))>=1.5,'sustained pointer steps') }
    finally { await send(false) }
  },t=>assert.ok(t.durationMs>=1500 && t.durationMs%250===0));
  await reopen('U-F26-held');
  await step('U-F26-typing',()=>type(clock,'1.37'),t=>assert.equal(t.durationMs,1370));
  await reopen('U-F26-typed');
  const clean = await status();
  for (const bad of ['-1','1.237']) {
    await type(clock,bad);
    assert.equal(await property(clock),'1.37');
    assert.equal((await status()).revision,clean.revision);
  }
  await step('U-F28-hand',()=>mouseClick(manual),t=>assert.equal(t.advanceOnClick,true));
  await step('U-F28-auto',()=>mouseClick(manual),t=>{
    assert.equal(t.advanceOnClick,false); assert.equal(t.advanceAfterMs,0);
  });
  await step('U-F33-up',click('增加 间隔'),t=>{assert.equal(t.advanceAfterMs,1000);assert.equal(t.durationMs,1370)});
  await step('U-F28-both',()=>mouseClick(manual),t=>{
    assert.equal(t.advanceOnClick,true); assert.equal(t.advanceAfterMs,1000);
  });
  await step('U-F33-inactive',()=>mouseClick(automatic),t=>{
    assert.equal(t.advanceOnClick,true); assert.equal(t.advanceAfterMs,undefined);
  });
  assert.equal(await property(delay,'disabled'),true);
  assert.equal(await property(delay),'1.00');
  await step('U-F33-return',()=>mouseClick(automatic),t=>assert.equal(t.advanceAfterMs,1000));
  await step('U-F28-only-auto',()=>mouseClick(manual),t=>{
    assert.equal(t.advanceAfterMs,1000); assert.equal(t.advanceOnClick,false);
  });
  await reopen('U-F28-F33');
  const preview = tool('预览切换'), stop = tool('停止切换预览');
  const start = async () => {
    await mouseClick(preview);
    await until(() => evaluate(ui(paper)+'.getAnimations().some(a=>a.effect.getTiming().duration===1370)'),'preview current page');
  };
  const before = await status();
  await start();
  await mouseClick(stop);
  await until(() => evaluate('!'+ui(paper)+'.dataset.transitionPlayback'),'stop preview');
  await start();
  await hit('switch while playing','.office-nav [data-slide-number="2"]');
  await until(() => evaluate('!document.querySelector(".document-body [data-transition-playback]")'),'cancel prior preview on navigation');
  await hit('return to page one','.office-nav [data-slide-number="1"]');
  assert.equal((await status()).revision,before.revision);
  passed('U-F29 replay, interruption and selection');
  await tab('放映');
  await mouseClick(tool('从当前页放映'));
  const show = '.office-slideshow[open]';
  const stage = show + ' .office-slideshow-stage';
  const contains = text => evaluate(ui(stage)+'?.textContent.includes('+JSON.stringify(text)+')');
  await until(()=>contains('Breakwater sound cue'),'start on slide 1');
  const begin = Date.now();
  await evaluate(ui(stage)+'.click()');
  assert.equal(await contains('Breakwater sound cue'),true);
  await until(()=>contains('Push transition'),'automatically advance to slide 2');
  checks.push({tag:'U-F28-clock',elapsedMs:Date.now()-begin});
  await mouseClick(show+' button[aria-label="关闭"]');
  await hit('use original slide','.office-nav [data-slide-number="1"]');
  await tab('切换');
  await step('U-F30',click('应用到全部'),(first,all)=>{
    assert.ok(first.sound?.resourceId);
    assert.equal(all.length,4);
    for (const t of all) {
      assert.equal(t.sound.resourceId,first.sound.resourceId);
      for (const field of ['durationMs','direction','type','advanceOnClick','advanceAfterMs']) assert.equal(t[field],first[field]);
    }
  });
  await reopen('U-F30');
  await context.toggleMax(false);
}
