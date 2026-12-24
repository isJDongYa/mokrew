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
import { createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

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
export async function checkPptxTransitionCuesDesktop(context) {
  const { activeDocument, call, evaluate, host, hit, mouseClick, openOffice, passed, project, reopenSavedOffice,
    resize, savedChecklistSamples, saveDocument, ui, until, shot } = context;
  const ribbon = '.document-ribbon:not([hidden]) ';
  const menu = ribbon+'button[aria-label="切换声音"]';
  const panel = '.office-slide-cues';
  const action = label => panel+' button[aria-label="'+label+'"]';
  const audio = panel+' audio';
  const page = '.document-body .slide-surface[data-document-page="1"]';
  const options = ['爆炸','抽气','锤打','打字机','单击','电压','风铃','风声','鼓声','鼓掌','激光','疾驰','箭头','收款机','推动','微风','硬币','炸弹','照相机'];
  const read = async (page=2) => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),
    view:'pptx-agent-ast',selector:{ scope:'timing',page,detail:true }})).content.pptx.transition;
  const state = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const open = async label => {
    await mouseClick(menu);
    await hit(label,'[role=menuitem][aria-label="'+label+'"]');
  };
  const edit = async () => {
    await hit('enter editing','.document-mode[aria-label="编辑"]');
    await hit('second slide','.office-nav [data-slide-number="2"]');
    await hit('Transitions',ribbon+'[role=tab][aria-label="切换"]');
  };
  const quick = label => hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
  const title = label => until(()=>evaluate(ui(menu)+'?.title==='+JSON.stringify(label)), 'sound title '+label);
  const equal = async expected => JSON.stringify(await read())===JSON.stringify(expected);
  const save = async (tag,action,label) => {
    const before = await state(), original = await read(), first = await read(1);
    await action();
    await title(label);
    assert.equal((await state()).cursor,before.cursor+1);
    const current = await read();
    await quick('撤销');
    await until(()=>equal(original),tag+' undo');
    await quick('重做');
    await until(()=>equal(current),tag+' redo');
    await saveDocument();
    await reopenSavedOffice(name,page);
    assert.deepEqual(await read(),current);
    assert.deepEqual(await read(1),first);
    await edit();
    await title(label);
    if (savedChecklistSamples) copyFileSync(join(project,name),join(savedChecklistSamples,tag+'.pptx'));
    passed(tag+' title and cold reopen');
    return current;
  };
  await resize(1550,925);
  await openOffice(name,page);
  await edit();
  await title('[无声音]');
  const clean = await state();
  await open('选择 WAV 声音');
  await until(()=>evaluate('Boolean(document.querySelector(".path-picker[open]"))'),'show local picker');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!document.querySelector(".path-picker[open]")'),'cancel local WAV selection');
  assert.equal((await state()).revision,clean.revision);
  await open('预设声音');
  await until(()=>evaluate('Boolean('+ui(audio)+')'),'show local presets');
  const choices = await evaluate('Array.from('+ui(panel)+'.querySelectorAll("[data-sound-preset]"), e=>e.textContent)');
  assert.deepEqual(choices,options);
  const records = [];
  // Keep the exact audition Blob for byte-level comparison without issuing
  // a second request to a local URL (the app's CSP only allows media loading).
  await evaluate(`(() => {
    window.pptxSoundUrl = URL.createObjectURL;
    URL.createObjectURL = function(blob) {
      const url = window.pptxSoundUrl.call(this,blob);
      if (blob.type === 'audio/wav') window.pptxSoundBlob = {url,blob};
      return url;
    };
  })()`);
  for (const label of options) {
    await evaluate(ui(action(label))+'.scrollIntoView({block:"nearest"})');
    await mouseClick(action(label));
    assert.equal(await evaluate(ui(action(label))+'.getAttribute("aria-pressed")'),'true');
    await mouseClick(action('试听'));
    await until(()=>evaluate('!'+ui(audio)+'.paused && '+ui(audio)+'.currentTime>0'),label+' plays');
    const sample = await evaluate(`(async () => {
      const audio=${ui(audio)};
      const {url,blob}=window.pptxSoundBlob;
      if(url!==audio.src) throw new Error('Unexpected source');
      const buffer=await blob.arrayBuffer();
      const hash=Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',buffer)),n=>n.toString(16).padStart(2,'0')).join('');
      return {duration:audio.duration,bytes:buffer.byteLength,hash,scroll:${ui(panel)}.querySelector('.office-slide-cue-list').scrollTop};
    })()`);
    records.push({label,...sample});
    if (label==='照相机') await shot('pptx-transition-last-cue');
    await mouseClick(action('停止试听'));
    assert.equal(await evaluate(ui(audio)+'.paused && !'+ui(audio)+'.hasAttribute("src")'),true);
  }
  await evaluate('URL.createObjectURL = window.pptxSoundUrl; delete window.pptxSoundUrl; delete window.pptxSoundBlob;');
  assert.equal(new Set(records.map(r=>r.hash)).size,options.length);
  assert.ok(records.at(-1).scroll>0);
  await mouseClick(action('取消'));
  await until(()=>evaluate('!'+ui(panel)),'close chooser');
  assert.equal((await state()).revision,clean.revision);
  const t = await save('U-F35',async()=>{
    await open('预设声音');
    await mouseClick(action('风铃'));
    await mouseClick(panel+' input[aria-label="循环播放"]');
    await mouseClick(action('确定'));
  },'循环 · 风铃');
  assert.equal(t.sound.loop,true);
  const archive = unzipSync(readFileSync(join(project,name)));
  const sample = archive[t.sound.resourceId];
  assert.equal(createHash('sha256').update(sample).digest('hex'),records.find(r=>r.label==='风铃').hash);
  await mouseClick(ribbon+'button[aria-label="预览切换"]');
  await until(()=>evaluate('document.querySelector(".office-slide-transition-preview-audio")?.currentTime>0'),'play the actual reopened preview');
  await mouseClick(ribbon+'button[aria-label="停止切换预览"]');
  await until(()=>evaluate('!document.querySelector(".office-slide-transition-preview-audio")'),'stop actual audio');
  const clear = await save('U-F34-clear',()=>open('清除本页声音操作'),'[无声音]');
  assert.ok(!clear.sound && !clear.stopSound);
  const stop = await save('U-F34-stop',()=>open('停止上一段声音'),'停止上一段声音');
  assert.ok(!stop.sound && stop.stopSound);
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'preset-audio.json'),JSON.stringify({records,t,clear,stop},null,2)+'\n');
  await context.toggleMax(false);
}
const relationshipPart = 'ppt/slides/_rels/slide1.xml.rels';
const audioPart = 'ppt/media/harbor-cue.wav';
const unavailable = ['external','missing-relationship'];
const damaged = kind => 'pptx-47-sound-'+kind+'.pptx';

// Fault injection is confined to the fixture copies created before opening the project.
export async function preparePptxMissingSoundCopies(project) {
  const tree = process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree';
  const { createPptxDocumentSession:open } = await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const file = join(project,name), source = readFileSync(file);
  for (const mode of [...unavailable,'missing-part']) {
    const parts = unzipSync(source), rel = Buffer.from(parts[relationshipPart]).toString();
    if (mode==='missing-part') delete parts[audioPart];
    else {
      const next = mode==='external' ? rel.replace('Target="../media/harbor-cue.wav"',
        'TargetMode="External" Target="https://example.invalid/absent.wav"') : rel.replace(/<Relationship Id="rIdHarborCue"[^>]*\/>/u,'');
      assert.notEqual(next,rel);
      parts[relationshipPart]=Buffer.from(next);
    }
    const bytes = zipSync(parts);
    if (mode==='missing-part') {
      const before = Buffer.from(bytes);
      assert.throws(()=>open(damaged(mode),bytes),/relationship target is missing.*harbor-cue\.wav/u);
      assert.deepEqual(Buffer.from(bytes),before);
    } else writeFileSync(join(project,damaged(mode)),bytes);
  }
  assert.deepEqual(readFileSync(file),source);
}

export async function checkPptxUnavailableSoundDesktop(context) {
  const { activeDocument, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    savedChecklistSamples, saveDocument, ui, until, valueOf } = context;
  const page = '.document-body .slide-surface[data-document-page="1"]';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const command = label => ribbon+'button[aria-label="'+label+'"]';
  const quick = label => hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
  const read = async () => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
    selector:{scope:'timing',page:1,detail:true}})).content.pptx.transition;
  const activate = async () => {
    await hit('edit','.document-mode[aria-label="编辑"]');
    await hit('Transitions',ribbon+'[role=tab][aria-label="切换"]');
  };
  const results = [];
  for (const kind of unavailable) {
    const source = damaged(kind), file = join(project,source), before = unzipSync(readFileSync(file));
    await resize(1500,917);
    await openOffice(source,page);
    await activate();
    const current = await read();
    assert.equal(current.sound.unavailable,kind);
    assert.equal(current.sound.resourceId,undefined);
    const label=(kind==='external'?'未加载外部声音':'缺少声音引用')+' · harbor-cue.wav';
    const title = () => until(()=>evaluate(ui(command('切换声音'))+'?.title==='+JSON.stringify(label)),label);
    await title();
    await mouseClick(command('预览切换'));
    assert.equal(await evaluate('document.querySelectorAll(".office-slide-transition-preview-audio").length'),0);
    await mouseClick(command('停止切换预览'));
    await valueOf(ribbon+'input[aria-label="切换时长 (秒)"]','1.42');
    await until(async()=>(await read()).durationMs===1420,'edit timing independently');
    await quick('撤销');
    await until(async()=>(await read()).durationMs===current.durationMs,'undo independent edit');
    await quick('重做');
    await until(async()=>(await read()).durationMs===1420,'redo independent edit');
    await saveDocument();
    await reopenSavedOffice(source,page);
    const updated = await read();
    assert.deepEqual(updated.sound,current.sound);
    assert.equal(updated.durationMs,1420);
    const disk = unzipSync(readFileSync(file));
    for (const part of [relationshipPart,audioPart]) assert.deepEqual(disk[part],before[part]);
    if (savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples,source));
    await activate();
    await title();
    await mouseClick(command('切换声音'));
    await hit('clear unavailable sound','[role=menuitem][aria-label="清除本页声音操作"]');
    await until(async()=>!(await read()).sound,'clear without following the missing target');
    await quick('撤销');
    await title();
    assert.deepEqual((await read()).sound,current.sound);
    await quick('重做');
    await until(async()=>!(await read()).sound,'redo explicit clear');
    await saveDocument();
    await reopenSavedOffice(source,page);
    assert.ok(!(await read()).sound);
    assert.deepEqual(unzipSync(readFileSync(file))[audioPart],before[audioPart]);
    results.push({kind,updated,label,afterClear:await read()});
    if (savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples,'clear-'+source));
    passed('U-F27 U-F36 '+kind+' preserved, disabled playback, explicit clear, undo, redo, reopen');
    await context.toggleMax(false);
  }
  if (savedChecklistSamples) writeFileSync(join(savedChecklistSamples,'missing-audio.json'),JSON.stringify(results,null,2)+'\n');
}
