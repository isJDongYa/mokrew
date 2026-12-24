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
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const model = 'model3d.pptx';
const transitions = 'slide-transition.pptx';
const oracleName = 'slide-transition.oracle.json';
const provenanceName = 'provenance.json';
const prefix = 'vendor-interop/powerpoint/';
export const pptxVendorInteropFixtures = [model, transitions, oracleName, provenanceName].map(file => prefix + file);
const ribbon = '.document-ribbon:not([hidden])';
const slide = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const sha = bytes => createHash('sha256').update(bytes).digest('hex');

export async function checkPptxVendorInteropDesktop(context) {
  const { call, evaluate, hit, host, activeDocument, openOffice, passed, project,
    reopenSavedOffice, resize, savedChecklistSamples, saveDocument, shot, toggleMax, ui, until, valueOf } = context;
  const origin = JSON.parse(readFileSync(join(project, provenanceName),'utf8'));
  const oracle = JSON.parse(readFileSync(join(project, oracleName),'utf8'));
  assert.match(origin.revision, /^[a-f0-9]{40}$/u);
  assert.equal(origin.license,'MIT');
  const before = file => readFileSync(join(project,file));
  const originalTransition = before(transitions);
  const originalModel = before(model);
  assert.equal(sha(originalTransition),origin.sha256[transitions]);
  assert.equal(sha(originalTransition),oracle.sha256);
  assert.equal(sha(originalModel),origin.sha256[model]);
  const read = async (scope, page) => {
    const preview = await host.runtime.dispatch('document.preview', { id: await activeDocument(), view:'pptx-agent-ast', selector:{scope,page} });
    assert.equal(preview.document.astRevision,preview.content.revision);
    return preview.content.pptx;
  };
  const scene = output => {
    const archive = unzipSync(output);
    assert.match(Buffer.from(archive['docProps/app.xml']).toString(), /<Application>Microsoft Office PowerPoint<\/Application>/u);
    return archive;
  };
  const nativeEdit = async () => {
    const status = await host.runtime.dispatch('document.status', { id: await activeDocument() });
    if (status.mode !== 'edit') await hit('show native presentation authoring', '.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui(ribbon) + ')'), 'render the native presentation ribbon');
  };
  const tab = label => hit('show ' + label, ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']');
  const chooseSecond = async () => {
    await hit('select the vendor-authored second slide', '.office-nav [data-slide-number="2"]');
    await until(() => evaluate(ui(slide(2)) + '?.textContent.includes("push down / 1.25s exact / click")'),
      'render the original extension witness label');
  };
  const storage = savedChecklistSamples ?? join(project,'vendor-evidence');
  mkdirSync(storage, { recursive:true });
  const recolor = async page => {
    await tab('设计');
    await valueOf(ribbon + ' input[aria-label="背景颜色"]','#b9d4e3');
    await until(() => evaluate(`getComputedStyle(${ui(slide(page))}).backgroundColor === 'rgb(185, 212, 227)'`),
      'show the real native background edit without replacing embedded extension nodes');
    await saveDocument();
  };
  function comparePackage(source, current, part) {
    const old = scene(source), next = scene(current);
    assert.deepEqual(Object.keys(next).sort(),Object.keys(old).sort());
    assert.deepEqual(Object.keys(old).filter(key => !Buffer.from(old[key]).equals(next[key])),[part]);
    return { old,next };
  }
  async function transitionPreview() {
    await tab('切换');
    const control = ribbon + ' button[aria-label="预览切换"]';
    await until(() => evaluate(`Boolean(${ui(control)})`),'locate the native transition preview control');
    const actual = await evaluate(`(async () => {
      const page = ${ui(slide(2))};
      const rest = page.getBoundingClientRect();
      ${ui(control)}.click();
      const active = page.getAnimations().find(animation => animation.effect?.target === page &&
        animation.effect.getKeyframes().some(frame => typeof frame.translate === 'string'));
      if (!active) return;
      active.pause();
      const frames = active.effect.getKeyframes().map(frame => frame.translate);
      const samples = [];
      for (const time of [0, 525, 1249]) {
        active.currentTime = time;
        await new Promise(requestAnimationFrame);
        const bounds = page.getBoundingClientRect();
        samples.push({time, translate:getComputedStyle(page).translate,
          x:(bounds.left - rest.left) / rest.width, y:(bounds.top - rest.top) / rest.height});
      }
      active.currentTime = 525;
      await new Promise(requestAnimationFrame);
      return {duration:active.effect.getTiming().duration, frames, samples};
    })()`);
    assert.ok(actual, 'native p14 transition animates the actual slide surface');
    assert.equal(actual.duration, 1250);
    assert.match(actual.frames[0], /^0(?:px|%)? -100%$/u);
    const [start, midway, end] = actual.samples;
    assert.ok(actual.samples.every(sample => Math.abs(sample.x) < 0.005), JSON.stringify(actual));
    assert.ok(Math.abs(start.y + 1) < 0.005 && start.y < midway.y && midway.y < end.y &&
      Math.abs(end.y) < 0.005, JSON.stringify(actual));
    return actual;
  }
  const finishTransition = () => evaluate(ui(slide(2)) + '.getAnimations().forEach(animation => animation.finish())');

  await resize(1500,960);
  await openOffice(transitions,slide(1));
  assert.deepEqual([oracle.slides[1].choice.p14dur,oracle.slides[1].fallback.p14dur],['1250',null]);
  await nativeEdit();
  await chooseSecond();
  const timing = await read('timing',2);
  assert.deepEqual(timing.transition,{ type:'push',direction:'d',advanceOnClick:true,durationMs:1250,speed:'slow' });
  assert.deepEqual(timing.transitionFallback,{ type:'push',direction:'d',advanceOnClick:true,speed:'slow' });
  const first = await transitionPreview();
  await shot('checklist-pptx-v516-vendor-p14-live');
  await finishTransition();
  await recolor(2);
  const changedTransition = before(transitions);
  const transitionParts = comparePackage(originalTransition,changedTransition,'ppt/slides/slide2.xml');
  const block = part => Buffer.from(part).toString().match(/<mc:AlternateContent\b[^>]*>[^]*?p14:dur="1250"[^]*?<\/mc:AlternateContent>/u)?.[0];
  assert.ok(block(transitionParts.old['ppt/slides/slide2.xml']));
  assert.equal(block(transitionParts.next['ppt/slides/slide2.xml']),block(transitionParts.old['ppt/slides/slide2.xml']));
  await reopenSavedOffice(transitions,slide(1));
  await nativeEdit();
  await chooseSecond();
  const second = await transitionPreview();
  assert.deepEqual(second.frames,first.frames);
  assert.deepEqual(second.samples.map(sample => [sample.time,sample.translate]),
    first.samples.map(sample => [sample.time,sample.translate]));
  const timingCold = await read('timing',2);
  assert.deepEqual(timingCold.transition,timing.transition);
  assert.deepEqual(timingCold.transitionFallback,timing.transitionFallback);
  await shot('checklist-pptx-v516-vendor-p14-cold');
  await finishTransition();
  copyFileSync(join(project,transitions),join(storage,'powerpoint-authored-transition-cold.pptx'));
  await toggleMax(false);

  await openOffice(model,slide(1));
  const original3d = (await read('model3d',1)).models.items[0];
  assert.equal(original3d.primaryDrawingId,'2');
  assert.equal(original3d.sources.embedded.partPath,'ppt/media/model3d1.glb');
  assert.equal(original3d.raster.renderer,'Office3DRenderer');
  const modelImage = slide(1) + ' [data-slide-text-object="slide:2"] img';
  const renderedPreview = async () => {
    await until(() => evaluate(`(${ui(modelImage)}?.naturalWidth ?? 0) > 50`),'paint the PowerPoint fallback raster');
    return await evaluate(`(() => {
      const picture = ${ui(modelImage)};
      const canvas = new OffscreenCanvas(picture.naturalWidth,picture.naturalHeight);
      canvas.getContext('2d').drawImage(picture,0,0);
      return canvas.convertToBlob().then(async blob => {
        const hash=await crypto.subtle.digest('SHA-256',await blob.arrayBuffer());
        return {width:picture.naturalWidth,height:picture.naturalHeight,encoded:Array.from(new Uint8Array(hash))};
      });
    })()`);
  };
  const beforeModel = await renderedPreview();
  await nativeEdit();
  await recolor(1);
  const originalParts = comparePackage(originalModel,before(model),'ppt/slides/slide1.xml');
  const modelBlock = part => Buffer.from(part).toString()
    .match(/<mc:AlternateContent\b[^>]*>[^]*?<am3d:model3d\b[^]*?<\/mc:AlternateContent>/u)?.[0];
  const authoredModel = modelBlock(originalParts.old['ppt/slides/slide1.xml']);
  assert.ok(authoredModel);
  assert.equal(modelBlock(originalParts.next['ppt/slides/slide1.xml']),authoredModel);
  assert.deepEqual(originalParts.old[original3d.resourceId],originalParts.next[original3d.resourceId]);
  assert.deepEqual(originalParts.old[original3d.raster.resourceId],originalParts.next[original3d.raster.resourceId]);
  await reopenSavedOffice(model,slide(1));
  assert.deepEqual(await renderedPreview(),beforeModel);
  assert.deepEqual((await read('model3d',1)).models.items[0],original3d);
  await nativeEdit();
  await hit('select the vendor 3D companion on the canvas',slide(1) + ' [data-slide-shape="2"]');
  await tab('图片工具');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:storage});
  const output = join(storage,'model3d1.glb');
  try {
    await hit('export the original PowerPoint model payload',ribbon + ' button[aria-label="下载三维模型"]');
    await until(() => existsSync(output) && readFileSync(output).length === original3d.byteLength,
      'receive the actual native GLB download');
  } finally { await call('Page.setDownloadBehavior',{behavior:'default'}) }
  assert.deepEqual(readFileSync(output),Buffer.from(originalParts.old[original3d.resourceId]));
  copyFileSync(join(project,model),join(storage,'powerpoint-authored-model-cold.pptx'));
  await shot('checklist-pptx-v516-vendor-model-cold');
  writeFileSync(join(storage,'powerpoint-vendor-extension-evidence.json'),JSON.stringify({
    origin, live:timing, cold:timingCold, renderedTransition:{live:first,cold:second}, model:original3d, raster:beforeModel,
    archives:{transition:sha(changedTransition),model:sha(before(model)),modelGlb:sha(readFileSync(output)),
      transitionMarkup:sha(block(transitionParts.old['ppt/slides/slide2.xml'])),modelMarkup:sha(authoredModel)},
  },null,2) + '\n');
  passed('PPTX-V516');
}
