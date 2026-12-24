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
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const fixture = 'regressions/xsd-strict-timing/pptx-v004-strict-animation-timeline-and-transitions.pptx';
const pixels = 'regressions/xsd-strict-timing/pptx-v004-strict-transition-pixel-oracle.pptx';
export const pptxStrictTimingFixtures = [fixture, pixels];

const slidePart = 'ppt/slides/slide1.xml';
const ribbon = '.document-ribbon:not([hidden])';
const control = (label, tag = 'button') => ribbon + ' ' + tag + '[aria-label=' + JSON.stringify(label) + ']';
const canvas = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
const animationRow = id => '.office-properties:not([hidden]) [data-slide-animation="' + id + '"]';
const title = '#presentation-timing-title,.presentation-timing-dialog[open] header';
const entryPath = '/p:sld/p:timing[1]/p:tnLst[1]/p:par[1]/p:cTn[1]/p:childTnLst[1]/p:seq[1]'
  + '/p:cTn[1]/p:childTnLst[1]/p:par[2]/p:cTn[1]';
const captions = ['Strict channel survey', 'Picture size and selection', 'Corner entry',
  'Black intermediate frame', 'Pull to corner', 'Zoom out', 'Side wipe'];

export async function checkPptxStrictTimingDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, ui, until, waitForForm } = context;
  const name = basename(fixture);
  const path = join(project, name);
  const authored = readFileSync(path);
  const scoped = async page => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'pptx-agent-ast', selector: { scope: 'timing', page },
  })).content.pptx;
  const activate = label => hit('open ' + label + ' ribbon', control(label, '[role=tab]'));
  const edit = () => hit('enter the PPTX editor', '.document-mode[aria-label="编辑"]');
  const navigate = async page => {
    const target = '.office-nav [data-slide-number="' + page + '"]';
    await hit('select Strict timing gallery slide ' + page, target);
    await until(() => evaluate('Boolean(' + ui(canvas(page)) + '?.textContent.includes(' + JSON.stringify(captions[page - 1]) + '))'),
      'render the selected Strict gallery slide ' + page);
  };
  const gallery = async (phase, screenshots = new Set()) => {
    const rows = [];
    for (const [index] of captions.entries()) {
      const page = index + 1;
      await navigate(page);
      await activate('切换');
      const result = await evaluate(`(() => {
        const surface = ${ui(canvas(page))};
        const button = ${ui(control('预览切换'))};
        button.click();
        const target = surface.querySelector('[data-slide-transition-outgoing="above"]') || surface;
        const animation = target.getAnimations().find(candidate => candidate.effect.target === target);
        if (!animation) return null;
        const duration = animation.effect.getTiming().duration;
        animation.pause();
        animation.currentTime = duration * .58;
        const frames = animation.effect.getKeyframes();
        const rect = surface.getBoundingClientRect().toJSON();
        return {duration, frames, rect, target:target === surface ? 'incoming' : 'outgoing',
          maskImage: getComputedStyle(target).maskImage,
          mode: window.matchMedia('(prefers-reduced-motion: reduce)').matches};
      })()`);
      const { transition } = await scoped(page);
      assert.ok(result && !result.mode, JSON.stringify([page,transition,result]));
      // The seven reference slides specify med and omit an explicit duration.
      // Match the 0.75 s External medium-speed reference used by the Ribbon.
      assert.equal(transition.speed, 'med');
      assert.equal(transition.durationMs, undefined);
      assert.equal(result.duration, 750);
      assert.ok(result.rect.width > 150 && result.rect.height > 60, JSON.stringify(result.rect));
      const first = result.frames[0];
      const rest = result.frames.slice(1);
      if (page === 1) {
        assert.equal(transition.type, 'split');
        assert.equal(transition.direction, 'out');
        assert.equal(transition.orientation, 'horz');
        assert.match(first.clipPath, /^inset\(50% 0(?:px)?\)$/u);
      } else if (page === 2) {
        assert.equal(transition.type, 'wheel');
        assert.equal(transition.spokes, 4);
        assert.match(result.maskImage,/repeating-conic-gradient/u);
        assert.equal(rest.at(-1)['--ooxml-slide-wheel-reveal'],'90deg');
      } else if (page === 3) {
        assert.equal(transition.type, 'cover');
        assert.equal(transition.direction, 'rd');
        assert.equal(first.translate, '-100% -100%');
        assert.equal(result.target, 'incoming');
      } else if (page === 5) {
        assert.equal(transition.type, 'pull');
        assert.equal(transition.direction, 'ru');
        assert.equal(rest.at(-1).translate, '100% -100%');
        assert.equal(result.target, 'outgoing');
      } else if (page === 4) {
        assert.equal(transition.type, 'cut');
        assert.equal(transition.throughBlack, true);
        assert.ok(rest.some(frame => frame.filter === 'brightness(0)' && frame.computedOffset === .5));
      } else if (page === 6) {
        assert.equal(transition.type, 'zoom');
        assert.equal(transition.direction, 'out');
        assert.equal(first.scale, '1.4');
        assert.equal(rest.at(-1).scale, '1');
      } else {
        assert.equal(transition.type, 'wipe');
        assert.equal(transition.direction, 'd');
        assert.match(first.clipPath, /^inset\(0(?:px)? 0(?:px)? 100%(?: 0(?:px)?)?\)$/u);
      }
      if (screenshots.has(page)) await shot('strict-timing-' + phase + '-transition-' + page);
      await evaluate(ui(canvas(page)) + '.getAnimations({subtree:true}).forEach(animation => animation.cancel())');
      rows.push({ page, transition, ...result });
    }
    return rows;
  };
  const firstAnimation = async (id, duration, fade) => {
    const preview = await until(() => evaluate(`(() => {
      const button = ${ui(animationRow(id) + ' button[aria-label="预览动画"]')};
      const shape = ${ui(canvas(1) + ' [data-slide-shape="2"]')};
      if (!button || !shape) return;
      button.click();
      const active = shape.getAnimations().find(candidate => candidate.effect.target === shape);
      if (!active) return;
      active.pause();
      active.currentTime = active.effect.getTiming().duration / 2;
      return {duration:active.effect.getTiming().duration, opacity:active.effect.getKeyframes().map(frame=>frame.opacity),
        target:shape.dataset.slideShape, title:shape.textContent, rect:shape.getBoundingClientRect().toJSON()};
    })()`), 'preview native Strict shape animation ' + id);
    assert.equal(preview.duration,duration);
    assert.deepEqual(preview.opacity,fade);
    assert.equal(preview.target,'2');
    assert.match(preview.title,/Strict channel survey/u);
    assert.ok(preview.rect.height > 7 && preview.rect.width > 150);
    await evaluate(ui(canvas(1) + ' [data-slide-shape="2"]') + '.getAnimations().forEach(animation => animation.cancel())');
    return preview;
  };
  const inspectTimeline = async expectedDuration => {
    await hit('inspect actual Strict native timeline',control('查看时间轴'));
    await until(() => evaluate(ui(title) + '?.textContent.includes(' + JSON.stringify(slidePart) + ')'), 'strict timing native part header');
    const dialog = '.presentation-timing-dialog[open]';
    const search = dialog + ' input[type=search]';
    await evaluate(ui(search) + '.value=' + JSON.stringify(entryPath));
    await hit('look up the exact fade timing path',dialog + ' button[aria-label="查找"]');
    const fields = await until(() => evaluate(`(() => {
      const rows = [...document.querySelectorAll(${JSON.stringify(dialog + ' article[data-pptx-timing-type]')})];
      for (const row of rows) {
        const terms = [...row.querySelectorAll('dt')].map(term => [term.textContent,term.nextElementSibling.textContent]);
        if (terms.some(([name,value]) => name === "id" && value === "17")
            && terms.some(([name,value]) => name === "dur" && value === "${expectedDuration}")) return terms;
      }
    })()`),'display Strict timing source ID 17 with duration ' + expectedDuration);
    assert.ok(fields.some(([, value]) => value === entryPath));
    await shot('strict-timing-native-tree-' + expectedDuration);
    await hit('close native timing inspector',dialog + ' button[aria-label="关闭"]');
    return fields;
  };

  await resize(1536,944);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'no-preference'}]});
  await openOffice(name,canvas(1));
  await edit();
  const beforeTransitions = await gallery('source',new Set([1,3,4,7]));
  await navigate(1);
  await activate('动画');
  await hit('open native Animation pane', control('动画窗格'));
  const before = await scoped(1);
  assert.deepEqual(before.animations.items.map(({id, targetShapeId, durationMs}) => [id,targetShapeId,durationMs]),
    [['17','2',400],['19','2',400],['21','2',400]]);
  const entry = await firstAnimation('17',400,['0','1']);
  const exit = await firstAnimation('21',400,['1','0']);
  const sourceTiming = await inspectTimeline('400');

  await hit('edit the native Strict fade duration',animationRow('17') + ' button[aria-label="动画选项"]');
  const form = '.form-popover form';
  const duration = form + ' input[aria-label="持续（毫秒）"]';
  await until(() => evaluate('Boolean(' + ui(duration) + ')'),'open the native duration input');
  assert.equal(await evaluate(ui(duration) + '.value'),'400');
  await evaluate(ui(duration) + '.value="640"; ' + ui(form) + '.requestSubmit()');
  await waitForForm();
  const live = await scoped(1);
  assert.deepEqual(live.animations.items.map(({id, durationMs}) => [id,durationMs]), [['17',640],['19',400],['21',400]]);
  assert.deepEqual(live.transition,before.transition);
  assert.deepEqual(readFileSync(path),authored);
  const liveFade = await firstAnimation('17',640,['0','1']);
  await shot('strict-timing-updated-native-animation');
  await saveDocument();

  const saved = readFileSync(path);
  const original = unzipSync(authored);
  const after = unzipSync(saved);
  assert.deepEqual(Object.keys(after).sort(),Object.keys(original).sort());
  const changes = Object.keys(original).filter(part => !Buffer.from(after[part]).equals(original[part]));
  assert.deepEqual(changes,[slidePart]);
  const xml = Buffer.from(after[slidePart]).toString('utf8');
  assert.match(xml,/http:\/\/purl\.oclc\.org\/ooxml\/presentationml\/main/u);
  assert.match(xml,/<p:cTn[^>]*\bid="17"[^>]*\bdur="640"/u);
  assert.match(xml,/<p:tav\s+tm="100%"\s+fmla="1"/u);
  assert.match(xml,/<p:iterate\s+type="wd"\s+backwards="1"/u);
  assert.match(xml,/<p:split\s+orient="horz"\s+dir="out"/u);
  await reopenSavedOffice(name,canvas(1));
  await edit();
  const afterTransitions = await gallery('cold',new Set([1,6]));
  for (const [index, after] of afterTransitions.entries()) {
    const first = beforeTransitions[index];
    assert.deepEqual([after.transition,after.duration,after.frames],[first.transition,first.duration,first.frames]);
  }
  await navigate(1);
  await activate('动画');
  await hit('open the cold Animation pane',control('动画窗格'));
  const cold = await scoped(1);
  assert.deepEqual(cold.animations,live.animations);
  const coldFade = await firstAnimation('17',640,['0','1']);
  const coldTiming = await inspectTimeline('640');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,name));
    writeFileSync(join(savedChecklistSamples,'strict-timing-canvas-evidence.json'),JSON.stringify({
      beforeTransitions,afterTransitions,entry,exit,sourceTiming,live:live.animations,
      liveFade,cold: cold.animations,coldFade,coldTiming,changes,
    },null,2)+'\n');
  }
  passed('V004-strict-timing-desktop-partial');
  await context.toggleMax(false);
  await checkTransitionPixels(context);
}

async function checkTransitionPixels(context) {
  const { call, evaluate, hit, openOffice, passed, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const stage = '.office-slideshow[open] .office-slideshow-viewport';
  const showSlide = stage + ' > .slide-surface';
  const outgoing = stage + ' > [data-slide-transition-outgoing]';
  const select = '.office-slideshow[open] select[aria-label="跳转幻灯片"]';
  const red = [195,36,85];
  const blue = [19,114,200];
  const yellow = [248,205,34];
  const green = [40,215,115];
  const samples = [];
  const locate = () => evaluate(ui(showSlide) + '.getBoundingClientRect().toJSON()');
  const present = async () => {
    await hit('open slideshow ribbon',control('放映','[role=tab]'));
    await hit('start two-color Strict transition fixture',control('从当前页放映'));
    await until(() => evaluate('Boolean(' + ui(showSlide) + ')'),'first live slideshow canvas');
  };
  const jump = page => valueOf(select,String(page - 1));
  const reset = async () => {
    await jump(1);
    await until(() => evaluate('!' + ui(outgoing)), 'release previous transition layer at source slide');
    return locate();
  };
  const pause = async (page, out, duration = 1000) => {
    await jump(page);
    const target = out ? outgoing : showSlide;
    const sampled = await until(() => evaluate(`(() => {
      const target = ${ui(target)};
      const old = ${ui(outgoing)};
      const now = ${ui(showSlide)};
      if (!target || !old || !now) return;
      const running = target.getAnimations().find(animation => animation.effect.target === target);
      if (!running) return;
      const timing = running.effect.getTiming();
      running.pause();
      running.currentTime = timing.duration * .35;
      return { timing, progress: running.effect.getComputedTiming().progress,
        frames: running.effect.getKeyframes(), sampledMask: getComputedStyle(now).maskImage,
        maskAngle:getComputedStyle(now).getPropertyValue('--ooxml-slide-wheel-reveal'),
        outgoingActive: old.inert === false || old.getAttribute('aria-hidden') !== 'true',
        layer: old.dataset.slideTransitionOutgoing,
        incoming: now.getBoundingClientRect().toJSON(), outgoing: old.getBoundingClientRect().toJSON(),
      };
    })()`),'actual slideshow transition on page ' + page);
    assert.equal(sampled.timing.duration,duration);
    assert.ok(sampled.progress > .4 && sampled.progress < .65,JSON.stringify(sampled));
    assert.equal(sampled.outgoingActive,false);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
    return sampled;
  };
  const paint = async (bounds, points) => {
    const clip = { x:Math.floor(bounds.left),y:Math.floor(bounds.top),
      width:Math.floor(bounds.width),height:Math.floor(bounds.height),scale:1 };
    const {data} = await call('Page.captureScreenshot',{format:'png',clip});
    const bitmap = await loadImage(Buffer.from(data,'base64'));
    const canvas = createCanvas(bitmap.width,bitmap.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(bitmap,0,0);
    return points.map(([x,y])=>[...ctx.getImageData(
      Math.round(bounds.left-clip.x+x*bounds.width),Math.round(bounds.top-clip.y+y*bounds.height),1,1).data].slice(0,3));
  };
  const near = (actual, expected) => assert.ok(actual.every((value,index) => Math.abs(value-expected[index]) < 12),
    JSON.stringify({actual,expected}));
  // A full-width slide leaves no matte on either side. Keep both side
  // probes on screen, outside the actual slide viewport.
  await context.resize(1536,780);
  await openOffice(basename(pixels),canvas(1));
  const mode = async () => (await context.host.runtime.dispatch('document.status', { id: await context.activeDocument() })).mode;
  if ((await mode()) === 'read') await hit('enter editor for two-color fixture','.document-mode[aria-label="编辑"]');
  await until(async () => (await mode()) === 'edit', 'two-color fixture is editable');
  await present();
  for (const [page, spokes, duration] of [[2,1,1000],[3,4,1000],[4,8,1000],[11,4,250]]) {
    const bounds = await reset();
    const state = await pause(page,false,duration);
    const sweep = 360/spokes;
    assert.equal(state.frames.at(-1)['--ooxml-slide-wheel-reveal'],sweep+'deg');
    assert.equal(state.layer,'below');
    assert.match(state.sampledMask,/repeating-conic-gradient/u);
    assert.ok(Math.abs(Number.parseFloat(state.maskAngle) - sweep * state.progress) < .1,JSON.stringify(state));
    const radius = Math.min(bounds.height,bounds.width)*.30;
    const points = Array.from({length:spokes},(_,axis) => [.15,.82].map(fraction => {
      const angle = (axis+fraction)*sweep*Math.PI/180;
      return [.5+Math.sin(angle)*radius/bounds.width,.5-Math.cos(angle)*radius/bounds.height];
    })).flat();
    const colors = await paint(bounds,points);
    if (page !== 11) await shot('strict-transition-wheel-'+spokes+'-paint');
    for (const [index,color] of colors.entries()) {
      try { near(color,index%2===0 ? blue : red); }
      catch (cause) { throw new Error('Wheel painted frame mismatch ' + JSON.stringify({page,state,points,colors}), {cause}); }
    }
    samples.push({page,spokes,state,points,colors});
  }
  for (const [page,vertical,inward] of [[5,false,false],[6,false,true],[7,true,false],[8,true,true]]) {
    const bounds = await reset();
    const state = await pause(page,false);
    const points = [.08,.5,.92].map(value=>vertical ? [value,.5] : [.5,value]);
    const colors = await paint(bounds,points);
    colors.forEach((color,index)=>near(color,(index===1) !== inward ? blue : red));
    await shot('strict-transition-split-'+(vertical?'vertical':'horizontal')+'-'+(inward?'in':'out'));
    samples.push({page,vertical,inward,state,points,colors});
  }
  for (const page of [9,10]) {
    const bounds = await reset();
    const pull = page === 10;
    const state = await pause(page,pull);
    assert.equal(state.layer,pull ? 'above':'below');
    assert.ok(Math.abs((pull ? state.incoming : state.outgoing).left - bounds.left) < 2,JSON.stringify(state));
    assert.ok(pull ? state.outgoing.left < bounds.left-bounds.width*.35 : state.incoming.left > bounds.left+bounds.width*.35);
    const points = [[.25,.5],[.805,.5]];
    const colors = await paint(bounds,points);
    near(colors[0],pull ? red : yellow);
    near(colors[1],pull ? green : blue);
    const matte = await evaluate('getComputedStyle(' + ui(stage) + '.closest(".office-slideshow-stage")).backgroundColor');
    assert.match(matte, /^rgb\(\d+, \d+, \d+\)$/u);
    assert.ok(bounds.left>=6 && bounds.right+6<=1536,JSON.stringify(bounds));
    near((await paint({...bounds,left:bounds.left-6,width:5},[[.5,.5]]))[0], matte.match(/\d+/gu).map(Number));
    near((await paint({...bounds,left:bounds.right+1,width:5},[[.5,.5]]))[0], matte.match(/\d+/gu).map(Number));
    await shot('strict-transition-'+(pull?'pull':'cover')+'-source-layers');
    samples.push({page,pull,state,points,colors});
  }
  await jump(12);
  await until(() => evaluate('!' + ui(outgoing)), 'a second navigation clears the retained slide');
  const atRest = await locate();
  near((await paint(atRest,[[.5,.5]]))[0],blue);
  await reset();
  await jump(11);
  await until(() => evaluate('!' + ui(outgoing) + ' && ' + ui(showSlide) + '.getAnimations().length === 0'),
    'the retained slide is released when the fast wheel completes naturally');
  near((await paint(await locate(),[[.5,.5]]))[0],blue);
  await call('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'reduce'}]});
  await reset();
  await jump(3);
  const instant = await evaluate(`(() => ({outgoing:Boolean(${ui(outgoing)}),animations:${ui(showSlide)}.getAnimations().length,
    reduced:window.matchMedia('(prefers-reduced-motion: reduce)').matches}))()`);
  assert.deepEqual(instant,{outgoing:false,animations:0,reduced:true});
  near((await paint(await locate(),[[.5,.5]]))[0],blue);
  await hit('close Strict slideshow','.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples,'strict-timing-transition-pixels.json'),JSON.stringify({samples,instant},null,2)+'\n');
  }
  passed('V004-strict-timing-transition-pixel-oracle');
}
