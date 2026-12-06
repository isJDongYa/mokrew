import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-58-native-animation-cues-and-paragraphs.pptx';
const ribbon = '.document-ribbon:not([hidden])';
const pane = '.office-properties:not([hidden])';
const canvas = '.document-body .slide-surface[data-document-page="1"]';
const stage = '.office-slideshow[open] .office-slideshow-stage';
const form = '.form-popover form';
const motionPath = 'M 0 0 C 0.05 0 0.08 0.10 0.10 0.13 E';
const quote = JSON.stringify;
const cmd = label => ribbon + ' button[aria-label=' + quote(label) + ']';
const showShape = id => stage + ' [data-presentation-shape=' + quote(id) + ']';
const editShape = id => canvas + ' [data-slide-shape=' + quote(id) + ']';

export const pptxAnimationEditFixtures = [name];

export async function checkPptxAnimationEditDesktop(context) {
  const { hit, mouseClick, until, evaluate, ui, call, shot, openOffice, activeDocument, waitForForm,
    saveDocument, reopenSavedOffice, resize, project, host, toggleMax, passed, savedChecklistSamples } = context;
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0].animations;
  const animation = async (preset, shape) => (await read()).find(effect => effect.preset === preset && effect.targetShapeId === shape);
  const openEdit = async () => {
    await hit('open slide editing', '.document-mode[aria-label="编辑"]');
    await hit('open the Animations ribbon', ribbon + ' [role=tab][aria-label="动画"]');
  };
  const fill = async values => {
    await until(() => evaluate('Boolean(' + ui(form) + ')'), 'open the active animation form');
    await evaluate(`(() => {
      const form = ${ui(form)};
      const fields = [...form.querySelectorAll('input,select')];
      ${quote(values)}.forEach((value,index) => { fields[index].value = value });
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  const add = async (shape, preset, trigger, delay, duration) => {
    await hit('select animated slide shape ' + shape, editShape(shape));
    await until(() => evaluate('Boolean(' + ui(cmd('添加动画') + ':not([disabled])') + ')'), 'enable Add animation for selected shape');
    await hit('open Add animation for ' + shape, cmd('添加动画'));
    await fill([preset, trigger, delay, duration]);
    return until(() => animation(preset, shape), 'create the native ' + preset + ' timing effect');
  };
  const row = id => pane + ' [data-slide-animation=' + quote(id) + ']';
  const opts = id => row(id) + ' button[aria-label="动画选项"]';
  const openOptions = (label,id) => until(async () => {
    if (await evaluate('Boolean(' + ui(form) + ')')) return true;
    if (!(await evaluate('Boolean(' + ui(opts(id)) + ')'))) return false;
    await hit(label,opts(id));
    return evaluate('Boolean(' + ui(form) + ')');
  },label + ' opens its form');
  const observe = (selector, property, value) => until(() => evaluate(`(() => {
    const node = ${ui(selector)};
    return node && getComputedStyle(node)[${quote(property)}] === ${quote(value)};
  })()`), selector + ' has the rendered ' + property + ' ' + value);

  await resize(1536, 944);
  await call('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-reduced-motion', value: 'no-preference' }] });
  await openOffice(name, canvas);
  await openEdit();
  const entry = await add('5', 'fade', 'onClick', '90', '1000');
  const emphasis = await add('4', 'change-fill-color', 'withPrevious', '0', '1000');
  const exit = await add('6', 'fade-out', 'afterPrevious', '400', '650');
  const motion = await add('5', 'motion-path', 'onClick', '0', '700');
  const paragraph = await add('7', 'appear', 'onClick', '0', '400');
  const scratch = await add('6', 'fade', 'onClick', '0', '500');
  await hit('show the right-hand Animation pane', cmd('动画窗格'));
  await openOptions('bind the temporary effect to a shape',scratch.id);
  await fill(['onClick', '6', '25', '500', '1', '0', '0']);
  await until(async () => (await animation('fade','6'))?.triggerShapeId === '6', 'create a native gate for the temporary effect');
  await hit('remove just the selected scratch effect', row(scratch.id) + ' button[aria-label="移除效果"]');
  await until(async () => (await read()).length === 5, 'remove the scratch effect natively');
  await until(() => evaluate('!' + ui(row(scratch.id))), 'remove the scratch effect row from the pane');

  await openOptions('edit the fill effect options',emphasis.id);
  await fill(['withPrevious', '', '0', '1000', '1', '0', '0', '#215faa', 'whole']);
  await until(async () => (await animation('change-fill-color', '4'))?.color === '#215FAA', 'write the new native emphasis color');
  await openOptions('edit the exit timing options',exit.id);
  await fill(['afterPrevious', '', '350', '650', '2', '25', '30', 'whole']);
  await until(async () => (await animation('fade-out', '6'))?.repeatTimes === 2, 'write division of exit acceleration and repeats');
  await openOptions('edit the motion path and choose a shape trigger',motion.id);
  await fill(['onClick', '4', '60', '800', '1', '0', '0', motionPath, 'whole']);
  await until(async () => (await animation('motion-path', '5'))?.triggerShapeId === '4', 'bind the motion path to the chosen shape');
  await openOptions('choose paragraph build options',paragraph.id);
  await fill(['onClick', '', '0', '400', '1', '0', '0', 'p']);
  await until(async () => (await animation('appear', '7'))?.paragraphBuild === 'p', 'write the native paragraph build');
  const marker = editShape('5') + ' [data-slide-animation-marker=' + quote(entry.id) + ']';
  await hit('select the effect from its number on the slide', marker);
  await until(() => evaluate(ui(row(entry.id)) + "?.classList.contains('slide-animation-current')"),
    'the numbered marker selects the corresponding animation row');
  const drag = async (selector, destination) => {
    const from = await until(() => evaluate(`(() => {
      const node = ${ui(selector)};
      if (!node?.getClientRects().length) return;
      node.scrollIntoView({block:"nearest", inline:"nearest"});
      const box = node.getBoundingClientRect();
      const x = box.x + box.width / 2, y = box.y + box.height / 2;
      return node.contains(document.elementFromPoint(x, y)) ? { x, y } : undefined;
    })()`), 'animation drag handle is visible and hit-testable');
    const to = await destination(from);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...from, button: 'left', buttons: 1, clickCount: 1 });
    for (const step of [.3, .65, 1]) {
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: from.x + step * (to.x - from.x),
        y: from.y + step * (to.y - from.y), buttons: 1 });
    }
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...to, button: 'left', clickCount: 1 });
  };
  await evaluate(ui(row(paragraph.id)) + '.scrollIntoView({ block:"nearest" })');
  await drag(row(motion.id) + ' .office-slide-animation-grip', () => evaluate(`(() => {
    const box = ${ui(row(paragraph.id))}.getBoundingClientRect();
    return { x: box.x + 15, y: box.top + box.height * .85 };
  })()`));
  await until(async () => (await read()).at(-1)?.id === motion.id, 'drag reorder writes the native effect list');
  await shot('checklist-pptx-58-animation-timeline');
  await drag(row(entry.id) + ' [data-animation-timing="duration"]', p => ({ x: p.x + 28, y: p.y }));
  await until(async () => (await animation('fade', '5'))?.durationMs > 1000, 'dragging the time block changes native duration');
  await hit('undo the duration experiment', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async () => (await animation('fade', '5'))?.durationMs === 1000, 'undo returns native duration to its authored value');
  await evaluate(ui(row(entry.id)) + '.scrollIntoView({block:"start"})');
  await drag(row(entry.id) + ' [data-animation-timing="delay"]', p => ({ x: p.x + 20, y: p.y }));
  await until(async () => (await animation('fade', '5'))?.delayMs > 90, 'dragging the time block changes native delay');
  await hit('undo the delay experiment', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(async () => (await animation('fade', '5'))?.delayMs === 90, 'undo returns the native delay to its authored value');
  const previewButton = row(entry.id) + ' button[aria-label="预览动画"]';
  const preview = await until(() => evaluate(`(() => {
    const button = ${ui(previewButton)};
    const shape = ${ui(editShape('5'))};
    if (!button || !shape) return;
    button.click();
    return {
      effects: shape.getAnimations().map(({ effect }) => ({
        duration: effect.getTiming().duration,
        targetMatches: effect.target === shape,
        opacity: effect.getKeyframes().map(frame => frame.opacity),
      })),
      reduced: matchMedia('(prefers-reduced-motion: reduce)').matches,
    };
  })()`), 'start the selected native animation on the real slide canvas');
  assert.equal(preview.reduced, false);
  assert.ok(preview.effects.some(({ duration, targetMatches, opacity }) =>
    duration === 1000 && targetMatches && opacity.join(',') === '0,1'), JSON.stringify(preview));
  await shot('checklist-pptx-58-animation-pane-preview');

  await saveDocument();
  const pkg = unzipSync(readFileSync(join(project, name)));
  const timing = Buffer.from(pkg['ppt/slides/slide1.xml']).toString();
  assert.match(timing, /<p:bldP spid="7" grpId="[0-9]+" build="p"\/>/u);
  assert.ok(timing.includes(`path="${motionPath}"`));
  const interactive = [...timing.matchAll(/<p:seq concurrent="1" nextAc="seek"><p:cTn id="\d+" nodeType="interactiveSeq" restart="whenNotActive" fill="hold" evtFilter="cancelBubble">/gu)];
  assert.equal(interactive.length,1,'deleted trigger no longer leaves an empty interactive sequence');
  assert.match(timing,/<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"\/>/u);
  assert.match(timing,new RegExp('<p:cTn id="' + motion.id + '"[^>]* presetClass="path"[^>]*><p:stCondLst><p:cond delay="60"\\s*/>','u'));

  assert.match(timing, /repeatCount="2000" accel="25000" decel="30000"/u);
  await reopenSavedOffice(name, canvas);
  await openEdit();
  assert.deepEqual((await read()).map(effect => effect.id), [entry.id, emphasis.id, exit.id, paragraph.id, motion.id]);
  await hit('open the Slide show ribbon', ribbon + ' [role=tab][aria-label="放映"]');
  await mouseClick(cmd('从当前页放映'));
  const trigger = showShape('4');
  const vector = trigger + ' > svg.office-slide-geometry > path';
  const entering = showShape('5');
  const exiting = showShape('6');
  const lines = showShape('7') + ' .slide-text-paragraph';
  await observe(entering, 'opacity', '0');
  const before = await evaluate(ui(entering) + '.getBoundingClientRect().x');
  const nativeFill = await evaluate('Boolean(' + ui(vector) + ')');
  const targetFill = nativeFill ? vector : trigger;
  await mouseClick('.office-slideshow[open] button[aria-label="下一页"]');
  const actualTiming = await until(() => evaluate(`(() => {
    const read = node => node?.getAnimations().map(animation => animation.effect.getTiming());
    const fade = read(${ui(entering)});
    const color = read(${ui(targetFill)});
    const exit = read(${ui(exiting)});
    return fade?.length && { fade, color, exit };
  })()`), 'observe the real animations triggered by the first slideshow click');
  assert.equal(actualTiming.color?.[0]?.delay, actualTiming.fade[0].delay, JSON.stringify(actualTiming));
  assert.equal(actualTiming.exit?.[0]?.delay, 1440, JSON.stringify(actualTiming));
  assert.equal(actualTiming.exit?.[0]?.iterations, 2, JSON.stringify(actualTiming));
  await observe(targetFill, nativeFill ? 'fill' : 'backgroundColor', 'rgb(33, 95, 170)');
  await observe(exiting, 'opacity', '0');
  await observe(lines + ':nth-child(1)', 'opacity', '0');
  await observe(lines + ':nth-child(2)', 'opacity', '0');
  await mouseClick('.office-slideshow[open] button[aria-label="下一页"]');
  await observe(lines + ':nth-child(1)', 'opacity', '1');
  await observe(lines + ':nth-child(2)', 'opacity', '0');
  await mouseClick('.office-slideshow[open] button[aria-label="下一页"]');
  await observe(lines + ':nth-child(2)', 'opacity', '1');
  await mouseClick(trigger);
  await until(() => evaluate(ui(entering) + '?.getBoundingClientRect().x > ' + (before + 20)), 'the object actually moves only on its trigger');
  await shot('checklist-pptx-58-trigger-and-paragraph-build');
  await hit('close the slide show', '.office-slideshow[open] button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, 'pptx-58-animation-desktop-reopened.pptx'));
  }
  await toggleMax(false);
  passed('PPTX-E037', 'PPTX-E278–E292', 'PPTX-R053', 'PPTX-R055', 'PPTX-R056', 'PPTX-R057', 'PPTX-R415', 'PPTX-V135', 'PPTX-V518');
}
