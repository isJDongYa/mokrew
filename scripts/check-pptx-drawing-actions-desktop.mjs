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
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const name = 'pptx-104-authored-click-actions.pptx';
export const pptxDrawingActionFixtures = ['regressions/' + name];
const original = 'https://example.invalid/pptx-native-guide?q=source#part';
const revised = 'https://example.invalid/pptx-native-guide?q=edited&app=Mokrew#chapter';
const surface = '.document-body .slide-surface';
const first = surface + '[data-document-page="1"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage';
const shape = id => stage + ' [data-presentation-shape="' + id + '"]';
const actionState = action => ({
  target: action.target, tooltip: action.tooltip, targetFrame: action.targetFrame,
  invalidUrl: action.invalidUrl, history: action.history, highlightClick: action.highlightClick,
  endSound: action.endSound, sound: action.sound,
});

export async function checkPptxDrawingActionsDesktop(context) {
  const { activeDocument, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, tree, ui, until, waitForForm } = context;
  const file = join(project, name);
  const before = readFileSync(file);
  const loadDeck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const edit = () => hit('edit native slideshow click actions', '.document-mode[aria-label="编辑"]');
  const get = (deck, id) => deck.slides[0].elements.find(item => item.id === id);
  const observe = (deck, target, tooltip) => {
    const external = get(deck, '6').clickAction;
    const hover = get(deck, '6').hoverAction;
    const click = get(deck, '2').clickAction;
    const program = get(deck, '7').clickAction;
    assert.deepEqual([external.kind, external.target, external.tooltip], ['external', target, tooltip]);
    assert.deepEqual([external.targetFrame, external.history, external.highlightClick, external.endSound], ['_parent', false, true, true]);
    assert.equal(external.sound.resourceId, 'ppt/media/hyperlink-cue.wav');
    assert.deepEqual([hover.kind, hover.jump], ['relative', 'lastSlide']);
    assert.deepEqual([click.kind, click.target], ['slide', deck.slides[1].partPath]);
    assert.equal(get(deck, '4').clickAction.kind, 'unresolved');
    assert.deepEqual([program.kind, program.actionSetting.kind], ['native', 'program']);
    return { external, click, hover, program };
  };
  const activeSlide = page => evaluate(`(() => {
    const current = ${ui(stage)};
    return current?.dataset.slideId === ${JSON.stringify(page.id)} && current.textContent.includes(${JSON.stringify(page.title)});
  })()`);
  const clickVisible = async selector => {
    await until(() => evaluate(`Boolean(${ui(selector)})`), 'locate the rendered action target');
    await evaluate(`void ${ui(selector)}.scrollIntoView({ block: 'center', inline: 'nearest' })`);
    await until(() => evaluate(`(() => {
      const node = ${ui(selector)}, box = node?.getBoundingClientRect();
      return box && node.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2));
    })()`), 'put the real pointer target on the visible canvas');
    await mouseClick(selector);
  };
  async function play(label, target, tooltip) {
    const [home, destination] = (await loadDeck()).slides;
    await hit('open the slideshow controls', ribbon + ' [role=tab][aria-label="放映"]');
    await hit('start the actual slideshow', ribbon + ' button[aria-label="从头放映"]:not(:disabled)');
    try {
      await until(() => activeSlide({ ...home, title: 'Embedded artwork and links' }), 'render the authored action sender');
    } catch (error) {
      const actual = await evaluate(`(() => {
        const stage = ${ui(stage)};
        return { id: stage?.dataset.slideId, text: stage?.textContent.slice(0, 700),
          dialogs: [...document.querySelectorAll('dialog[open]')].map(dialog => dialog.className),
          status: document.querySelector('#status')?.textContent.slice(0, 250) };
      })()`);
      await shot('pptx-104-stage-diagnostic-' + label);
      throw new Error(`${error.message} ${JSON.stringify({ expected: home.id, actual })}`, { cause: error });
    }
    assert.equal(await evaluate(ui(shape('4')) + '?.getAttribute("role")'), null);
    assert.equal(await evaluate(ui(shape('7')) + '?.getAttribute("role")'), null);

    // Observe trusted clicks and intercept dispatch locally before Chromium can open a browser.
    await evaluate(`(() => {
      window.actionWitness = [];
      window.actionOpen = window.open;
      window.actionClick = event => {
        if (!(event.target instanceof Element)) return;
        const link = event.target.closest('.office-slide-link, .slide-text-link');
        if (!link || !link.closest('.office-slideshow-stage')) return;
        if (link.matches('a.slide-text-link')) {
          event.preventDefault();
          window.actionWitness.push({ anchor: link.href, rel: link.rel, trusted: event.isTrusted });
        } else window.actionWitness.push({ shape: link.dataset.presentationShape, trueClick: event.isTrusted });
      };
      document.addEventListener('click', window.actionClick, true);
      window.open = (...args) => { window.actionWitness.push({ args }); };
    })()`);
    try {
      const external = shape('6') + '[role=link]';
      assert.equal(await evaluate(ui(external) + '?.title'), tooltip);
      await clickVisible(external);
      await clickVisible(shape('3') + ' a.slide-text-link');
      await shot('pptx-104-external-' + label);
      await clickVisible(shape('2') + '[role=link]');
      await until(() => activeSlide({ ...destination, title: 'Picture size and selection' }), 'follow the fixed native action to the second slide');
      await shot('pptx-104-internal-' + label);
      const witnesses = await evaluate('window.actionWitness');
      assert.deepEqual(witnesses, [
        { shape: '6', trueClick: true }, { args: [target, '_blank', 'noopener,noreferrer'] },
        { anchor: original, rel: 'noopener noreferrer', trusted: true },
        { shape: '2', trueClick: true },
      ]);
      return { sourceSlide: home.id, destinationSlide: destination.id, witnesses };
    } finally {
      await evaluate(`(() => {
        document.removeEventListener('click', window.actionClick, true);
        window.open = window.actionOpen;
        delete window.actionClick;
        delete window.actionOpen;
      })()`);
      await hit('return to the active presentation editor', show + ' button[aria-label="关闭"]');
      await until(() => evaluate('!' + ui(show)), 'dismiss the current slideshow');
    }
  }

  await resize(1540, 960);
  await openOffice(name, surface);
  const input = observe(await loadDeck(), original, 'Read the inert guide');
  await edit();
  const sourceProof = await play('source', original, 'Read the inert guide');
  await hit('select the first slide in the editor', '.office-nav [data-slide-number="1"]');
  await clickVisible(first + ' [data-slide-shape="6"]');
  await hit('open the drawing format tab', ribbon + ' [role=tab][data-office-tab="shape"]');
  await hit('open the hyperlink form', ribbon + ' button[aria-label="对象超链接"]:not(:disabled)');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    form.querySelector('input[aria-label="对象的网址或本机文件"]').value = ${JSON.stringify(revised)};
    form.querySelector('input[aria-label="屏幕提示"]').value = 'Read the edited inert guide';
    form.requestSubmit();
  })()`);
  await waitForForm();
  const live = observe(await loadDeck(), revised, 'Read the edited inert guide');
  assert.deepEqual(live.hover, input.hover);
  assert.deepEqual(readFileSync(file), before);
  await saveDocument();
  const bytes = readFileSync(file);
  const originalParts = unzipSync(before), after = unzipSync(bytes);
  assert.deepEqual(Object.keys(after).sort(), Object.keys(originalParts).sort());
  const changed = Object.keys(after).filter(part => !Buffer.from(after[part]).equals(originalParts[part])).sort();
  assert.deepEqual(changed, ['ppt/slides/_rels/slide1.xml.rels', 'ppt/slides/slide1.xml']);
  const native = new TextDecoder().decode(after['ppt/slides/slide1.xml']);
  assert.match(native, /<a:snd r:embed="rIdFixtureActionSound" name="Harbor action cue"\/>/u);
  assert.match(native, /<mk:actionWitness[^>]+ state="retained"\/>/u);
  await reopenSavedOffice(name, surface);
  const cold = observe(await loadDeck(), revised, 'Read the edited inert guide');
  assert.deepEqual(actionState(cold.external), actionState(live.external));
  assert.deepEqual(cold.hover, input.hover);
  assert.deepEqual(cold.click, input.click);
  await edit();
  const coldProof = await play('cold', revised, 'Read the edited inert guide');
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  const standalone = createPptxDocumentSession(file, bytes);
  try {
    const schema = await standalone.validateSchema({});
    assert.ok(schema.checkedParts > 0);
    assert.equal(schema.invalidParts, 0, JSON.stringify(schema));
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      copyFileSync(file, join(savedChecklistSamples, 'pptx-104-desktop-actions-reopened.pptx'));
      writeFileSync(join(savedChecklistSamples, 'pptx-104-desktop-action-proof.json'), JSON.stringify({
        input, live, cold, sourceProof, coldProof, changed, schema,
      }, null, 2) + '\n');
    }
  } finally { standalone.close() }
  passed('PPTX-P228', 'PPTX-P231');
}
