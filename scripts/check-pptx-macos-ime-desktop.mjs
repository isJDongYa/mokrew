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
import { commitSlideText, selectSlideText, slideFormatInput, slideTextEditor } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { createInterface } from 'node:readline';
import { unzipSync } from 'fflate';
import { checkPptxNativeCoordinateIme, checkPptxNativeListIme, pptxMacCoordinateImeFixtures, pptxMacListImeFixtures } from './check-pptx-native-coordinate-ime.mjs';
export { pptxMacCoordinateImeFixtures, pptxMacListImeFixtures };

const fixture = 'pptx-06-embedded-pictures-and-links.pptx';
const mixedFixture = 'pptx-21-text-ranges-symbols-and-fields.pptx';
const title = 'Embedded artwork and links';
const expected = title + ' 中文';
const surface = '.slide-surface[data-document-page="1"]:not([hidden])';
const inlineEditor = slideTextEditor;
export const pptxMacImeFixtures = [fixture, mixedFixture];
const noteFixture = 'pptx-94-native-notes-paragraph-navigation.pptx';
export const pptxMacNoteImeFixtures = ['regressions/' + noteFixture];

export const checkPptxMacToolbarImeDesktop = context => checkPptxMacImeDesktop(context, 'toolbar');
export const checkPptxMacModeImeDesktop = context => checkPptxMacImeDesktop(context, 'mode');
export const checkPptxMacCoordinateImeDesktop = context => checkPptxMacImeDesktop(context, 'coordinates');
export const checkPptxMacListImeDesktop = context => checkPptxMacImeDesktop(context, 'list');
export const checkPptxMacNoteImeDesktop = context => checkPptxMacImeDesktop(context, 'notes');

export async function checkPptxMacImeDesktop(context, scenario = 'canvas') {
  const { desktopPid, project, host, activeDocument, openOffice, reopenSavedOffice,
    hit, evaluate, call, until, ui, shot, saveDocument, passed, mouseClick, mousePoint, resize, toggleMax } = context;
  assert.equal(process.platform, 'darwin');
  assert.ok(process.env.MOKREW_PPTX_NATIVE_IME_DIR);
  const evidence = resolve(process.env.MOKREW_PPTX_NATIVE_IME_DIR);
  mkdirSync(evidence, { recursive: true });
  const mark = (phase, value) => writeFileSync(join(evidence, phase + '.json'), JSON.stringify({ desktopPid, ...value }, null, 2) + '\n');
  const events = () => evaluate('window.nativePptxImeEvents');
  const startFixture = scenario === 'coordinates' ? pptxMacCoordinateImeFixtures[0] : scenario === 'list' ? pptxMacListImeFixtures[0]
    : scenario === 'notes' ? noteFixture : fixture;
  const source = join(project, startFixture);
  const original = readFileSync(source);
  const beforeParts = unzipSync(original);
  await openOffice(startFixture, surface);
  await hit('enter the native presentation editor', '.document-mode[aria-label="编辑"]');
  await call('Page.bringToFront');
  const helper = process.env.MOKREW_PPTX_NATIVE_IME_HELPER;
  const nativeInputTimeout = helper ? 16_000 : 180_000;
  const driver = helper ? spawn(helper, [String(desktopPid)], { stdio: ['pipe', 'pipe', 'inherit'] }) : undefined;
  const stopped = driver && once(driver, 'exit');
  const messages = driver && createInterface({ input: driver.stdout });
  const transcript = [];
  messages?.on('line', line => { transcript.push(line); mark('driver', { transcript }) });
  const send = async value => {
    if (!driver) return;
    await call('Page.bringToFront');
    await until(() => evaluate('document.hasFocus()'), 'check native window focus before sending ' + value, nativeInputTimeout);
    const count = transcript.length;
    driver.stdin.write(value + '\n');
    await until(() => transcript.slice(count).includes('done ' + value), 'send native ' + value, nativeInputTimeout);
    return transcript.slice(count);
  };
  const key = async (value, code) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', {
      type, key: value, code: value, windowsVirtualKeyCode: code,
    });
  };
  try {
    if (driver) await until(() => transcript.some(line => line.startsWith('ready ')), 'activate the isolated app and OS Pinyin', nativeInputTimeout);
    await until(() => evaluate('document.hasFocus()'), 'give the isolated window OS keyboard focus', nativeInputTimeout);
    if (scenario === 'coordinates') {
      assert.ok(driver, 'coordinate checks require the real macOS composition driver');
      await checkPptxNativeCoordinateIme(context, { send, key, mark, evidence, nativeInputTimeout });
      return;
    }
    if (scenario === 'list') {
      assert.ok(driver, 'the list test requires the real macOS composition driver');
      await checkPptxNativeListIme(context, { send, key, mark, evidence, nativeInputTimeout });
      return;
    }
    if (scenario === 'notes') {
      assert.ok(driver, 'notes checks require the native macOS composition driver');
      const notes = '.office-notes:not([hidden]) textarea[aria-label="讲者备注"]';
      const slide = number => '.office-nav [data-slide-number=' + JSON.stringify(String(number)) + ']';
      const state = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
      const presentation = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
      const trace = () => evaluate('window.nativeNotesImeTrace');
      const read = () => evaluate(ui(notes) + '?.value');
      await mouseClick(slide(4));
      const originalText = await until(async () => {
        const current = await read();
        return current?.startsWith('Speaker note 4') && current;
      }, 'open the native notes for slide four');
      const initial = await state();
      const drawings = (await presentation()).slides.map(slide => slide.elements);
      await mouseClick(notes);
      await evaluate(`(() => {
        const input = ${ui(notes)};
        input.setSelectionRange(input.value.length, input.value.length);
        window.nativeNotesImeTrace = [];
        for (const type of ['compositionstart', 'compositionupdate', 'compositionend', 'input']) {
          input.addEventListener(type, event => window.nativeNotesImeTrace.push({ type, data: event.data,
            trusted: event.isTrusted, focused: document.activeElement === input, value: input.value }));
        }
      })()`);
      const compose = async () => {
        const offset = (await trace()).length;
        await send('compose');
        const events = await trace();
        if (events.slice(offset).filter(event => event.type === 'compositionupdate').at(-1)?.data === 'hong wen') {
          await send('cancel');
          await send('compose');
        }
        await until(async () => (await trace()).slice(offset).some(event => event.type === 'compositionupdate'
          && event.trusted && event.focused && /zhong/u.test(event.data)), 'observe marked native text inside only the note editor', nativeInputTimeout);
      };
      await compose();
      assert.equal((await presentation()).slides[3].notes.text, originalText);
      assert.equal((await state()).cursor, initial.cursor);
      await send('cancel');
      mark('notes-cancel-attempt', { events: await trace(), value: await read(), originalText });
      await until(async () => await read() === originalText && (await trace()).some(event => event.type === 'compositionend'
        && event.data === ''), 'cancel the unconfirmed native Pinyin in notes', nativeInputTimeout);
      await shot('pptx-012-native-notes-cancel');
      await call('Input.insertText', { text: ' ' });
      await compose();
      await send('confirm');
      const updated = originalText + ' 中文';
      await until(async () => await read() === updated && (await trace()).some(event => event.type === 'compositionend'
        && event.data === '中文'), 'confirm the real Chinese candidate in notes', nativeInputTimeout);
      assert.equal((await state()).cursor, initial.cursor);
      await shot('pptx-012-native-notes-confirmed');
      await mouseClick(slide(3));
      await until(async () => (await presentation()).slides[3].notes.text === updated && (await read())?.startsWith('Speaker note 3'),
        'change slides and commit only the confirmed note to its original page');
      assert.equal((await state()).cursor, initial.cursor + 1);
      assert.deepEqual((await presentation()).slides.map(slide => slide.elements), drawings);
      for (const [label, text] of [['撤销', originalText], ['重做', updated]]) {
        await hit(label, '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
        await until(async () => (await presentation()).slides[3].notes.text === text, 'replay the native notes edit for ' + label);
      }
      await saveDocument();
      const saved = unzipSync(readFileSync(source));
      const changed = Object.keys(beforeParts).filter(part => !Buffer.from(beforeParts[part]).equals(Buffer.from(saved[part])));
      assert.deepEqual(changed, ['ppt/notesSlides/notesSlide4.xml']);
      const output = join(evidence, 'pptx-012-native-ime-reopened.pptx');
      copyFileSync(source, output);
      await reopenSavedOffice(noteFixture, surface);
      assert.equal((await presentation()).slides[3].notes.text, updated);
      const events = await trace();
      mark('notes-verified', { events, changed, originalText, updated, output, cursorDelta: 1 });
      passed('PPTX-012 native macOS notes composition, cancel, committed page change, undo/redo and cold reopen');
      return;
    }
    const id = await activeDocument();
    const info = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0];
    const state = () => host.runtime.dispatch('document.status', { id });
    const authored = await info();
    const shapeId = authored.elements.find(shape => shape.text === title)?.id;
    assert.ok(shapeId);
    const shape = surface + ' [data-slide-shape=' + JSON.stringify(shapeId) + ']';
    if (scenario === 'mode') {
      assert.ok(driver, 'mode changes must use the real macOS composition driver');
      const target = shape + ' > ' + inlineEditor;
      const read = '.document-mode[aria-label="只读"]:not([aria-busy])';
      const edit = '.document-mode[aria-label="编辑"]:not([aria-busy])';
      const model = async () => (await info()).elements.find(node => node.id === shapeId);
      const base = await state();
      const prefix = title.slice(0, 8);
      const trace = () => evaluate('window.nativePptxModeImeTrace');
      const enter = async () => {
        await hit('select the authored title object', shape);
        await evaluate(`${ui(shape)}.focus({ preventScroll: true })`);
        await key('F2', 113);
        await until(() => evaluate(`document.activeElement === ${ui(target)}`), 'focus the native title editor');
      };
      const switchMode = async (from, to) => {
        await hit('switch the mode through the document control', from);
        await until(() => evaluate(`Boolean(${ui(to)})`), 'wait for the same document to change modes', nativeInputTimeout);
        assert.equal(await activeDocument(), id);
      };
      await enter();
      await call('Input.insertText', { text: ' ✓' });
      const completed = title + ' ✓';
      assert.equal(await evaluate(`${ui(target)}.textContent`), completed);
      await evaluate(selectSlideText(ui(target), 0, prefix.length));
      await evaluate(`(() => {
        window.nativePptxModeImeTrace = [];
        for (const type of ['compositionstart', 'compositionupdate', 'compositionend', 'beforeinput', 'input'])
          document.addEventListener(type, event => {
            if (!event.target.matches(${JSON.stringify(target)})) return;
            nativePptxModeImeTrace.push({ type, data: event.data, trusted: event.isTrusted,
              marked: event.target.hasAttribute('data-slide-text-composing') });
          }, { capture: true });
      })()`);
      const compose = async () => {
        await evaluate('nativePptxModeImeTrace.length = 0');
        await send('compose');
        const events = await trace();
        if (events.filter(event => event.type === 'compositionupdate').at(-1)?.data === 'hong wen') {
          await send('cancel');
          await until(async () => (await trace()).some(event => event.type === 'compositionend' && event.data === ''),
            'cancel and refocus after macOS drops the first key', nativeInputTimeout);
          await evaluate('nativePptxModeImeTrace.length = 0');
          await send('compose');
        }
        return until(async () => (await trace()).find(event => event.type === 'compositionupdate' && event.trusted
          && /zhong/u.test(event.data)), 'observe native unconfirmed Pinyin', nativeInputTimeout);
      };
      const provisional = await compose();
      assert.equal((await state()).cursor, base.cursor);
      assert.equal((await model()).text, title);
      await switchMode(read, edit);
      await until(async () => (await model()).text === completed, 'commit only the text confirmed before the mode change');
      assert.equal((await state()).cursor, base.cursor + 1);
      assert.equal((await state()).dirty, true);
      assert.equal(await evaluate(`Boolean(${ui(surface + ' [data-slide-inline-editor]')})`), false);
      const firstTrace = await trace();
      await shot('pptx-ui-037-read-view-after-cancelled-marked-text');
      await switchMode(edit, read);
      await until(() => evaluate(`Boolean(${ui(shape + '.office-active-object')})`), 'restore the authored title selection');
      await evaluate(`${ui(shape)}.focus({ preventScroll: true })`);
      await key('F2', 113);
      await until(() => evaluate(`document.activeElement === ${ui(target)} && window.getSelection().toString() === ${JSON.stringify(prefix)}`),
        'restore the selected range that preceded native composition', nativeInputTimeout);
      await compose();
      await send('confirm');
      const native = '中文' + completed.slice(prefix.length);
      await until(() => evaluate(`${ui(target)}.textContent === ${JSON.stringify(native)}`),
        'confirm Chinese in the restored logical character range', nativeInputTimeout);
      await switchMode(read, edit);
      await until(async () => (await model()).text === native, 'commit the confirmed native composition during the mode switch');
      assert.equal((await state()).cursor, base.cursor + 2);
      await switchMode(edit, read);
      for (const [label, expected] of [['撤销', completed], ['重做', native]]) {
        await hit(label, `.office-quick-actions button[aria-label="${label}"]:not(:disabled)`);
        await until(async () => (await model()).text === expected, 'replay the one confirmed native composition');
      }
      await saveDocument();
      await reopenSavedOffice(fixture, surface);
      assert.equal((await model()).text, native);
      const afterParts = unzipSync(readFileSync(source));
      assert.deepEqual(Object.keys(afterParts).sort(), Object.keys(beforeParts).sort());
      assert.deepEqual(Object.keys(afterParts).filter(part => !Buffer.from(afterParts[part]).equals(beforeParts[part])),
        [authored.partPath]);
      await hit('open the saved native editor', edit);
      await until(() => evaluate(`Boolean(${ui(read)})`), 'prepare the reopened presentation for playback');
      await hit('display the slideshow tab', '.document-ribbon [role=tab][aria-label="放映"]');
      await hit('play the saved presentation', '.document-ribbon button[aria-label="从头放映"]');
      const show = '.office-slideshow[open]';
      await until(() => evaluate(`${ui(show + ' [data-presentation-shape="' + shapeId + '"]')}?.textContent === ${JSON.stringify(native)}`),
        'paint the confirmed Chinese text in the actual presentation');
      await shot('pptx-ui-037-confirmed-native-text-in-show');
      await hit('close the actual slideshow', show + ' button[aria-label="关闭"]');
      copyFileSync(source, join(evidence, 'pptx-06-native-mode-switch-cold.pptx'));
      mark('mode-verified', { firstTrace, provisional, confirmedEvents: await trace(), baseline: base.cursor,
        source: authored.id, restoredRange: prefix, committed: native });
      passed('PPTX-UI-037 pending versus confirmed native macOS composition across editing and reading modes');
      return;
    }
    if (scenario === 'toolbar') {
      assert.ok(driver, 'the toolbar test requires the native input driver');
      await resize(1536, 950);
      await hit('show the editable Home font input', '.document-ribbon [data-office-tab="home"]');
      const getTitle = async () => (await info()).elements.find(node => node.id === shapeId);
      const fontStatus = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
      const authoredTitle = await getTitle();
      const fontBaseline = await fontStatus();
      const font = slideFormatInput('字体');
      const titleEditor = shape + ' > ' + inlineEditor;
      const selectedText = title.slice(0, 8);
      await hit('select the title to format its original first word', shape);
      await evaluate(`${ui(shape)}.focus()`);
      await key('F2', 113);
      await until(() => evaluate(`document.activeElement === ${ui(titleEditor)}`), 'enter the native title editor');
      await evaluate(selectSlideText(ui(titleEditor), 0, selectedText.length));
      await until(() => evaluate(`Boolean(${ui(font + ':not(:disabled)')}) && window.getSelection().toString() === ${JSON.stringify(selectedText)}`),
        'bind the font control to the first title word');
      await mouseClick(font);
      await evaluate(`(() => {
        const input = ${ui(font)};
        window.fontImeTrace = [];
        for (const type of ['compositionstart', 'compositionupdate', 'compositionend', 'keydown', 'beforeinput', 'input']) {
          input.addEventListener(type, event => fontImeTrace.push({ type, data: event.data, key: event.key,
            composing: event.isComposing, trusted: event.isTrusted, value: input.value, active: input === document.activeElement }));
        }
        input.select();
      })()`);
      await send('compose');
      await until(() => evaluate("fontImeTrace.some(event => event.type === 'compositionupdate' && event.trusted && event.data && event.active)"),
        'receive a trusted OS candidate in the toolbar input', nativeInputTimeout);
      assert.equal((await fontStatus()).cursor, fontBaseline.cursor);
      assert.deepEqual(await getTitle(), authoredTitle);
      await shot('pptx-ui-005-native-font-ime-marked');
      await send('cancel');
      await until(() => evaluate(`document.activeElement === ${ui(font)}
        && fontImeTrace.some(event => event.type === 'compositionend' && event.data === '')
        && fontImeTrace.some(event => event.type === 'keydown' && event.trusted && event.key === 'Escape' && event.composing)`),
        'cancel the native candidate inside the same toolbar input', nativeInputTimeout);
      assert.deepEqual(await getTitle(), authoredTitle);
      await evaluate(`${ui(font)}.select()`);
      await send('compose');
      await send('confirm');
      await until(() => evaluate(`${ui(font)}?.value === '中文' && document.activeElement === ${ui(font)}
        && fontImeTrace.some(event => event.type === 'input' && event.trusted && event.data === '中文')`),
        'confirm a native Chinese font name without changing slides', nativeInputTimeout);
      assert.equal((await fontStatus()).cursor, fontBaseline.cursor);
      assert.deepEqual(await getTitle(), authoredTitle);
      const trace = await evaluate('fontImeTrace');
      await key('Enter', 13);
      const fontApplied = async () => {
        const first = (await getTitle()).textBody.paragraphs[0].runs[0];
        return first.text === selectedText && first.fontFamily === '中文';
      };
      await until(fontApplied, 'apply the composed name only to the selected title word');
      await until(() => evaluate(`document.activeElement === ${ui(titleEditor)} && window.getSelection().toString() === ${JSON.stringify(selectedText)}`),
        'return to the same title word after applying the composed font');
      assert.equal((await fontStatus()).cursor, fontBaseline.cursor + 1);
      assert.equal((await getTitle()).text, authoredTitle.text);
      mark('font-applied', { selectedText, baseline: fontBaseline.cursor, trace });
      await hit('undo the one native font change', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await until(async () => !await fontApplied(), 'undo the composed font selection');
      await hit('redo the one native font change', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
      await until(fontApplied, 'redo the composed font selection');
      await saveDocument();
      await reopenSavedOffice(fixture, surface);
      assert.equal(await fontApplied(), true);
      assert.equal((await getTitle()).text, authoredTitle.text);
      copyFileSync(source, join(evidence, 'pptx-06-native-toolbar-font-cold.pptx'));
      mark('font-verified', { selectedText, text: authoredTitle.text, font: '中文', baseline: fontBaseline.cursor, trace });
      passed('PPTX-UI-005 native macOS composition and cancellation in the font input');
      return;
    }
    await hit('select the native title object', shape);
    const baseline = await state();
    const openInput = async phase => {
      if (driver) {
        await mousePoint(shape);
        const point = await evaluate(`(() => {
          const run = [...${ui(shape)}.querySelectorAll('[data-slide-text-offset]')].at(-1);
          const text = run.lastChild;
          const range = document.createRange();
          range.setStart(text, text.length - 1);
          range.setEnd(text, text.length);
          const rect = range.getBoundingClientRect();
          return { x: rect.left + rect.width * .8, y: rect.top + rect.height / 2 };
        })()`);
        await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
        await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
      } else {
        await evaluate(`${ui(shape)}.focus()`);
        await key('F2', 113);
      }
      await until(() => evaluate(`document.activeElement === ${ui(inlineEditor)}`), 'focus the real inline title editor');
      await evaluate(`(() => {
        window.nativePptxImeCapture?.abort();
        const capture = window.nativePptxImeCapture = new AbortController();
        window.nativePptxImeEvents = [];
        for (const type of ['compositionstart','compositionupdate','compositionend','beforeinput','input','keydown']) {
          document.addEventListener(type, event => {
            if (event.target?.matches(${JSON.stringify(inlineEditor)})) window.nativePptxImeEvents.push({
              type, data:event.data ?? null, inputType:event.inputType ?? null, key:event.key ?? null,
              isComposing: Boolean(event.isComposing), trusted: event.isTrusted,
            });
          }, { capture:true, signal:capture.signal });
        }
      })()`);
      mark(phase + '-ready', { fixture, shapeId, phase, previousTitle:title });
    };
    const assertDraftUnwritten = async () => {
      const current = await state();
      assert.equal(current.astRevision, baseline.astRevision);
      assert.equal(current.cursor, baseline.cursor);
      assert.deepEqual(readFileSync(source), original);
    };
    const trustedComposition = (event, type) => event.type === type && event.trusted === true;
    await openInput('cancel');
    await send('compose');
    const cancelDraft = await until(async () => {
      const trace = await events();
      return trace.some(event => trustedComposition(event, 'compositionupdate') && Boolean(event.data)) && trace;
    }, 'receive a real macOS composition', nativeInputTimeout);
    await assertDraftUnwritten();
    mark('cancel-composing', { trace:cancelDraft });
    await send('cancel');
    const canceled = await until(async () => {
      const trace = await events();
      const nativeEscape = trace.some(event => event.type === 'keydown' && event.trusted && event.key === 'Escape' && event.isComposing);
      const clearedMark = trace.some(event => trustedComposition(event,'compositionupdate') && event.data === '');
      const clearedInput = trace.some(event => event.type === 'input' && event.trusted && event.inputType === 'insertCompositionText'
        && (event.data === null || event.data === ''));
      return nativeEscape && clearedMark && clearedInput && trace.some(event => event.type === 'compositionend' && event.data === '') && trace;
    }, 'cancel the native marked text', nativeInputTimeout);
    mark('cancel-resolved', { trace:canceled });
    if (driver) await key('Escape', 27);
    await until(() => evaluate(`!${ui(inlineEditor)}`), 'leave the inline editor without changing the title', nativeInputTimeout);
    assert.equal((await info()).elements.find(node => node.id === shapeId).text, title);
    await assertDraftUnwritten();
    await shot('checklist-pptx-Mac-IME-cancel-keeps-title');
    passed('PPTX-E016');

    await openInput('confirm');
    if (driver) await call('Input.insertText', { text: ' ' });
    await send('compose');
    await send('confirm');
    let lastEventCount = 0;
    const confirmed = await until(async () => {
      const trace = await events();
      if (lastEventCount !== trace.length) {
        lastEventCount = trace.length;
        mark('confirm-observed', { trace, value:await evaluate(ui(inlineEditor) + '?.textContent') });
      }
      const ended = trace.some(event => event.type === 'compositionend' && event.data === '中文');
      const nativeInput = trace.some(event => event.type === 'input' && event.trusted && event.data === '中文');
      return ended && nativeInput && trace;
    }, 'commit the native Chinese composition candidate', nativeInputTimeout);
    assert.ok(confirmed.some(event => trustedComposition(event,'compositionstart')));
    assert.ok(confirmed.some(event => trustedComposition(event,'compositionupdate') && Boolean(event.data)));
    assert.equal(await evaluate(ui(inlineEditor) + '?.textContent'), expected);
    await assertDraftUnwritten();
    mark('confirm-resolved', { trace:confirmed, text:expected });
    if (driver) await commitSlideText(context);
    await until(async () => (await info()).elements.find(node => node.id === shapeId)?.text === expected,
      'commit the native title in one editable transaction', nativeInputTimeout);
    const after = await state();
    assert.equal(after.cursor, baseline.cursor + 1);
    assert.equal(after.astRevision, baseline.astRevision + 1);
    await saveDocument();
    const saved = unzipSync(readFileSync(source));
    assert.deepEqual(Object.keys(saved).sort(), Object.keys(beforeParts).sort());
    assert.deepEqual(Object.keys(saved).filter(part => !Buffer.from(saved[part]).equals(beforeParts[part])), [authored.partPath]);
    await reopenSavedOffice(fixture, surface);
    assert.equal((await info()).elements.find(node => node.id === shapeId).text, expected);
    copyFileSync(source, join(evidence, 'pptx-06-macos-ime-cold.pptx'));
    await shot('checklist-pptx-Mac-IME-confirm-cold-title');
    mark('verified', { canceled, confirmed, originalTitle:title, reopenedTitle:expected,
      changedParts:[authored.partPath], nativeRevision:after.astRevision });
    passed('PPTX-E015');

    if (driver) {
      await resize(1680, 970);
      await hit('edit the saved deck for native text-box input', '.document-mode[aria-label="编辑"]');
      await until(() => evaluate(`Boolean(${ui(surface)}?.querySelector('[data-slide-shape]'))`), 'load the editable slide');
      const beforeBox = await info();
      const beforeBoxIds = new Set(beforeBox.elements.map(node => node.id));
      const boxId = await activeDocument();
      const boxState = () => host.runtime.dispatch('document.status', { id: boxId });
      const boxBaseline = await boxState();
      const openBox = async () => {
        await hit('open insert commands for the text box', '.document-ribbon [role=tab][aria-label="插入"]');
        await hit('arm text box placement', '.document-ribbon button[aria-label="文本框"]');
        await mouseClick(surface);
        await until(() => evaluate(`document.activeElement === ${ui(placedBox)}`), 'focus the unconfirmed text box');
        await evaluate(`(() => {
          window.nativeTextBoxImeEvents = [];
          const editor = ${ui(placedBox)};
          for (const type of ['compositionstart', 'compositionupdate', 'compositionend', 'beforeinput', 'input', 'keydown', 'blur']) {
            editor.addEventListener(type, event => nativeTextBoxImeEvents.push({
              type, data: event.data, trusted: event.isTrusted, inputType: event.inputType, key: event.key, isComposing: event.isComposing,
              related: event.relatedTarget?.nodeName,
            }));
          }
        })()`);
        await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
      };
      const placedBox = surface + ' [data-slide-text-placement] ' + inlineEditor;
      const traceBox = () => evaluate('window.nativeTextBoxImeEvents');
      const newBox = async () => (await info()).elements.find(node => !beforeBoxIds.has(node.id) && node.textBox);
      await openBox();
      await send('compose');
      await until(async () => (await traceBox()).some(event => event.trusted && event.type === 'compositionupdate' && Boolean(event.data)),
        'observe actual marked text in the new box', nativeInputTimeout);
      mark('text-box-before-cancel', { trace: await traceBox(), value: await evaluate(ui(placedBox) + '?.textContent') });
      await shot('pptx-082-native-mac-ime-marked');
      await send('cancel');
      const boxCanceled = await until(async () => {
        const trace = await traceBox();
        const escape = trace.some(event => event.trusted && event.key === 'Escape' && event.isComposing);
        const cleared = trace.some(event => event.trusted && event.type === 'compositionupdate' && event.data === '');
        return escape && cleared && trace.some(event => event.type === 'compositionend' && event.data === '') && trace;
      }, 'cancel the marked text in the unconfirmed box', nativeInputTimeout).catch(async error => {
        mark('text-box-cancel-not-observed', { trace: await traceBox(), focus: await evaluate(`({
          editor: document.activeElement === ${ui(placedBox)}, composing: ${ui(placedBox)}?.hasAttribute('data-slide-text-composing'),
          activeLayer: document.querySelector('.overlay-layer:last-child')?.textContent,
        })`) });
        throw error;
      });
      if (await evaluate(`document.activeElement === ${ui(placedBox)}`)) await key('Escape', 27);
      await until(() => evaluate(`!${ui(surface + ' [data-slide-text-placement]')}`), 'remove the canceled box');
      assert.equal((await boxState()).cursor, boxBaseline.cursor);
      assert.equal(await newBox(), undefined);
      await openBox();
      await send('compose');
      await send('confirm');
      await until(() => evaluate(`${ui(placedBox)}?.textContent === '中文'`), 'confirm actual Chinese in the placed text box', nativeInputTimeout);
      const boxConfirmed = await traceBox();
      assert.ok(boxConfirmed.some(event => event.trusted && event.type === 'input' && event.data === '中文'));
      assert.ok(boxConfirmed.some(event => event.type === 'compositionend' && event.data === '中文'));
      assert.equal(await newBox(), undefined);
      assert.equal((await boxState()).cursor, boxBaseline.cursor);
      await shot('pptx-082-native-mac-ime-before-box-commit');
      await commitSlideText(context);
      await until(async () => (await newBox())?.text === '中文', 'create the native text box with one commit');
      assert.equal((await boxState()).cursor, boxBaseline.cursor + 1);
      await hit('undo the new Chinese text box', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await until(async () => !await newBox(), 'undo the new box and its Chinese text together');
      await hit('redo the new Chinese text box', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
      await until(async () => (await newBox())?.text === '中文', 'redo the box and the confirmed Chinese text');
      await saveDocument();
      await reopenSavedOffice(fixture, surface);
      const reopenedBox = await newBox();
      assert.equal(reopenedBox.text, '中文');
      copyFileSync(source, join(evidence, 'pptx-06-macos-ime-text-box-cold.pptx'));
      mark('text-box-verified', { shapeId: reopenedBox.id, canceled: boxCanceled, confirmed: boxConfirmed, text: reopenedBox.text });
      passed('PPTX-082 native macOS text box creation and cancellation');

      await resize(1560, 970);
      await hit('edit the saved presentation', '.document-mode[aria-label="编辑"]');
      await until(() => evaluate(`Boolean(${ui(surface)}?.querySelector('[data-slide-shape]'))`),
        'mount the reopened presentation in edit mode');
      await hit('open the presentation insert tools', '.document-ribbon [role=tab][aria-label="插入"]');
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
      const tableAction = '.document-ribbon button[aria-label="表格"]';
      await until(() => evaluate(`Boolean(${ui(tableAction)})`), 'paint the insertion tools');
      if (await evaluate(`Boolean(${ui(tableAction)}?.closest('[inert]'))`)) {
        const compact = '.document-ribbon [data-office-group="compact"] button[aria-label="表格与图表"]';
        if (await evaluate(`Boolean(${ui(compact)})`)) await hit('open the folded table and chart group', compact);
        else {
          await hit('open the remaining insertion controls', '.document-ribbon button[aria-label="更多功能组"]:not([hidden])');
          await hit('open the table and chart group', '[role=menuitem][aria-label="表格与图表"]');
        }
        await hit('open the table grid', '.office-group-popup button[aria-label="表格"]');
      } else await hit('open the table grid', tableAction);
      await hit('choose drag placement', '.office-slide-table-picker button[aria-label="绘制表格"]');
      await hit('choose a two by two table', '.office-slide-table-choice[data-rows="2"][data-columns="2"]');
      await until(() => evaluate('Boolean(document.querySelector(".document-body[data-slide-draw-tool=table]"))'),
        'arm native table placement before measuring the real canvas');
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
      const point = await mousePoint(surface);
      const covered = await evaluate(`document.elementFromPoint(${point.x}, ${point.y})
        ?.closest('[data-slide-shape]')?.dataset.slideShape`);
      assert.ok(covered, 'the actual placement click overlaps an existing drawing');
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
      const firstCell = 'td[data-slide-cell$=":0:0"]' + inlineEditor;
      try {
        await until(() => evaluate(`document.activeElement.matches(${JSON.stringify(firstCell)})`),
          'focus the true first cell without a second click');
      } catch (cause) {
        await shot('pptx-114-native-mac-placement-focus-failed');
        const focus = await evaluate(`({ active: document.activeElement?.outerHTML.slice(0, 180),
          tool: document.querySelector('.document-body')?.dataset.slideDrawTool,
          page: ${ui(surface)}?.dataset,
          tables: document.querySelectorAll('.document-body [data-slide-cell]').length,
          notice: document.querySelector('#notice')?.textContent })`);
        throw new Error(JSON.stringify({ point, focus, nativeTables: (await info()).elements.filter(node => node.type === 'table').length }), { cause });
      }
      await evaluate(`(() => {
        window.nativeTableImeEvents = [];
        ${ui(firstCell)}.addEventListener('input', event => nativeTableImeEvents.push({
          data: event.data, trusted: event.isTrusted, inputType: event.inputType,
        }));
      })()`);
      const docId = await activeDocument();
      const inserted = (await info()).elements.find(node => node.type === 'table');
      assert.ok(inserted);
      const table = async () => (await info()).elements.find(node => node.id === inserted.id);
      const current = () => host.runtime.dispatch('document.status', { id: docId });
      const beforeText = await current();
      await send('compose');
      await until(() => evaluate('nativeTableImeEvents.some(event => event.trusted && /zhong/u.test(event.data))'),
        'observe marked Pinyin in the placed table cell', nativeInputTimeout);
      await shot('pptx-114-native-mac-ime');
      await send('confirm');
      await until(() => evaluate(`${ui(firstCell)}?.textContent === '中文'`), 'confirm real Chinese text in the first cell', nativeInputTimeout);
      assert.equal((await current()).cursor, beforeText.cursor);
      assert.equal((await table()).rows[0].cells[0].text, '');
      await key('Tab', 9);
      await until(() => evaluate(`document.activeElement.matches('td[data-slide-cell$=":0:1"]${inlineEditor}')`),
        'commit native text and tab to the next cell');
      assert.equal((await table()).rows[0].cells[0].text, '中文');
      assert.equal((await current()).cursor, beforeText.cursor + 1);
      const tableTrace = await evaluate('nativeTableImeEvents');
      assert.ok(tableTrace.some(event => event.trusted && event.data === '中文'));
      await key('Escape', 27);
      await hit('undo the single native table edit', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await until(async () => (await table()).rows[0].cells[0].text === '', 'undo the entered text');
      await hit('redo the single native table edit', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
      await until(async () => (await table()).rows[0].cells[0].text === '中文', 'redo the entered text');
      await saveDocument();
      await reopenSavedOffice(fixture, surface);
      assert.equal((await table()).rows[0].cells[0].text, '中文');
      copyFileSync(source, join(evidence, 'pptx-06-macos-ime-table-cold.pptx'));
      mark('table-verified', { shapeId: inserted.id, coveredShapeId: covered, trace: tableTrace, text: '中文' });
      passed('PPTX-114 native macOS table input');

      await toggleMax(false);
      await openOffice(mixedFixture, surface);
      await hit('edit the mixed-script specimen', '.document-mode[aria-label="编辑"]');
      const mixed = async () => (await info()).elements.find(node => node.name === 'Working note');
      const beforeMixed = await mixed();
      const mixedId = await activeDocument();
      const mixedState = () => host.runtime.dispatch('document.status', { id: mixedId });
      const initialState = await mixedState();
      const mixedOwner = surface + ' [data-slide-shape=' + JSON.stringify(beforeMixed.id) + ']';
      const mixedEditor = mixedOwner + ' > ' + inlineEditor;
      const profiles = selector => evaluate(`(() => [...${ui(selector)}.querySelectorAll('[data-slide-text-offset]')].map(span => {
        const style = getComputedStyle(span);
        return { font: style.fontFamily, size: style.fontSize, weight: style.fontWeight, slope: style.fontStyle,
          ink: style.color, decorations: style.textDecorationLine };
      }))()`);
      await until(() => evaluate('Boolean(' + ui(mixedOwner) + ')'), 'mount the authored mixed-script object');
      const priorStyles = await profiles(mixedOwner);
      const glyph = await evaluate(`(() => {
        const run = ${ui(mixedOwner)}.querySelectorAll('[data-slide-text-offset]')[1];
        const range = document.createRange();
        range.setStart(run.firstChild, 0);
        range.setEnd(run.firstChild, 1);
        const rect = range.getBoundingClientRect();
        return { x: rect.left + .85 * rect.width, y: rect.top + rect.height / 2 };
      })()`);
      await call('Page.bringToFront');
      await call('Input.dispatchMouseEvent', { ...glyph, type: 'mousePressed', button: 'left', buttons: 1, clickCount: 1 });
      await call('Input.dispatchMouseEvent', { ...glyph, type: 'mouseReleased', button: 'left', clickCount: 1 });
      await until(() => evaluate(`document.hasFocus() && document.activeElement === ${ui(mixedEditor)}
        && window.getSelection().anchorOffset === 1`), 'focus directly on the second styled run');
      const position = beforeMixed.textBody.paragraphs[0].runs[0].text.length + 1;
      await evaluate(`window.mixedImeTrace = [];
        for (const type of ['compositionstart', 'compositionupdate', 'compositionend', 'keydown', 'input']) {
          document.addEventListener(type, event => {
            if (!event.target.matches(${JSON.stringify(mixedEditor)})) return;
            const selected = window.getSelection();
            const range = selected.rangeCount ? selected.getRangeAt(0) : undefined;
            mixedImeTrace.push({ type, data: event.data, key: event.key, trusted: event.isTrusted,
              caret: range?.getBoundingClientRect().toJSON() });
          }, { capture: true });
        }`);
      await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
      await send('compose');
      const markText = await evaluate("mixedImeTrace.filter(event => event.type === 'compositionupdate').at(-1)?.data");
      if (markText === 'hong wen') {
        await send('cancel');
        await until(() => evaluate("mixedImeTrace.some(event => event.type === 'compositionend' && event.data === '')"),
          'restore the caret after macOS drops the first Pinyin keystroke', nativeInputTimeout);
        await send('compose');
      }
      const provisional = await until(() => evaluate('mixedImeTrace.find(entry => entry.trusted && /zhong/u.test(entry.data))'),
        'compose real Pinyin among authored character styles', nativeInputTimeout).catch(async error => {
        mark('mixed-not-observed', { trace: await evaluate('mixedImeTrace'), draft: await evaluate(ui(mixedEditor) + '?.textContent'),
          focused: await evaluate('document.hasFocus()') });
        throw error;
      });
      assert.deepEqual(await profiles(mixedEditor), priorStyles);
      assert.equal((await mixedState()).cursor, initialState.cursor);
      await shot('pptx-111-mixed-macos-ime-provisional');
      await send('confirm');
      const value = beforeMixed.text.slice(0, position) + '中文' + beforeMixed.text.slice(position);
      await until(() => evaluate(`${ui(mixedEditor)}?.querySelectorAll('.slide-text-paragraph')[0]?.textContent.includes('S中文A')`),
        'confirm the mixed-run composition at the original location', nativeInputTimeout);
      await commitSlideText(context);
      await until(async () => (await mixed()).text === value, 'commit native IME text among mixed style runs');
      assert.equal((await mixedState()).cursor, initialState.cursor + 1);
      assert.deepEqual((await mixed()).textBody.paragraphs[0].runs.map(({ text, ...format }) => format),
        beforeMixed.textBody.paragraphs[0].runs.map(({ text, ...format }) => format));
      await hit('undo the one mixed-style IME transaction', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
      await until(async () => (await mixed()).text === beforeMixed.text, 'undo the one mixed-style IME change');
      await hit('redo the one mixed-style IME transaction', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
      await until(async () => (await mixed()).text === value, 'redo the mixed-style IME change');
      await saveDocument();
      await reopenSavedOffice(mixedFixture, surface);
      assert.equal((await mixed()).text, value);
      assert.deepEqual((await mixed()).textBody.paragraphs[0].runs.map(({ text, ...format }) => format),
        beforeMixed.textBody.paragraphs[0].runs.map(({ text, ...format }) => format));
      await shot('pptx-111-mixed-macos-ime-reopened');
      copyFileSync(join(project, mixedFixture), join(evidence, 'pptx-21-mixed-macos-ime-cold.pptx'));
      mark('mixed-verified', { text: value, style: priorStyles, provisional, trace: await evaluate('mixedImeTrace') });
      passed('PPTX-111 native IME preserves mixed slide runs');

    }
  } finally {
    if (driver?.exitCode === null && driver.signalCode === null) driver.stdin.end('stop\n');
    await stopped;
    messages?.close();
  }
}
