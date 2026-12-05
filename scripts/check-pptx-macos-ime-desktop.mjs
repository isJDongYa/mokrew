import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { unzipSync } from 'fflate';

const fixture = 'pptx-06-embedded-pictures-and-links.pptx';
const title = 'Embedded artwork and links';
const expected = title + ' 中文';
const surface = '.slide-surface[data-document-page="1"]:not([hidden])';
const inlineEditor = 'textarea.document-inline-input';
const nativeInputTimeout = 180_000;
export const pptxMacImeFixtures = [fixture];

export async function checkPptxMacImeDesktop(context) {
  const { desktopPid, project, host, activeDocument, openOffice, reopenSavedOffice,
    hit, evaluate, call, until, ui, shot, saveDocument, passed } = context;
  assert.equal(process.platform, 'darwin');
  assert.ok(process.env.MOKREW_PPTX_NATIVE_IME_DIR);
  const evidence = resolve(process.env.MOKREW_PPTX_NATIVE_IME_DIR);
  mkdirSync(evidence, { recursive: true });
  const mark = (phase, value) => writeFileSync(join(evidence, phase + '.json'), JSON.stringify({ desktopPid, ...value }, null, 2) + '\n');
  const events = () => evaluate('window.nativePptxImeEvents');
  const source = join(project, fixture);
  const original = readFileSync(source);
  const beforeParts = unzipSync(original);
  await openOffice(fixture, surface);
  await hit('enter the native presentation editor', '.document-mode[aria-label="编辑"]');
  await call('Page.bringToFront');
  await until(() => evaluate('document.hasFocus()'), 'give the isolated window OS keyboard focus', nativeInputTimeout);
  const id = await activeDocument();
  const info = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0];
  const state = () => host.runtime.dispatch('document.status', { id });
  const authored = await info();
  const shapeId = authored.elements.find(shape => shape.text === title)?.id;
  assert.ok(shapeId);
  const shape = surface + ' [data-slide-shape=' + JSON.stringify(shapeId) + ']';
  await hit('select the native title object', shape);
  const baseline = await state();
  const openInput = async phase => {
    await evaluate(`${ui(shape)}.focus()`);
    for (const type of ['keyDown','keyUp']) {
      await call('Input.dispatchKeyEvent', { type, key:'F2', code:'F2', windowsVirtualKeyCode:113 });
    }
    await until(() => evaluate(`document.activeElement === ${ui(inlineEditor)}`), 'focus the real inline title editor');
    await evaluate(`(() => {
      const editor = ${ui(inlineEditor)};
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
      editor.setSelectionRange(editor.value.length,editor.value.length);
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
  const cancelDraft = await until(async () => {
    const trace = await events();
    return trace.some(event => trustedComposition(event, 'compositionupdate') && Boolean(event.data)) && trace;
  }, 'receive a real macOS composition', nativeInputTimeout);
  await assertDraftUnwritten();
  mark('cancel-composing', { trace:cancelDraft });
  const canceled = await until(async () => {
    const trace = await events();
    const nativeEscape = trace.some(event => event.type === 'keydown' && event.trusted && event.key === 'Escape' && event.isComposing);
    const clearedMark = trace.some(event => trustedComposition(event,'compositionupdate') && event.data === '');
    const clearedInput = trace.some(event => event.type === 'input' && event.trusted && event.inputType === 'insertCompositionText'
      && (event.data === null || event.data === ''));
    return nativeEscape && clearedMark && clearedInput && trace.some(event => event.type === 'compositionend' && event.data === '') && trace;
  }, 'cancel the native marked text', nativeInputTimeout);
  mark('cancel-resolved', { trace:canceled });
  await until(() => evaluate(`!${ui(inlineEditor)}`), 'leave the inline editor without changing the title', nativeInputTimeout);
  assert.equal((await info()).elements.find(node => node.id === shapeId).text, title);
  await assertDraftUnwritten();
  await shot('checklist-pptx-Mac-IME-cancel-keeps-title');
  passed('PPTX-E016');

  await openInput('confirm');
  let lastEventCount = 0;
  const confirmed = await until(async () => {
    const trace = await events();
    if (lastEventCount !== trace.length) {
      lastEventCount = trace.length;
      mark('confirm-observed', { trace, value:await evaluate(ui(inlineEditor) + '?.value') });
    }
    const ended = trace.some(event => event.type === 'compositionend' && event.data === '中文');
    const nativeInput = trace.some(event => event.type === 'input' && event.trusted && event.data === '中文');
    return ended && nativeInput && trace;
  }, 'commit the native Chinese composition candidate', nativeInputTimeout);
  assert.ok(confirmed.some(event => trustedComposition(event,'compositionstart')));
  assert.ok(confirmed.some(event => trustedComposition(event,'compositionupdate') && Boolean(event.data)));
  assert.equal(await evaluate(ui(inlineEditor) + '?.value'), expected);
  await assertDraftUnwritten();
  mark('confirm-resolved', { trace:confirmed, text:expected });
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
}
