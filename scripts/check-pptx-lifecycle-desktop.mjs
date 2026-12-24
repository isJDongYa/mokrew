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
import { chmodSync, closeSync, copyFileSync, existsSync, mkdirSync, openSync, readFileSync, statSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { unzipSync } from 'fflate';

const source = 'pptx-36-dispatch-package.pptx';
const external = 'pptx-37-strict-channel-survey.pptx';
const copyName = 'pptx-36-dispatch-package-draft.pptx';
const mainSlide = 'package/hall/inspection.xml';
const title = 'Dock transfer inspection';
const initialDraft = 'Await native approval for dock transfer';
const revisedDraft = 'Native draft remains editable after the save conflict';
const competingText = 'The other session saved a verified dispatch';
const latestCompetingText = 'The other session saved a second verified dispatch';
const otherTitle = 'Strict channel survey';
const otherDraft = 'East channel draft in the second same-name file';
const surface = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const first = surface(1);
const ribbon = '.document-ribbon:not([hidden])';
const home = ribbon + ' [role=tab][aria-label="开始"]';
const editMode = '.document-mode[aria-label="编辑"]';
const saveButton = '.office-quick-actions button[aria-label="保存"]';
const gate = '.pptx-draft-gate';
const conflict = '.pptx-save-conflict[open]';
const treeRow = path => '.file-row[data-path=' + JSON.stringify(path) + ']';
const tab = path => '.tab button.title[title=' + JSON.stringify(path) + ']';
const zoom = '.slide-zoom-controls input[data-zoom]';

export const pptxLifecycleFixtures = [source, external];

export async function checkPptxLifecycleDesktop(context) {
  const { host, project, activeDocument, openOffice, reopenSavedOffice, saveDocument, evaluate, valueOf, ui, click, hit,
    toggleMax, resize, waitForForm, until, shot, readable, passed, savedChecklistSamples, mouseClick } = context;
  const wait = (selector, description) => until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
  const gone = (selector, description) => until(() => evaluate('!' + ui(selector)), description);
  const seen = (selector, text) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(text) + ')'), 'render ' + text);
  const status = id => host.runtime.dispatch('document.status', { id });
  const path = join(project, source);
  const alternatePath = join(project, 'East channel', source);
  const target = join(project, copyName);
  const saveEvidence = name => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(target, join(savedChecklistSamples, name));
  };
  mkdirSync(dirname(alternatePath), { recursive: true });
  copyFileSync(join(project, external), alternatePath);
  const original = readFileSync(path);
  const originalAlternate = readFileSync(alternatePath);
  const workspace = host.runtime.snapshot().workspaces.find(item => item.path === project);
  assert.ok(workspace);
  const switchChat = async name => {
    const session = host.runtime.snapshot().sessions.find(item => item.name === name);
    assert.ok(session);
    const row = '[data-session=' + JSON.stringify(session.id) + '] .tree-label';
    if (!(await evaluate('Boolean(' + ui(row) + ')'))) await hit('show the real conversation tree', '#activity [data-rail-view=sessions]');
    await hit('switch to ' + name, row);
    await until(() => evaluate(ui('[data-window=session] .window-title') + '?.textContent === ' + JSON.stringify(name)),
      'show ' + name + ' in its own workspace');
    return session.id;
  };
  const showFiles = async () => {
    const picker = 'select[aria-label="文件工作区"]';
    if (!(await evaluate('Boolean(' + ui(picker) + ')'))) await hit('show the Files panel', '#activity [data-rail-view=files]');
    await wait(picker, 'the Files workspace picker is displayed');
    await valueOf(picker, workspace.id);
  };
  const activate = path => hit('activate the native presentation at ' + path, tab(path));
  const edit = async () => {
    if (await evaluate('Boolean(' + ui(editMode) + ')')) await hit('start editing the native presentation', editMode);
    await wait(home, 'show the native slide ribbon');
  };
  const replace = async (from, to) => {
    await edit();
    await hit('open slide editing controls', home);
    await hit('open native slide text replacement', ribbon + ' button[aria-label="替换文字"]');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      const [search, replacement] = form.querySelectorAll('input');
      search.value = ${JSON.stringify(from)};
      replacement.value = ${JSON.stringify(to)};
      form.requestSubmit();
    })()`);
    await waitForForm();
    await seen(first, to);
  };
  const pickShape = async phrase => {
    const key = await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(first + ' [data-slide-shape]')}))
      .find(item => item.textContent.trim() === ${JSON.stringify(phrase)})?.dataset.slideShape`), 'find the editable shape holding ' + phrase);
    const shape = first + ' [data-slide-shape=' + JSON.stringify(key) + ']';
    await hit('select the native shape', shape);
    await wait(shape + '.office-active-object', 'draw selected native shape');
    return shape;
  };
  const command = (id, from, to) => ({ id, command: { kind: 'presentation.replaceText', slideId: '256', search: from, replacement: to } });

  await resize(1540, 960);
  const originalSession = await switchChat('Desktop fixture session');
  await showFiles();
  await openOffice(source, first);
  await seen(first, title);
  const id = await activeDocument();
  if (process.env.MOKREW_PPTX_LIFECYCLE_CASE === 'saveRevision') {
    const rpc = (action, args = {}) => host.runtime.dispatch(action, {
      workspace: workspace.id, session: originalSession, id, ...args,
    });
    await edit();
    await replace(title, initialDraft);
    const documents = host.runtime.tree.startById('mokrew.documents');
    const files = documents.files;
    const savedFirst = 'concurrent-first-persisted.pptx';
    let queued;
    try {
      documents.files = {
        ...files,
        atomicWrite(destination, bytes, mode) {
          files.atomicWrite(destination, bytes, mode);
          if (destination === path && !queued) {
            queued = documents.command(id, command(id, initialDraft, revisedDraft));
          }
        },
      };
      const checkpoint = await rpc('document.save');
      assert.ok(queued);
      const live = await queued;
      assert.equal(live.cleanCursor, checkpoint.cursor);
      assert.equal(live.dirty, true);
      copyFileSync(path, join(project, savedFirst));
    } finally {
      documents.files = files;
    }
    await toggleMax(false);
    await showFiles();
    await openOffice(savedFirst, first);
    await seen(first, initialDraft);
    await shot('checklist-pptx-lifecycle-concurrent-first-save');
    await activate(path);
    await seen(first, revisedDraft);
    await rpc('document.save');
    await reopenSavedOffice(source, first);
    await seen(first, revisedDraft);
    await shot('checklist-pptx-lifecycle-concurrent-second-save');
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive: true });
      copyFileSync(join(project, savedFirst), join(savedChecklistSamples, 'pptx-36-first-concurrent-save.pptx'));
      copyFileSync(path, join(savedChecklistSamples, 'pptx-36-second-concurrent-save.pptx'));
    }
    await toggleMax(false);
    passed('PPTX-C010');
    return;
  }
  const initial = await status(id);
  await replace(title, initialDraft);
  await readable('switch to the real read-only preview while the draft remains unsaved');
  await seen(first, initialDraft);
  assert.deepEqual(readFileSync(path), original);
  assert.equal((await status(id)).dirty, true);
  await seen('.editor-status .slide-dirty-status:not([hidden])', '未保存');
  passed('PPTX-E011', 'PPTX-E028');
  await edit();
  const originalSelection = await pickShape(initialDraft);
  await wait(zoom, 'show the editor footer slide zoom');
  await valueOf(zoom, '123%');

  const close = '.editor-close-dialog[open]';
  await hit('request close with an unsaved PPTX draft', tab(path) + ' ~ .tab-close');
  await wait(close, 'choose how to close the dirty native presentation');
  await wait(close + ' button[aria-label="保存并关闭"]', 'show the save and close option');
  await wait(close + ' button[aria-label="放弃"]', 'show the discard option');
  await hit('cancel the close to retain current edits', close + ' button[aria-label="取消"]');
  await seen(first, initialDraft);
  await shot('checklist-pptx-lifecycle-dirty-close-choices');
  passed('PPTX-E023');

  await toggleMax(false);
  await showFiles();
  await hit('expand the other presentation directory', treeRow(dirname(alternatePath)));
  await hit('open the strict presentation with the same basename', treeRow(alternatePath));
  await seen(first, otherTitle);
  const second = await activeDocument();
  assert.notEqual(second, id);
  await replace(otherTitle, otherDraft);
  const alternateSelection = await pickShape(otherDraft);
  await wait(zoom, 'show the independent slide zoom');
  await valueOf(zoom, '87%');
  await activate(path);
  await seen(first, initialDraft);
  assert.equal(await activeDocument(), id);
  await wait(originalSelection + '.office-active-object', 'restore first native shape selection');
  assert.equal(await evaluate(ui(zoom) + '.value'), '123%');
  await activate(alternatePath);
  await seen(first, otherDraft);
  assert.equal(await activeDocument(), second);
  await wait(alternateSelection + '.office-active-object', 'restore second native shape selection');
  assert.equal(await evaluate(ui(zoom) + '.value'), '87%');
  assert.deepEqual(readFileSync(alternatePath), originalAlternate);
  await shot('checklist-pptx-lifecycle-same-name-isolation');
  passed('PPTX-V125');

  await evaluate(`(() => {
    const fetchOriginal = window.fetch;
    const record = window.pptxPreviewDelay = { held: false, aborted: false, delivered: false, restore: () => { window.fetch = fetchOriginal; } };
    window.fetch = async (url, options) => {
      const data = url === '/api/action' && typeof options?.body === 'string' && JSON.parse(options.body);
      if (data?.action !== 'document.preview' || data.args.id !== ${JSON.stringify(id)} || record.held) return fetchOriginal(url, options);
      const result = await fetchOriginal(url, options);
      record.held = true;
      options.signal?.addEventListener('abort', () => { record.aborted = true }, { once: true });
      return new Promise(resolve => { record.release = () => { record.delivered = true; resolve(result) } });
    };
  })()`);
  try {
    await activate(path);
    await until(() => evaluate('window.pptxPreviewDelay.held'), 'hold a completed response for the first slide draft');
    await activate(alternatePath);
    await seen(first, otherDraft);
    await until(() => evaluate('window.pptxPreviewDelay.aborted'), 'discard the inactive presentation render request');
    await evaluate('window.pptxPreviewDelay.release()');
    await until(() => evaluate('window.pptxPreviewDelay.delivered'), 'deliver the stale response after switching to the second presentation');
    await seen(first, otherDraft);
    assert.equal(await activeDocument(), second);
    assert.equal(await evaluate(ui(first) + '.textContent.includes(' + JSON.stringify(initialDraft) + ')'), false);
    passed('PPTX-V126');
  } finally {
    await evaluate('window.pptxPreviewDelay.release?.(); window.pptxPreviewDelay.restore(); delete window.pptxPreviewDelay;');
  }

  const competingSession = await switchChat('Desktop second session');
  await gone(tab(path), 'the other conversation cannot see the unsaved original tab');
  await switchChat('Desktop fixture session');
  if (!(await evaluate('Boolean(' + ui(tab(path)) + ')'))) await hit('show the Editor dock', '#activity [data-rail-view=editor]');
  await activate(path);
  await seen(first, initialDraft);
  assert.equal(await activeDocument(), id);
  assert.ok((await status(id)).dirty);
  passed('PPTX-E024');

  const rivalScope = { workspace: workspace.id, session: competingSession };
  const rival = await host.runtime.dispatch('document.open', { ...rivalScope, path });
  assert.notEqual(rival.id, id);
  await host.runtime.dispatch('document.mode', { ...rivalScope, id: rival.id, edit: true });
  await host.runtime.dispatch('document.command', { ...rivalScope, revision: (await host.runtime.dispatch('document.status', { ...rivalScope, id: rival.id })).revision, ...command(rival.id, title, competingText) });
  await host.runtime.dispatch('document.save', { ...rivalScope, id: rival.id });
  await activate(alternatePath);
  await seen(first, otherDraft);
  await activate(path);
  await wait(gate + ' button[aria-label="打开本地草稿"]', 'verify the source file version before rendering persisted local data');
  assert.equal(await evaluate('!' + ui(first)), true);
  assert.equal((await status(id)).version, initial.version);
  await evaluate('window.pptxFirstDraftGate = ' + ui(gate));
  await host.runtime.dispatch('document.command', { ...rivalScope, revision: (await host.runtime.dispatch('document.status', { ...rivalScope, id: rival.id })).revision, ...command(rival.id, competingText, latestCompetingText) });
  await host.runtime.dispatch('document.save', { ...rivalScope, id: rival.id });
  const winningDisk = readFileSync(path);
  await hit('acknowledge the first observed changed disk version', gate + ' button[aria-label="打开本地草稿"]');
  await until(() => evaluate('Boolean(' + ui(gate) + ' && ' + ui(gate) + ' !== window.pptxFirstDraftGate)'),
    'detect a second disk revision before restoring the draft');
  assert.equal(await evaluate('!' + ui(first)), true);
  await shot('checklist-pptx-lifecycle-source-guard');
  await hit('open the retained local draft against the newer version', gate + ' button[aria-label="打开本地草稿"]');
  await evaluate('delete window.pptxFirstDraftGate');
  await seen(first, initialDraft);
  assert.deepEqual(readFileSync(path), winningDisk);
  passed('PPTX-E022');

  await mouseClick(saveButton);
  await wait(conflict, 'open the native PPTX disk conflict dialog');
  await seen(first, initialDraft);
  assert.deepEqual(readFileSync(path), winningDisk);
  await mouseClick(conflict + ' button[aria-label="取消"]');
  await until(() => evaluate(`document.activeElement === ${ui(saveButton)}`), 'return to the native Save command after dismissing the conflict');
  assert.deepEqual(readFileSync(path), winningDisk);
  await replace(initialDraft, revisedDraft);
  assert.equal((await status(id)).dirty, true);
  await hit('choose a safe destination for the updated draft', saveButton);
  await hit('save the native draft as a sibling PPTX', conflict + ' button[aria-label="另存演示文稿草稿"]');
  const picker = '.path-picker[open]';
  await wait(picker + ' .path-picker-accept:not(:disabled)', 'editable save path picker with a distinct native name');
  assert.equal(await evaluate(ui(picker + ' .path-picker-details input') + '.value'), copyName);
  await click(picker + ' .path-picker-accept:not(:disabled)');
  await until(async () => existsSync(target) && (await status(id)).path === target && !(await status(id)).dirty, 'save the editable conflict draft to its chosen path');
  assert.deepEqual(readFileSync(path), winningDisk);
  const savedDraft = readFileSync(target);
  assert.match(Buffer.from(unzipSync(savedDraft)[mainSlide]).toString(), new RegExp(revisedDraft, 'u'));
  await shot('checklist-pptx-lifecycle-recovered-by-save-as');
  saveEvidence('pptx-36-saved-conflict-copy.pptx');
  passed('PPTX-E021', 'PPTX-V128');

  if (await evaluate('document.querySelectorAll(".dock").length === 1')) await toggleMax(false);
  await showFiles();
  const closePrior = [
    tab(target) + ' ~ .tab-close',
    tab(path) + ' ~ .tab-close',
  ].join(', ');
  if (await evaluate('Boolean(' + ui(closePrior) + ')')) {
    await click(closePrior);
    await gone(closePrior, 'close the previous native editor after saving the independent copy');
  }
  await host.runtime.dispatch('document.discard', { id });
  await openOffice(copyName, first);
  await seen(first, revisedDraft);
  await edit();
  const sharedId = await activeDocument();
  const agentScope = { session: originalSession, workspace: workspace.id };
  const scopedDocument = await host.runtime.dispatch('document.open', { ...agentScope, path: target });
  assert.notEqual(scopedDocument.id, sharedId);
  await host.runtime.dispatch('document.mode', { ...agentScope, id: scopedDocument.id, edit: true });
  const read = async pptx => {
    let result = await host.runtime.dispatch('tool.invoke', {
      ...agentScope, name: 'document_read', input: { id: scopedDocument.id, pptx },
    });
    if (result.detailResource) result = JSON.parse(host.runtime.resources.bytes(result.detailResource).toString());
    assert.equal(result.ok, true);
    const reply = JSON.parse(result.text);
    assert.equal(reply.content.kind, 'pptx.ast-selection');
    return reply;
  };
  const [model, page] = await Promise.all([read({ scope: 'slides' }), read({ scope: 'slide', page: 1 })]);
  assert.equal(model.document.id, scopedDocument.id);
  assert.equal(page.document.revision, model.document.revision);
  assert.ok(page.content.pptx.shapes.items.some(element => element.text === revisedDraft));
  const { items: slides, total } = model.content.pptx.slides;
  const newSlide = String(Math.max(...slides.map(slide => Number(slide.slideId))) + 1);
  const input = { id: scopedDocument.id, revision: model.document.revision, command: { kind: 'document.batch', commands: [
    { kind: 'presentation.addSlide', position: total, name: 'Dispatch native sign-off' },
    { kind: 'presentation.setSlideBackground', slideId: newSlide, background: { color: '#CADCE8' } },
  ] } };
  const written = await host.runtime.dispatch('tool.invoke', {
    ...agentScope, name: 'document_edit', input,
  });
  assert.equal(written.ok, true, JSON.stringify(written));
  assert.equal(written.value.revision, model.document.revision + 1);
  assert.deepEqual(readFileSync(target), savedDraft);
  assert.equal((await status(sharedId)).dirty, false);
  await host.runtime.dispatch('document.save', { ...agentScope, id: scopedDocument.id });
  const agentSaved = readFileSync(target);
  await reopenSavedOffice(copyName, first);
  await seen(first, revisedDraft);
  await edit();
  const savedId = await activeDocument();
  const last = total + 1;
  await hit('select the new native page from the Agent’s typed transaction', '.office-nav [data-slide-number=' + JSON.stringify(String(last)) + ']');
  const verifyColor = (color = 'rgb(185, 212, 227)') => until(() =>
    evaluate(`Boolean(${ui(surface(last))} && getComputedStyle(${ui(surface(last))}).backgroundColor === ${JSON.stringify(color)})`),
    'the GUI paints the exact native slide authored by the typed Agent tools');
  await verifyColor('rgb(202, 220, 232)');
  assert.equal(await activeDocument(), savedId);
  passed('PPTX-E025', 'PPTX-E027');
  const activeRevision = await status(savedId);
  const editedPreview = await host.runtime.dispatch('document.preview', { id: savedId, view: 'workbench' });
  const activeSlide = editedPreview.content.presentation.slides[last - 1];
  await host.runtime.dispatch('document.command', { ...agentScope, id: savedId, revision: activeRevision.revision,
    command: { kind: 'presentation.setSlideBackground', slideId: activeSlide.id, background: { color: '#B9D4E3' } } });
  await verifyColor();
  const originalDescriptor = openSync(target, 'r');
  const before = statSync(target);
  const checkPermission = process.platform !== 'win32' && process.getuid?.() !== 0;
  try {
    if (checkPermission) {
      const mode = statSync(project).mode & 0o777;
      try {
        chmodSync(project, mode & ~0o222);
        await hit('try to write without permission to replace the destination', saveButton);
        const error = '.editor-status .slide-activity-status[data-slide-task-error]:not([hidden])';
        const message = await until(() => evaluate(ui(error) + '?.textContent'),
          'the presentation status bar reports the actual operating system write failure');
        assert.match(message, /^保存失败/u);
        assert.match(message, /EACCES|EPERM|permission denied|operation not permitted/iu);
        assert.deepEqual(readFileSync(target), agentSaved);
        assert.equal(statSync(target).ino, before.ino);
        assert.equal((await status(savedId)).dirty, true);
        await verifyColor();
        await shot('checklist-pptx-lifecycle-atomic-write-failed');
      } finally { chmodSync(project, mode); }
    }
    await saveDocument();
    if (process.platform !== 'win32') {
      assert.notEqual(statSync(target).ino, before.ino);
      assert.deepEqual(readFileSync(originalDescriptor), agentSaved);
    }
  } finally { closeSync(originalDescriptor); }
  await reopenSavedOffice(copyName, first);
  await seen(first, revisedDraft);
  await edit();
  await hit('reopen the Agent-authored page from native PowerPoint bytes', '.office-nav [data-slide-number=' + JSON.stringify(String(last)) + ']');
  await verifyColor();
  await shot('checklist-pptx-lifecycle-final-native-reopen');
  saveEvidence('pptx-36-atomically-reopened-lifecycle.pptx');
  if (checkPermission) passed('PPTX-E020', 'PPTX-V127');
  if (process.platform !== 'win32') passed('PPTX-E029');
  passed('PPTX-UI-039 draft isolation, disk conflict recovery and native save after reopening');
  await toggleMax(false);
}
