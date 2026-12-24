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
import { createHash, randomUUID } from 'node:crypto';
import { chmodSync, copyFileSync, mkdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const register = 'docx-61-version-register.docx';
const external = 'docx-61-external-register.docx';
const annotated = 'docx-61-annotated-share.docx';
const restored = 'docx-61-version-register-restored.docx';
const reviewed = 'docx-61-annotated-share-reviewed.docx';
const workingCopy = 'docx-61-version-register-reviewed.docx';
const firstTitle = 'Package Custody Register';
const diskTitle = 'Disk Reading at Bay 61';
const savedNote = 'First signed checkpoint at Bay 61.';
const unsavedNote = 'Working note from the current editor.';
const afterConflictNote = 'Local edits continued after the disk version changed.';
const annotation = 'Local review at Bay 61 requires a second witness.';
const paper = '.document-body .office-page[data-document-page="1"]';
const ribbon = '.document-ribbon:not([hidden])';
const versions = '.word-file-versions[open]';
const comparison = '.word-compare-dialog[aria-label="磁盘版本冲突"][open]';
const inspection = '.office-inspection-dialog[open]';
const hash = bytes => createHash('sha256').update(bytes).digest('hex');

export const wordVersionFixtures = [register, external, annotated];

export async function checkDocxVersions(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click, valueOf,
    toggleMax, project, savedChecklistSamples, host, ui, waitForForm } = context;
  const file = name => join(project, name);
  const bytes = name => readFileSync(file(name));
  const button = (within, label) => within + ' button[aria-label=' + JSON.stringify(label) + ']';
  const contains = (selector, ...labels) => until(() => evaluate(JSON.stringify(labels)
    + '.every(label => ' + ui(selector) + '?.innerText.includes(label))'), labels.join(', ') + ' are painted');
  const title = name => '.tab[data-active=true] button[aria-label=' + JSON.stringify(name) + ']';
  const dirty = '[data-view=document] .tab[data-active=true] .tab-dirty:not([hidden])';
  const edit = async () => {
    if (!(await evaluate('Boolean(' + ui(ribbon) + ')'))) {
      await hit('switch a Word file to the native editor', '.document-mode[aria-label="编辑"]');
      await until(() => evaluate('Boolean(' + ui(ribbon) + ')'), 'the native Word ribbon is visible');
    }
  };
  const fileAction = async label => {
    await click('.office-file-menu');
    await hit('open ' + label, '[role=menuitem][aria-label=' + JSON.stringify(label) + ']');
  };
  const savedCopy = async name => {
    const picker = '.path-picker[open]';
    const accept = picker + ' .path-picker-accept:not(:disabled)';
    await until(() => evaluate('Boolean(' + ui(accept) + ')'), 'the save picker accepts ' + name);
    assert.equal(await evaluate(ui(picker + ' .path-picker-details input') + '?.value'), name);
    await click(accept);
    await until(() => evaluate('Boolean(' + ui(title(name)) + ' && ' + ui(paper) + ')'), 'the saved native copy opens in the editor');
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples, { recursive:true });
      copyFileSync(file(name), join(savedChecklistSamples, name));
    }
  };
  const append = async text => {
    await hit('open the Word Insert ribbon', '[role=tab][aria-label="插入"]');
    await hit('insert a native paragraph', button(ribbon, '插入段落'));
    await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'), 'the paragraph form is visible');
    await valueOf('.form-popover textarea', text);
    await click('.form-popover button[type=submit]');
    await waitForForm();
    await contains(paper, text);
  };

  await openOffice(register, paper);
  await contains(paper, firstTitle);
  const original = bytes(register);
  await edit();
  await append(savedNote);
  const verifyWriteFailure = process.platform !== 'win32' && process.getuid?.() !== 0;
  if (verifyWriteFailure) {
    const savedId = await activeDocument();
    const mode = statSync(project).mode & 0o777;
    try {
      chmodSync(project, mode & ~0o222);
      await click('.office-quick-actions button[aria-label="保存"]');
      await contains('#notice', 'EACCES');
      assert.deepEqual(bytes(register), original);
      assert.ok((await host.runtime.dispatch('document.status', { id:savedId })).dirty);
      await contains(paper, firstTitle, savedNote);
      await shot('checklist-docx-61-failed-atomic-write');
    } finally {
      chmodSync(project, mode);
    }
  }
  await saveDocument();
  await reopenSavedOffice(register, paper);
  await contains(paper, savedNote);
  if (verifyWriteFailure) passed('DOCX-E020', 'DOCX-V100');
  const savedVersion = hash(bytes(register));
  await edit();
  await fileAction('备份与恢复');
  await contains(versions, '文件来源', file(register), '当前磁盘版本', savedVersion, '上次保存前备份', hash(original));
  await shot('checklist-docx-61-disk-and-backup-versions');
  await hit('open the restored Word copy picker', button(versions, '恢复备份副本'));
  await savedCopy(restored);
  await contains(paper, firstTitle);
  assert.doesNotMatch(await evaluate(ui(paper) + '.innerText'), /First signed checkpoint/u);
  assert.deepEqual(bytes(restored), original);
  assert.equal(hash(bytes(register)), savedVersion);
  await shot('checklist-docx-61-recovered-copy');
  passed('DOCX-E267');
  await toggleMax(false);

  await openOffice(register, paper);
  await edit();
  await append(unsavedNote);
  const working = await activeDocument();
  copyFileSync(file(external), file(register));
  const diskVersion = hash(bytes(register));
  await click('.office-quick-actions button[aria-label="保存"]');
  await contains(comparison + ' .word-compare-columns', '编辑器版本', '磁盘版本', diskVersion.slice(0, 12));
  await until(() => evaluate(`(() => {
    const rows = [...document.querySelectorAll(${JSON.stringify(comparison + ' .word-compare-row')})];
    return rows.some(row => row.firstElementChild.innerText.includes(${JSON.stringify(firstTitle)}))
      && rows.some(row => row.lastElementChild.innerText.includes(${JSON.stringify(diskTitle)}))
      && rows.some(row => row.firstElementChild.innerText.includes(${JSON.stringify(unsavedNote)}));
  })()`), 'the two real Word versions and unsaved local content differ');
  assert.equal(await evaluate('Boolean(' + ui(comparison + ' button[aria-label="合并所选差异"]:not([hidden])') + ')'), false);
  assert.equal(hash(bytes(register)), diskVersion);
  assert.equal((await host.runtime.dispatch('document.status', { id:working })).dirty, true);
  await shot('checklist-docx-61-conflicting-disk-content');
  await click(button(comparison, '关闭比对'));
  await append(afterConflictNote);
  await click('.office-quick-actions button[aria-label="保存"]');
  await contains(comparison + ' .word-compare-excerpts', afterConflictNote);
  await hit('preserve local changes in a distinct Word file', button(comparison, '保存审阅副本'));
  await savedCopy(workingCopy);
  await contains(paper, firstTitle, unsavedNote, afterConflictNote);
  assert.equal(hash(bytes(register)), diskVersion);
  assert.equal((await host.runtime.dispatch('document.status', { id:working })).dirty, true);
  passed('DOCX-E021', 'DOCX-E270', 'DOCX-V101');
  await toggleMax(false);

  await openOffice(annotated, paper);
  await contains(paper, 'Gate Station Change Register');
  const annotationSource = bytes(annotated);
  const annotationId = await activeDocument();
  await edit();
  await hit('open the native Word Review ribbon', '[role=tab][aria-label="审阅"]');
  await evaluate(`(() => {
    const paragraph = [...document.querySelectorAll('.document-body p[data-paragraph]')]
      .find(node => node.textContent.startsWith('Gate Station Change Register'));
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    const first = walker.nextNode();
    paragraph.focus({ preventScroll:true });
    getSelection().setBaseAndExtent(first, 0, first, 4);
    paragraph.dispatchEvent(new PointerEvent('pointerup', { bubbles:true, button:0 }));
  })()`);
  await hit('create a review comment on a real Word range', button(ribbon, '新建批注') + ':not(:disabled)');
  await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'), 'open the comment form');
  await valueOf('.form-popover textarea', annotation);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  await until(() => evaluate('Boolean(' + ui(dirty) + ')'), 'the new review comment stays unsaved in the originating Word document');
  await fileAction('保存审阅副本');
  await savedCopy(reviewed);
  await contains(paper, 'Gate Station Change Register');
  assert.deepEqual(bytes(annotated), annotationSource);
  assert.ok((await host.runtime.dispatch('document.status', { id:annotationId })).dirty);
  const parts = unzipSync(bytes(reviewed));
  assert.match(Buffer.from(parts['word/comments.xml']).toString(), /Local review at Bay 61 requires a second witness/u);
  assert.match(Buffer.from(parts['word/document.xml']).toString(), /<(?:\w+:)?\w+PrChange\b/u);
  // Wait for the newly opened copy to complete its initial layout before
  // attaching a modal to that document view.
  await evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
  await edit();
  await fileAction('检查文档');
  await contains(inspection, annotation, 'Nora Lew');
  await shot('checklist-docx-61-reopened-reviewed-copy');
  await click(button(inspection, '关闭'));
  passed('DOCX-E271');
  await toggleMax(false);

  const workspace = host.runtime.snapshot().workspaces.find(item => item.path === project);
  assert.ok(workspace, 'the test project remains the attachment owner');
  const attachment = await host.runtime.dispatch('resource.import', { path:file(external), workspace:workspace.id });
  copyFileSync(file(restored), file(external));
  const session = await host.runtime.dispatch('session.new', { name:'Word versions shared fixture', workspace:workspace.id });
  const at = new Date().toISOString();
  host.runtime.store.write(state => {
    state.sessions.find(item => item.id === session.id).turns.push({
      id:randomUUID(), input:{ requestId:randomUUID(), text:'Read the shared canal register.',
        references:[{ kind:'resource', id:attachment.id, name:external }],
        source:{ kind:'user' }, at }, status:'complete', stage:'model', steps:[], supplements:[], cancelledSupplements:[], children:[],
      startedAt:at, endedAt:at,
    });
  });
  await host.runtime.dispatch('session.rename', { id:session.id, name:'Word versions shared register' });
  if (!(await evaluate('Boolean(' + ui('[data-window=sessions]') + ')'))) {
    await click('#activity [data-rail-view="sessions"]');
  }
  const folded = '[data-workspace=' + JSON.stringify(workspace.id) + '] .tree-label[aria-expanded="false"]';
  if (await evaluate('Boolean(' + ui(folded) + ')')) await click(folded);
  await hit('open the test conversation with the shared Word source', '[data-session=' + JSON.stringify(session.id) + '] .tree-label');
  await hit('open the real shared Word attachment', '.conversation-attachment[aria-label=' + JSON.stringify(external) + ']');
  await contains(paper, diskTitle);
  await until(() => evaluate('Boolean(' + ui(title(external)) + ')'), 'the shared source is the active Word tab');
  await toggleMax(true);
  await edit();
  await fileAction('备份与恢复');
  await contains(versions, '共享来源', file(external), '共享资源 ID', attachment.id, '编辑器基准版本',
    '当前磁盘版本', diskVersion, hash(original), '文件时间');
  assert.equal(await evaluate('Boolean(' + ui(button(versions, '恢复备份副本')) + ')'), false);
  await shot('checklist-docx-61-shared-resource-origin-and-version');
  await click(button(versions, '关闭'));
  await toggleMax(false);
  passed('DOCX-E269');

  await hit('restore the test project home', '[data-workspace=' + JSON.stringify(workspace.id) + '] .tree-create');
  if (!(await evaluate('Boolean(' + ui('[data-window=files]') + ')'))) {
    await click('#activity [data-rail-view="files"]');
  }
  await until(() => evaluate('Boolean(' + ui('[data-window=files]') + ')'), 'the project file tree is restored');
  await host.runtime.dispatch('session.archive.add', { id:session.id });
}
