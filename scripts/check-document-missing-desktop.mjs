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
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, realpathSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildId, installed, treeLock } from './document-check.mjs';

const key = 'missing-editors';
const file = name => join(process.env.MOKREW_CHECKLIST_SAVED, key + '-' + name + '.json');
const write = (name, value) => writeFileSync(file(name), JSON.stringify(value, null, 2) + '\n');
const read = name => JSON.parse(readFileSync(file(name), 'utf8'));
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const snapshot = ({id, name, format, cursor, revision, dirty}) => ({id, name, format, cursor, revision, dirty});
const slot = workspace => 'home:' + workspace;
const records = async (app, workspace) => {
  const row = (await app.dispatch('workbench.list')).find(item => item.kind === 'editors' && item.slot === slot(workspace));
  return row?.value.files ?? [];
};

// Use fresh processes so neither the single-format desktop nor the final
// verifier can see an implementation cached by the preceding installation.
export function runCompanion(directory, phase) {
  assert.ok(process.env.MOKREW_RESTORE_FROM_TREE && process.env.MOKREW_CHECKLIST_SAVED);
  mkdirSync(process.env.MOKREW_CHECKLIST_SAVED, { recursive: true });
  execFileSync(process.execPath, [fileURLToPath(import.meta.url), phase, directory], {
    env: { ...process.env, MOKREW_DOCUMENT_TREE: resolve(process.env.MOKREW_RESTORE_FROM_TREE) },
    stdio: 'inherit', timeout: 90000,
  });
}

async function companion(directory, phase) {
  assert.ok(['prepare', 'verify'].includes(phase));
  const {selection} = JSON.parse(readFileSync(treeLock, 'utf8'));
  assert.ok(selection.browser && selection.formats.includes('docx') && selection.formats.includes('xlsx'));
  assert.equal(sha(readFileSync(treeLock)), buildId());
  const { RunningTree } = await installed('tree/dist/startup.js');
  const { tabKey } = await installed('workbench/dist/workbench.js');
  const project = join(realpathSync(directory), 'Project files');
  const state = join(directory, 'state');
  if (phase === 'prepare') {
    assert.ok(!existsSync(state));
    mkdirSync(project);
  }
  const app = new RunningTree(state);
  try {
    const workspace = (await app.dispatch('workspace.add', { name: 'Desktop workspace alias', path: project })).id;
    const scope = { workspace, homeWorkspace:workspace };
    const view = id => app.dispatch('document.preview', { ...scope, id, view:'workbench' });
    const inspect = async id => {
      const status = await app.dispatch('document.status', { ...scope, id });
      assert.equal(status.format, 'docx');
      assert.equal(status.path, undefined);
      assert.equal(status.dirty, true);
      assert.ok(!existsSync(join(project, status.name)));
      const word = (await view(id)).content.word;
      return { ...snapshot(status), paragraphs:word.blocks.map(p => [p.id, p.text]) };
    };
    if (phase === 'prepare') {
      const files = [], drafts = [];
      for (const [name, marker] of [['文字文稿1.docx','未存甲稿，返回后继续编辑'],['文字文稿2.docx','未存乙稿，仅关闭占位标签']]) {
        const { id } = await app.dispatch('document.open', { ...scope, editor:true, newWordDraft:name });
        const { revision } = await app.dispatch('document.mode', { ...scope, id, edit:true });
        const [paragraph] = (await view(id)).content.word.blocks;
        assert.equal(paragraph.text, '');
        await app.dispatch('document.command', { ...scope, id, revision, command:{
          kind:'word.editTextSelection', paragraphId:paragraph.id, startOffset:0, endOffset:0, text:marker,
        } });
        const draft = await inspect(id);
        assert.deepEqual(draft.paragraphs, [[paragraph.id, marker]]);
        files.push({type:'document', resource:id, name, workspaceId:workspace, homeWorkspaceId:workspace});
        drafts.push(draft);
      }
      await app.dispatch('workbench.save', { kind:'editors', workspace, slot:slot(workspace), value:{ files, activeFile:tabKey(files[0]) } });
      assert.deepEqual(await records(app, workspace), files);
      write(phase, { build:buildId(), workspace, drafts, files });
    } else {
      const before = read('prepare');
      const middle = read('desktop');
      assert.equal(before.build, buildId());
      assert.equal(before.workspace, workspace);
      const files = await records(app, workspace);
      assert.deepEqual(files.map(tab => tab.resource), [before.drafts[0].id, middle.workbook]);
      assert.deepEqual(files, middle.files);
      assert.deepEqual(files[0], before.files[0]);
      const drafts = [];
      for (const expected of before.drafts) drafts.push(await inspect(expected.id));
      assert.deepEqual(drafts, before.drafts);
      write(phase, {build:buildId(), workspace, drafts, files});
      console.log('Two unsaved drafts retained after the single-format desktop closed one placeholder');
    }
  } finally { await app.close() }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) await companion(process.argv[3], process.argv[2]);

export const files = ['xlsx-06-frozen-panes-merged-grid.xlsx'];
export async function checkMissingEditors(c) {
  assert.deepEqual([...c.installedFormats], ['xlsx']);
  assert.equal(sha(readFileSync(treeLock)), buildId());
  const before = read('prepare');
  assert.equal(before.workspace, c.workspace.id);
  const [kept, closed] = before.drafts;
  const { host, until, evaluate, mouseClick, call, shot, mousePoint } = c;
  const workbookName = files[0], surface = '.worksheet-window[data-fixed-rows][data-fixed-columns]';
  const bytes = () => sha(readFileSync(join(c.project, workbookName)));
  const workbookSource = bytes();
  const tab = id => '.tab[data-document-id=' + JSON.stringify(id) + ']';
  const title = id => tab(id) + ' button.title';
  const visible = selector => evaluate('!!document.querySelector(' + JSON.stringify(selector) + ')?.offsetWidth');
  const sessions = () => records(host.runtime, before.workspace);
  const status = async draft => {
    const { paragraphs, ...expected } = draft;
    const state = await host.runtime.dispatch('document.status', {
      workspace:before.workspace, homeWorkspace:before.workspace, id:draft.id, keepDraft:true,
    });
    assert.equal(state.path, undefined);
    assert.deepEqual(snapshot(state), expected);
  };
  const tools = '[data-word-new-draft],.word-draft-options,.word-tab-location,.word-writing-reveal,style[data-document-ui="docx"]';
  const inspect = async draft => {
    await until(() => visible(title(draft.id)), 'restored tab ' + draft.name);
    await mouseClick(title(draft.id));
    await until(() => visible('.unsupported-file'), 'missing editor placeholder');
    assert.equal(await c.activeDocument(), draft.id);
    const message = await evaluate('document.querySelector(".unsupported-file").textContent');
    assert.ok(message.includes(draft.name) && message.includes('未安装'), message);
    assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(tools) + ').length'), 0);
    const point = await mousePoint(title(draft.id));
    for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent', {
      type, ...point, button:'right', buttons:type==='mousePressed'?2:0, clickCount:1,
    });
    await until(() => visible('.menu[role=menu]'), 'placeholder context menu');
    const menu = await evaluate('Array.from(document.querySelectorAll(".menu[role=menu] button"),b=>b.ariaLabel)');
    assert.deepEqual(menu, ['关闭', '关闭其他文件', '关闭所有文件']);
    await shot('missing-' + (draft === kept ? 'kept' : 'closed'));
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent', {type, key:'Escape', code:'Escape', windowsVirtualKeyCode:27});
    await until(async () => !await visible('.menu[role=menu]'), 'dismiss placeholder menu');
    await status(draft);
    return {id:draft.id, message, menu};
  };
  await c.resize(1640, 980);
  assert.deepEqual(await sessions(), before.files);
  await c.homeFor(before.workspace);
  await c.rail('files');
  await c.openOffice(workbookName, surface);
  const workbook = await c.activeDocument();
  assert.ok(workbook && !before.drafts.some(d => d.id === workbook));
  const tabs = await evaluate('Array.from(document.querySelectorAll(".tab[data-document-id]"),t=>t.dataset.documentId)');
  assert.deepEqual(tabs, [kept.id, closed.id, workbook]);
  assert.equal(await evaluate('document.querySelectorAll(' + JSON.stringify(tools) + ').length'), 0);
  const placeholders = [await inspect(kept), await inspect(closed)];
  await mouseClick(tab(closed.id) + ' .tab-close');
  await until(async () => !await visible(tab(closed.id)) && await visible(surface), 'return to the installed workbook');
  assert.equal(await c.activeDocument(), workbook);
  assert.ok(await visible(title(kept.id)));
  assert.equal(await evaluate('document.querySelector("dialog[open]")===null'), true);
  await until(async () => (await sessions()).map(t=>t.resource).join(',') === [kept.id,workbook].join(','), 'only one placeholder removed');
  for (const draft of before.drafts) await status(draft);
  assert.equal(bytes(),workbookSource);
  await shot('missing-workbook-returned');
  write('desktop', {build:buildId(), workbook, workbookSource, placeholders, files:await sessions()});
}
