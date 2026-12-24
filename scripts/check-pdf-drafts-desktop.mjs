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
import { chmodSync, copyFileSync, existsSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const file='pdf-47-viewport-physical-scale.pdf';
const copyName='pdf-47-native-edit-draft.pdf';
export const pdfDraftFixtures=[file];
const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
const btn=caption=>'button[aria-label='+JSON.stringify(caption)+']';
const ribbon='.document-ribbon:not([hidden]) ';
const status='.pdf-dirty-status:not([hidden])';
const save=ribbon+'.office-quick-actions '+btn('保存');
const conflict='dialog.pdf-save-conflict[open]';
const picker='.path-picker[open]';
const gate='.pdf-draft-gate';
const first='Atomic initial edit';
const second='Native draft after disk conflict';

export async function checkPdfDraftsDesktop(context) {
  const { host, activeDocument, openOffice, saveDocument, reopenSavedOffice, evaluate, until, shot, passed, hit,
    valueOf, resize, project, savedChecklistSamples, ui, call, waitForForm } = context;
  const source=join(project,file), draft=join(project,copyName);
  const original=readFileSync(source);
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const contains=async value=>(await read()).pages[0].textItems.some(item=>item.text===value);
  const monitor=() => evaluate('Boolean('+ui(status)+')');
  const edit=()=>hit('enter the PDF editor','button.document-mode[aria-label="编辑"]');
  const append=async text=>{
    await hit('show the native editing controls',ribbon+'[role=tab][aria-label="编辑"]');
    await hit('append native PDF text',ribbon+btn('添加文字'));
    await valueOf('.form-popover input[aria-label="文字"]',text);
    await evaluate(ui('.form-popover form')+'.requestSubmit()');
    await waitForForm();
    await until(()=>contains(text),'keep the freshly authored text in the editable native graph');
  };
  await resize(1500,960);
  await openOffice(file,canvas);
  await edit();
  await append(first);
  const oldInode=statSync(source).ino;
  const originalMode=statSync(project).mode & 0o777;
  chmodSync(project,0o555);
  try {
    await hit('attempt a write to a folder without write permission',save);
    await until(()=>evaluate(`/EACCES|permission denied|Operation not permitted/u.test(document.querySelector('#notice')?.textContent || '')`),
      'the actual atomic save raises a write-permission error');
    assert.ok(await monitor());
    assert.ok(await contains(first));
    assert.deepEqual(readFileSync(source),original);
  } finally { chmodSync(project,originalMode) }
  await saveDocument();
  assert.notEqual(statSync(source).ino,oldInode,'successful save replaces the original through an atomic rename');
  const updated=readFileSync(source);
  assert.deepEqual(updated.subarray(0,original.length),original);
  await reopenSavedOffice(file,canvas);
  assert.ok(await contains(first));
  await edit();
  await append(second);
  const independent=Buffer.concat([updated,Buffer.from('\n% test1 peer saved a valid independent source\n')]);
  writeFileSync(source,independent);
  await hit('save after independent disk change',save);
  await until(()=>evaluate('Boolean('+ui(conflict)+')'),'show the PDF-specific external-change save choices');
  assert.deepEqual(readFileSync(source),independent);
  assert.ok(await contains(second));
  await shot('checklist-pdf-47-disk-conflict-keeps-native-draft');
  await hit('dismiss external-change prompt',conflict+' '+btn('取消'));
  await until(()=>evaluate('!'+ui('dialog.pdf-save-conflict')),'remove the earlier disk-conflict dialog before closing the tab');
  await hit('request closure of the dirty PDF tab','[data-view=document] .tab[data-active=true] .tab-close');
  const close='dialog.editor-close-dialog[open]';
  await until(()=>evaluate(`(() => { const dialog=${ui(close)}; return dialog?.querySelectorAll('button').length===4 &&
      ['取消','放弃','保存副本并关闭','保存并关闭'].every(label=>dialog.querySelector('button[aria-label="'+label+'"]')) && dialog.textContent.includes(${JSON.stringify(file)}); })()`),
    'the actual dirty PDF close prompt identifies the document, cancellation, discard, separate copy and in-place save');
  await hit('cancel dirty tab closure',close+' '+btn('取消'));
  assert.ok(await monitor());
  await call('Page.reload');
  await until(()=>evaluate('Boolean('+ui(gate)+')'),'validate the previously saved source revision before restoring the draft',30000);
  await until(()=>evaluate(ui(gate)+'?.dataset.wordDraftStatus === "available"'),'show that an independently updated source is still readable');
  await hit('explicitly recover local edits',gate+' '+btn('打开本地草稿'));
  await until(()=>contains(second),'restore the cached native edit without importing the changed disk file');
  await hit('save the restored draft as a separate PDF',save);
  await hit('select the draft-copy action',conflict+' '+btn('另存 PDF 草稿'));
  await valueOf(picker+' .path-picker-details input',copyName);
  await hit('write the new draft path',picker+' .path-picker-accept:not(:disabled)');
  await until(()=>existsSync(draft),'write the separate PDF copy on disk');
  assert.deepEqual(readFileSync(source),independent);
  const saved=readFileSync(draft);
  assert.deepEqual(saved.subarray(0,updated.length),updated);
  await until(()=>evaluate('!'+ui(picker)),'leave the save picker after durable native save');
  await context.toggleMax(false);
  await evaluate(`${ui('.file-list')}.dispatchEvent(new KeyboardEvent('keydown',{key:'F10',shiftKey:true,bubbles:true}))`);
  await hit('refresh the file tree after saving the draft copy','[role=menuitem][aria-label="刷新"]');
  await context.toggleMax(true);
  await reopenSavedOffice(copyName,canvas);
  assert.ok(await contains(first));
  assert.ok(await contains(second));
  assert.match(execFileSync('pdfinfo',[draft],{encoding:'utf8'}),/^Pages:\s+3$/m);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(draft,join(savedChecklistSamples,copyName));
    copyFileSync(source,join(savedChecklistSamples,'pdf-47-independent-disk-source.pdf'));
  }
  await shot('checklist-pdf-47-native-draft-copy-reopened');
  await edit();
  const abandoned='Unstored draft deliberately discarded';
  await append(abandoned);
  const amended=await host.runtime.dispatch('document.status',{id:await activeDocument()});
  await context.toggleMax(false);
  await hit('request closure with the unsaved change on the copy','[data-view=document] .tab[data-active=true] .tab-close');
  await until(()=>evaluate('Boolean('+ui(close)+')'),'show the unsaved prompt over the current PDF');
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Delete',code:'Delete',windowsVirtualKeyCode:46});
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor,amended.cursor);
  assert.ok(await contains(abandoned));
  const discard=close+' .actions button.flat-button:not([aria-label="取消"])';
  await hit('discard only the deliberately unsaved edit on the copy',discard);
  const closedTab='.tab button.title[aria-label='+JSON.stringify(copyName)+']';
  await until(()=>evaluate('!'+ui(close)+' && !'+ui(closedTab)),'close the copy and remove the discarded local draft');
  assert.deepEqual(readFileSync(draft),saved);
  await openOffice(copyName,canvas);
  assert.ok(await contains(second));
  assert.equal(await contains(abandoned),false);
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
  await shot('pdf-draft-discard-reopens-durable-revision');
  passed('PDF-E020','PDF-E021','PDF-E022','PDF-E023','PDF-E029','PDF-E032','PDF-V124','PDF-V125');
}

export async function checkPdfSessionDraftDesktop(context) {
  const { activeDocument, evaluate, firstChat, hit, homeFor, host, openOffice, passed, project, rail, reopenSavedOffice, resize,
    savedChecklistSamples, saveDocument, secondChat, selectChat, shot, toggleMax, ui, until, valueOf, waitForForm, workspace } = context;
  const inUi = 'Shared model text from the PDF editor';
  const fromAgent = 'Shared model text from the Agent tool';
  const read = params=>host.runtime.dispatch('document.preview',{id:params.id,session:params.session,page:1});
  const visible = value=>evaluate(`Array.from(document.querySelectorAll('.pdf-stage[data-page="1"] .pdf-text span'))
    .some(span=>span.textContent===${JSON.stringify(value)})`);
  const showChat = async id=>{
    const row=`[data-session=${JSON.stringify(id)}] .tree-label`;
    if (!await evaluate('Boolean('+ui(row)+')')) await rail('sessions');
    await until(()=>evaluate('Boolean('+ui(row)+')'),'show the original conversation in the session tree');
    await selectChat(id);
  };
  const showFiles = async ()=> {
    if (!await evaluate('Boolean('+ui('.file-list')+')')) await rail('files');
  };
  await resize(1530,960);
  await showChat(firstChat.id);
  await showFiles();
  await openOffice(file,canvas);
  const first = { id:await activeDocument(),session:firstChat.id };
  await hit('enter the first conversation’s PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('show edit tools',ribbon+'[role=tab][aria-label="编辑"]');
  await hit('add native text in the graphical editor',ribbon+btn('添加文字'));
  await valueOf('.form-popover input[aria-label="文字"]',inUi);
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await until(()=>visible(inUi),'native edited text is present in the first conversation');
  const snapshot=await read(first);
  const options = { name:'document_edit',workspace:workspace.id,session:firstChat.id,input:{ id:first.id,
    revision:snapshot.document.revision,command:{kind:'pdf.appendText',pageNumber:1,text:fromAgent,x:36,y:64,fontSize:14} } };
  const invoke = args => host.runtime.dispatch('tool.invoke', args);
  const edited = await invoke(options);
  assert.equal(edited.ok,true,edited.text);
  await assert.rejects(invoke(options),/revision|当前文档版本/u);
  await until(()=>visible(fromAgent),'the graphical editor observes the Agent edit without reopening the PDF');
  await shot('checklist-pdf-agent-and-editor-native-session');
  await toggleMax(false);
  await showChat(secondChat.id);
  await showFiles();
  await openOffice(file,canvas);
  const other = { id:await activeDocument(),session:secondChat.id };
  assert.notEqual(other.id,first.id);
  await assert.rejects(read({id:first.id,session:secondChat.id}),/会话|引用/u);
  await assert.rejects(invoke({name:'document_read',workspace:workspace.id,session:secondChat.id,
    input:{id:first.id,pdf:{scope:'text'}}}),/会话|引用/u);
  assert.ok(!(await read(other)).content.pages[0].textItems.some(item=>item.text===inUi || item.text===fromAgent));
  await toggleMax(false);
  await showChat(firstChat.id);
  await until(async()=>await activeDocument()===first.id && await visible(inUi) && await visible(fromAgent),'restore the existing dirty PDF in its original conversation');
  assert.equal((await read(first)).document.dirty,true);
  await showFiles();
  await toggleMax(true);
  await saveDocument();
  await reopenSavedOffice(file,canvas);
  const reopened = await read({ id:await activeDocument(),session:firstChat.id });
  for (const text of [inUi,fromAgent]) assert.ok(reopened.content.pages[0].textItems.some(item=>item.text===text));
  assert.equal(reopened.document.dirty,false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,'pdf-47-native-session-and-agent-reopened.pdf'));
  }
  await shot('checklist-pdf-shared-native-session-reopened');
  await toggleMax(false);
  await homeFor(workspace.id);
  passed('PDF-E024','PDF-E025');
}
