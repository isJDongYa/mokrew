import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { fullText, selectedText, sharedCommandFixtures, wordFormatCommand } from './docx-shared-command-cases.mjs';

export { sharedCommandFixtures };

export async function checkDocxSharedCommand(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, activeDocument,
    resize, project, savedChecklistSamples, toggleMax, host } = context;
  const [name] = sharedCommandFixtures;
  const q = JSON.stringify;
  const paragraph = `[...document.querySelectorAll('.document-body .office-page p[data-paragraph]')]
    .find(node => node.innerText.trim() === ${q(fullText)})`;
  const visibleFormat = (italic, detail) => until(() => evaluate(`(() => {
    const p = ${paragraph};
    const run = p && [...p.querySelectorAll('span')].find(node => node.textContent === ${q(selectedText)});
    if (!run || run.getBoundingClientRect().height < 1) return false;
    const s = getComputedStyle(run);
    return Number(s.fontWeight) >= 600 && (s.fontStyle === 'italic') === ${italic};
  })()`), detail);

  await resize(1680, 1020);
  await openOffice(name, '.office-page');
  await hit('Enter editing', 'button.document-mode[aria-label="编辑"]');
  await hit('Open the Home ribbon', '[role=tab][aria-label="开始"]');
  await until(() => evaluate(`(() => {
    const p = ${paragraph};
    if (!p) return false;
    const node = document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode();
    if (!node || node.length < ${selectedText.length}) return false;
    const range = document.createRange();
    range.setStart(node, 0);
    range.setEnd(node, ${selectedText.length});
    const selection = getSelection();
    selection.removeAllRanges(); selection.addRange(range);
    p.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
    return selection.toString() === ${q(selectedText)} && p.classList.contains('office-active-object');
  })()`), 'Select the actual native Word text range');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  await hit('Edit the selected Word run using GUI Bold', '.document-ribbon button[aria-label^="加粗"]:not(:disabled)');
  await visibleFormat(false, 'The GUI command paints bold on the selected words only');

  const id = await activeDocument();
  const entry = host.runtime.store.read().documents.find(item => item.id === id);
  const scope = { workspace: entry.workspaceId, ...(entry.homeWorkspaceId ? { homeWorkspace: entry.homeWorkspaceId } : {}),
    ...(entry.sessionId ? { session: entry.sessionId } : {}) };
  const invoke = (method, input) => host.runtime.dispatch('tool.invoke', { ...scope, name: method, input });
  const toolRead = async () => {
    let response = await invoke('document_read', { id });
    if (response.detailResource) response = JSON.parse(host.runtime.resources.bytes(response.detailResource).toString());
    assert.equal(response.ok, true);
    return JSON.parse(response.text);
  };
  const view = await toolRead();
  const model = view.content.word.blocks.find(block => block.text === fullText);
  assert.equal(view.document.id, id);
  assert.ok(model.runs.find(run => run.text === selectedText)?.bold);
  const expected = { id, revision: view.document.revision, command: wordFormatCommand(model.id, { italic: true }) };
  const change = await invoke('document_edit', expected);
  assert.equal(change.ok, true);
  assert.equal(change.value.id, id);
  assert.equal(change.value.revision, view.document.revision + 1);
  await visibleFormat(true, 'The same active GUI page paints the native formatting change');
  assert.equal(await activeDocument(), id);
  await shot('docx-83-shared-agent-and-editor-run');

  const updated = await toolRead();
  const run = updated.content.word.blocks.find(block => block.id === model.id).runs.find(run => run.text === selectedText);
  assert.ok(run.bold && run.italic);
  await assert.rejects(invoke('document_edit', expected), /读取当前文档版本/u);
  await saveDocument();
  const bytes = readFileSync(join(project, name));
  const xml = Buffer.from(unzipSync(bytes)['word/document.xml']).toString();
  assert.match(xml, /<w:rPr><w:b\/><w:bCs\/><w:i\/><w:iCs\/><\/w:rPr><w:t>Pilot valve/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-83-saved-agent-and-editor.docx'), bytes);
  }
  await reopenSavedOffice(name, '.office-page');
  await visibleFormat(true, 'Reopening the saved DOCX paints both styles on the original native text range');
  await shot('docx-83-reopened-shared-native-run');
  await toggleMax(false);
  passed('DOCX-E025');
}
