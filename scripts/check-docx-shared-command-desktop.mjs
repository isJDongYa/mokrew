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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { fullText, selectedText, sharedCommandFixtures as formatFixtures } from './docx-shared-command-cases.mjs';

const revisionFixture = 'docx-05-tracked-changes-comments.docx';
export const sharedCommandFixtures = [...formatFixtures, revisionFixture];

export async function checkDocxSharedCommand(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, activeDocument,
    resize, project, savedChecklistSamples, toggleMax, host, workspace } = context;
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
  const scope = { workspace: entry.workspaceId ?? workspace.id, ...(entry.homeWorkspaceId ? { homeWorkspace: entry.homeWorkspaceId } : {}),
    ...(entry.sessionId ? { session: entry.sessionId } : {}) };
  const invoke = (method, input) => host.runtime.dispatch('tool.invoke', { ...scope, name: method, input });
  const toolRead = async (word, documentId = id) => {
    let response = await invoke('document_read', { id: documentId, ...(word ? { word } : {}) });
    if (response.detailResource) response = JSON.parse(host.runtime.resources.bytes(response.detailResource).toString());
    assert.equal(response.ok, true);
    return JSON.parse(response.text);
  };
  const search = await toolRead({ scope: 'search', query: selectedText });
  assert.equal(search.content.word.items.length, 1);
  const [selection] = search.content.word.items;
  const view = await toolRead({ scope: 'paragraph', id: selection.paragraphId,
    offset: selection.startOffset, limit: selection.endOffset - selection.startOffset });
  const model = view.content.word;
  assert.equal(view.document.id, id);
  assert.equal(view.document.revision, search.document.revision);
  assert.equal(model.text, selectedText);
  assert.ok(model.runs.find(run => run.text === selectedText)?.bold);
  const readPaper = async (scope, page) => {
    let current;
    await until(async () => {
      try { current = (await toolRead({ scope, page })).content.word; return true }
      catch (error) {
        if (!/布局|纸面|选区/.test(error.message)) throw error;
        return false;
      }
    }, 'Current Word AST has a committed ' + scope);
    return current;
  };
  const firstPage = await readPaper('page', 1);
  assert.ok(firstPage.items.some(item => item.paragraphId === model.id && item.text === fullText));
  const selected = await readPaper('selection');
  assert.equal(selected.items.map(item => item.text).join(''), selectedText);
  assert.equal(selected.layoutId, firstPage.layoutId);
  const expected = { id, revision: view.document.revision, command: {
    kind: 'word.setRunFormat', paragraphId: model.id, startOffset: model.startOffset, endOffset: model.endOffset,
    format: { italic: true },
  } };
  const change = await invoke('document_edit', expected);
  assert.equal(change.ok, true);
  assert.equal(change.value.id, id);
  assert.equal(change.value.revision, view.document.revision + 1);
  await visibleFormat(true, 'The same active GUI page paints the native formatting change');
  assert.equal(await activeDocument(), id);
  await shot('docx-83-shared-agent-and-editor-run');

  const paper = '.document-body .office-page[data-document-page="1"]';
  const paperWidth = () => evaluate(`document.querySelector(${q(paper)}).getBoundingClientRect().width`);
  const visibleTable = (count = 2) => evaluate(`(() => {
    const table = document.querySelector(${q(paper + ' table')});
    return Boolean(table && table.getBoundingClientRect().height > 0
      && table.rows.length === ${count} && [...table.rows].every(row => row.cells.length === 2));
  })()`);
  const updated = await toolRead();
  const run = updated.content.word.blocks.find(block => block.id === model.id).runs.find(run => run.text === selectedText);
  assert.ok(run.bold && run.italic);
  await assert.rejects(invoke('document_edit', expected), /读取当前文档版本/u);
  const oldPaperWidth = await paperWidth();
  const section = updated.content.word.sections[0];
  const newWidth = section.pageLayout.width + 24;
  const beforeFile = readFileSync(join(project, name));
  const combined = await invoke('document_edit', {
    id,
    revision: updated.document.revision,
    command: {
      kind: 'document.batch',
      commands: [
        { kind: 'word.insertTable', afterParagraphId: model.id, rows: 2, columns: 2 },
        { kind: 'word.setSectionLayout', sectionId: section.id, pageWidth: newWidth },
      ],
    },
  });
  assert.equal(combined.ok, true);
  await until(() => visibleTable(), 'The current Word page renders the table directly from the committed AST');
  await until(async () => (await paperWidth()) > oldPaperWidth, 'The same Word page reflects the new section dimensions');
  assert.deepEqual(readFileSync(join(project, name)), beforeFile);
  const afterBatch = await toolRead();
  assert.equal(afterBatch.document.revision, updated.document.revision + 1);
  assert.equal(afterBatch.content.word.sections[0].pageLayout.width, newWidth);
  const table = afterBatch.content.word.blocks.find(block => block.type === 'table');
  const addedRow = await invoke('document_edit', {
    id,
    revision: afterBatch.document.revision,
    command: { kind: 'word.insertTableRow', tableId: table.id, referenceRowId: table.rows[0].id, position: 'after' },
  });
  assert.equal(addedRow.ok, true);
  await until(() => visibleTable(3), 'The existing native row is joined by a new rendered row');
  await shot('docx-83-ast-table-and-section-before-save');
  const beforeMode = await toolRead();

  const activeMode = 'button.document-mode:not([aria-label="编辑"]):not(:disabled)';
  const editMode = 'button.document-mode[aria-label="编辑"]:not(:disabled)';
  await hit('View the unsaved document in read mode', activeMode);
  await until(async () => (await evaluate(`Boolean(document.querySelector(${q(editMode)}))`)) && (await visibleTable(3)),
    'The unsaved document retains all three rows in its reader');
  await visibleFormat(true, 'Read mode uses the same unsaved native text formatting');
  const afterMode = await toolRead();
  assert.equal(afterMode.document.id, id);
  assert.deepEqual(afterMode.content.word.blocks, beforeMode.content.word.blocks);
  assert.deepEqual(afterMode.content.word.sections, beforeMode.content.word.sections);
  assert.deepEqual(readFileSync(join(project, name)), beforeFile);
  await shot('docx-83-unsaved-ast-reader');
  await hit('Return to the existing edit session', editMode);

  const tableRead = await toolRead({ scope: 'table', id: table.id, offset: 1, limit: 1 });
  assert.equal(tableRead.content.word.table.columnCount, 2);
  assert.equal(tableRead.content.word.total, 3);
  const [middle] = tableRead.content.word.items;
  const [left, right] = middle.cells;
  const mergedText = ['Combined handover', 'Pressure and flow verified'];
  const merge = await invoke('document_edit', {
    id,
    revision: tableRead.document.revision,
    command: { kind: 'document.batch', commands: [
      { kind: 'word.setParagraph', paragraphId: left.firstBlock.id, runs: [{ text: mergedText[0] }] },
      { kind: 'word.setParagraph', paragraphId: right.firstBlock.id, runs: [{ text: mergedText[1] }] },
      { kind: 'word.mergeTableCells', tableId: table.id, startCellId: left.id, endCellId: right.id },
    ] },
  });
  assert.equal(merge.ok, true);
  const visibleMergedTable = () => evaluate(`(() => {
    const table = document.querySelector(${q(paper + ' table')});
    if (!table || table.rows.length !== 3 || table.querySelectorAll(':scope > colgroup > col').length !== 2) return false;
    const [first, row, last] = table.rows;
    const merged = row.cells[0];
    if (row.dataset.wordRow !== ${q(middle.id)} || row.cells.length !== 1 || merged?.colSpan !== 2
        || first.cells.length !== 2 || last.cells.length !== 2 || merged.dataset.wordCell !== ${q(left.id)}) return false;
    const box = merged.getBoundingClientRect();
    return box.height > 0 && Math.abs(box.left - first.cells[0].getBoundingClientRect().left) < 1
      && Math.abs(box.right - first.cells[1].getBoundingClientRect().right) < 1
      && [...merged.querySelectorAll('p')].map(p => p.textContent).join('|') === ${q(mergedText.join('|'))};
  })()`);
  await until(visibleMergedTable, 'The merged middle row spans the rendered width of both native grid columns');
  const mergedTable = await toolRead({ scope: 'table', id: table.id, column: 2, offset: 1, limit: 1 });
  assert.equal(mergedTable.content.word.table.columnCount, 2);
  assert.deepEqual(mergedTable.content.word.items[0].cells.map(cell => [cell.id, cell.column, cell.colSpan]), [[left.id, 1, 2]]);
  assert.deepEqual(readFileSync(join(project, name)), beforeFile);
  await shot('docx-83-scoped-agent-merged-row-before-save');

  await saveDocument();
  const bytes = readFileSync(join(project, name));
  const xml = Buffer.from(unzipSync(bytes)['word/document.xml']).toString();
  assert.match(xml, /<w:rPr><w:b\/><w:bCs\/><w:i\/><w:iCs\/><\/w:rPr><w:t>Pilot valve/u);
  assert.match(xml, /<w:gridSpan w:val="2"\s*\/>/u);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'docx-83-saved-agent-and-editor.docx'), bytes);
  }
  await reopenSavedOffice(name, '.office-page');
  await visibleFormat(true, 'Reopening the saved DOCX paints both styles on the original native text range');
  await until(visibleMergedTable, 'The compiler output reopens with the same three rows and rendered two-column span');
  const reopenedTable = await toolRead({ scope: 'table', id: table.id, column: 2, offset: 1, limit: 1 }, await activeDocument());
  const { nextCursor: previousCursor, nodeRef: previousRef, ...previousGrid } = mergedTable.content.word;
  const { nextCursor: freshCursor, nodeRef: freshRef, ...reopenedGrid } = reopenedTable.content.word;
  assert.match(previousRef,/^[0-9a-f]{64}$/u);
  assert.match(freshRef,/^[0-9a-f]{64}$/u);
  assert.notEqual(previousRef,freshRef,'The reopened table has its own session reference');
  assert.deepEqual(reopenedGrid, previousGrid);
  assert.ok(previousCursor && freshCursor && freshCursor !== previousCursor);
  const reopenedId = await activeDocument();
  await assert.rejects(toolRead({ scope: 'table', id: table.id, column: 2, cursor: previousCursor, limit: 1 }, reopenedId), /续读/u);
  await until(async () => (await paperWidth()) > oldPaperWidth, 'Reopened page retains the edited dimensions');
  await shot('docx-83-reopened-shared-native-run');
  passed('DOCX-E025', 'DOCX-E028', 'DOCX-E150', 'DOCX-E503', 'DOCX-E504', 'DOCX-E512', 'DOCX-R402', 'DOCX-R403',
    'DOCX-A024', 'DOCX-E519', 'DOCX-R048');

  const focusedText = text => evaluate(`[...document.querySelectorAll('.document-body p[data-paragraph]')]
    .some(node => node.innerText === ${q(text)} && node.getBoundingClientRect().height > 0)`);
  const reviewMenu = 'button[aria-label="修订显示"]';
  const reviewFile = join(project, revisionFixture);
  const reviewBytes = readFileSync(reviewFile);
  await toggleMax(false);
  await openOffice(revisionFixture, paper);
  await until(() => evaluate(`(() => {
    const page = document.querySelector(${q(paper)});
    const visibleMark = (id, text, decoration) => {
      const mark = page?.querySelector('[data-word-revision="' + id + '"]');
      return Boolean(mark?.getClientRects().length && mark.textContent === text
        && getComputedStyle(mark).textDecorationLine.includes(decoration));
    };
    return visibleMark('10', '未复核', 'line-through') && visibleMark('11', '复核通过', 'underline');
  })()`), 'The markup view paints both tracked text ranges in the source paragraph');
  await shot('docx-05-review-markup');
  await hit('Open Word review modes', reviewMenu);
  await hit('Display final revisions', '[role=menuitem][aria-label="最终稿"]');
  await until(() => focusedText('报告已记录 复核通过'), 'Final review view renders the accepted wording');
  await shot('docx-05-review-final');
  await hit('Open Word review modes again', reviewMenu);
  await hit('Display original revisions', '[role=menuitem][aria-label="原稿"]');
  await until(() => focusedText('报告已记录 未复核'), 'Original review view renders the pre-edit wording');
  await shot('docx-05-review-original');
  assert.deepEqual(readFileSync(reviewFile), reviewBytes);

  const reviewId = await activeDocument();
  await hit('Edit the review document', editMode);
  const reviewBefore = await host.runtime.dispatch('document.preview', { id: reviewId });
  assert.deepEqual(reviewBefore.content.word.revisions.map(revision => revision.id), ['10', '11']);
  const resolved = await invoke('document_edit', {
    id: reviewId,
    revision: reviewBefore.document.revision,
    command: { kind: 'document.batch', commands: [
      { kind: 'word.resolveRevision', revisionId: '11', resolution: 'accept' },
      { kind: 'word.resolveRevision', revisionId: '10', resolution: 'reject' },
    ] },
  });
  assert.equal(resolved.ok, true);
  await until(() => focusedText('报告已记录 未复核复核通过'), 'The rendered draft reflects both native revision resolutions');
  assert.deepEqual(readFileSync(reviewFile), reviewBytes);
  await saveDocument();
  await reopenSavedOffice(revisionFixture, paper);
  await until(() => focusedText('报告已记录 未复核复核通过'), 'Resolved wording persists after reopening the DOCX');
  const reopenedReview = await host.runtime.dispatch('document.preview', { id: await activeDocument() });
  assert.equal(reopenedReview.content.word.revisions.length, 0);
  assert.equal(reopenedReview.content.word.comments.length, reviewBefore.content.word.comments.length);
  if (savedChecklistSamples) {
    writeFileSync(join(savedChecklistSamples, 'docx-05-resolved-review.docx'), readFileSync(reviewFile));
  }
  await shot('docx-05-reopened-resolved-review');
  await toggleMax(false);
  passed('DOCX-R061', 'DOCX-R062', 'DOCX-R063', 'DOCX-E253', 'DOCX-E254');
}
