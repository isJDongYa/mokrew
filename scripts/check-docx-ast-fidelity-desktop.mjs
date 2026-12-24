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
import { once } from 'node:events';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';

const sourceName = 'docx-36-north-weir-package-ledger.docx';
const reviewName = 'docx-05-tracked-changes-comments.docx';
const fieldName = 'docx-39-west-reach-calibration-release.docx';
export const astFidelityFixtures = [sourceName, reviewName, fieldName];

export async function checkDocxAstFidelity({ openOffice, activeDocument, reopenSavedOffice, saveDocument,
  evaluate, until, shot, passed, hit, toggleMax, resize, project, savedChecklistSamples, host, ui }) {
  const paper = '.document-body .office-page[data-document-page="1"]';
  const web = '.document-body article[data-word-layout="web"]';
  const edit = 'button.document-mode[aria-label="编辑"]';
  const visible = async (selector, value) => until(() => evaluate(`(() => {
    const box = ${ui(selector)};
    return Boolean(box && box.getBoundingClientRect().height > 0 && box.innerText.includes(${JSON.stringify(value)}));
  })()`), 'the rendered DOCX shows ' + value);
  const preview = async (id, selector) => (await host.runtime.dispatch('document.preview',
    selector ? { id, view: 'word-agent-ast', selector } : { id })).content;
  const command = async (id, command) => host.runtime.dispatch('document.command', { id, command });
  const enterEditing = async (id, label) => {
    await hit(label, edit);
    await until(async () => (await host.runtime.dispatch('document.status', { id })).mode === 'edit', 'Word confirms the requested edit mode');
  };
  const witness = (name, label = name) => {
    if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, label));
  };
  await resize(1660, 980);

  const ledger = join(project, sourceName);
  let visits = 0;
  const server = createServer((_request, response) => { visits++; response.end('local external-link witness'); });
  try {
    server.listen(0, '127.0.0.1');
    await once(server, 'listening');
    const link = 'http://127.0.0.1:' + server.address().port + '/procedure';
    const parts = unzipSync(readFileSync(ledger));
    const relationships = 'manuscript/pages/_rels/field-ledger.xml.rels';
    const old = 'https://Example.org/Inspection%20Notes?gate=04&amp;station=NW#Approval';
    const source = Buffer.from(parts[relationships]).toString();
    assert.ok(source.includes(old));
    parts[relationships] = Buffer.from(source.replace(old, link));
    writeFileSync(ledger, zipSync(parts));
    const untouched = Buffer.from(parts['ledger/scan-index.bin']);
    const anchor = '.document-body a[href=' + JSON.stringify(link) + ']';
    await openOffice(sourceName, paper);
    await visible(anchor, 'North Weir inspector notes');
    const id = await activeDocument();
    const sourceView = (await preview(id, { scope: 'package', id: 'manuscript/pages/field-ledger.xml' })).word;
    assert.equal(sourceView.standard.profile, 'transitional');
    assert.ok(sourceView.items.some(item => item.kind === 'opaque-xml' && item.name === 'old:record'));
    assert.equal(visits, 0);
    await enterEditing(id, 'open editing before appending to the ledger');
    await command(id, { kind: 'word.insertParagraph', text: 'The audit retained the unopened procedure link.' });
    await saveDocument();
    await reopenSavedOffice(sourceName, paper);
    await visible(anchor, 'North Weir inspector notes');
    assert.equal(visits, 0);
    assert.deepEqual(Buffer.from(unzipSync(readFileSync(ledger))['ledger/scan-index.bin']), untouched);
    await shot('docx-36-external-link-and-opaque-source-reopened');
    witness(sourceName, 'docx-36-external-link-reopened.docx');
    passed('DOCX-P409', 'DOCX-V509');
  } finally {
    server.close();
    server.closeAllConnections();
  }
  await toggleMax(false);

  await openOffice(reviewName, paper);
  const current = await activeDocument();
  const original = (await preview(current)).word;
  const note = original.comments[0];
  const before = original.blocks.find(block => block.id === note.startParagraphId);
  const splitAt = 9;
  const next = 'word:para:050000CC';
  const paragraph = id => '.document-body p[data-paragraph=' + JSON.stringify(id) + ']';
  await enterEditing(current, 'open the annotated source in Word editing mode');
  if (original.trackChanges) await command(current, { kind: 'word.setTrackChanges', enabled: false });
  await command(current, { kind: 'word.insertBookmark', name: 'HandoverRange', startParagraphId: before.id, endParagraphId: before.id,
    startOffset: 5, endOffset: 14 });
  await command(current, { kind: 'word.splitAtSelection', paragraphId: before.id, startOffset: splitAt, endOffset: splitAt, newParagraphId: next });
  await visible(paragraph(before.id), before.text.slice(0, splitAt));
  await visible(paragraph(next), before.text.slice(splitAt));
  await saveDocument();
  await reopenSavedOffice(reviewName, paper);
  await visible(paragraph(before.id), before.text.slice(0, splitAt));
  await visible(paragraph(next), before.text.slice(splitAt));
  const reopened = (await preview(await activeDocument())).word;
  assert.deepEqual(reopened.comments.map(({ startParagraphId, endParagraphId, referenceParagraphId }) =>
    [startParagraphId, endParagraphId, referenceParagraphId]), [[before.id, next, next]]);
  const bookmark = reopened.bookmarks.find(value => value.name === 'HandoverRange');
  assert.deepEqual([bookmark.startParagraphId, bookmark.startOffset, bookmark.endParagraphId, bookmark.endOffset], [before.id, 5, next, 5]);
  assert.deepEqual(reopened.revisions.map(({ id, type, text }) => [id, type, text]),
    original.revisions.map(({ id, type, text }) => [id, type, text]));
  await shot('docx-05-cross-paragraph-annotations-reopened');
  witness(reviewName, 'docx-05-cross-paragraph-annotations-reopened.docx');
  passed('DOCX-E515', 'DOCX-P226', 'DOCX-P227');
  await toggleMax(false);

  await openOffice(fieldName, web);
  const fieldId = await activeDocument();
  const prior = (await preview(fieldId)).word.fields.find(field => field.nestedFieldIds?.length);
  const fieldBefore = (await preview(fieldId, { scope: 'fields', id: prior.id })).word;
  await visible(web, 'Clearance: Release recorded');
  await enterEditing(fieldId, 'open the nested field in Word editing mode');
  await command(fieldId, { kind: 'word.updateField', fieldId: prior.nestedFieldIds[0], instruction: 'NUMPAGES' });
  await saveDocument();
  await reopenSavedOffice(fieldName, web);
  await visible(web, 'Clearance: Release recorded');
  const fieldAfter = (await preview(await activeDocument(), { scope: 'fields', id: prior.id })).word;
  assert.match(fieldAfter.field.code, /\{ NUMPAGES \}/u);
  assert.deepEqual(fieldAfter.syntax, fieldBefore.syntax);
  assert.equal(fieldAfter.field.result, fieldBefore.field.result);
  await shot('docx-39-nested-field-instruction-reopened');
  witness(fieldName, 'docx-39-nested-field-instruction-reopened.docx');
  passed('DOCX-E520', 'DOCX-A025');
  await toggleMax(false);
}
