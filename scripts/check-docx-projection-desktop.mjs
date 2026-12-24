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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const selectionSource = 'docx-42-northbank-inspection-reader.docx';
export const astSelectionFixtures = [selectionSource];
const picturedSource = 'docx-23-valve-marker-pictures.docx';
export const astProjectionFixtures = [picturedSource, selectionSource];

const firstPaper = '.document-body .office-page[data-document-page="1"]';
const wordId = 'word:para:00004206';
const paragraph = firstPaper + ' [data-paragraph=' + JSON.stringify(wordId) + ']';
const mode = label => 'button.document-mode[aria-label=' + JSON.stringify(label) + ']';

export async function checkDocxAstSelection({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate,
  until, shot, passed, hit, toggleMax, resize, project, savedChecklistSamples, host, ui, workspace, homeFor, rail }) {
  const text = 'Selected';
  const initialText = 'Selected range witness';
  await resize(1536, 960);
  await homeFor(workspace.id);
  await rail('files');
  await openOffice(selectionSource, paragraph);
  await hit('enter Word edit mode', mode('编辑'));
  await until(() => evaluate(ui(paragraph) + '?.textContent === ' + JSON.stringify(initialText)), 'the editable Word paragraph renders');
  const id = await activeDocument();
  const before = await host.runtime.dispatch('document.status', { id });
  const [start, end] = await evaluate(`(() => {
    const paragraph = ${ui(paragraph)};
    paragraph.scrollIntoView({ block:'center' });
    const run = paragraph.firstElementChild.firstChild;
    return [0, ${text.length}].map(offset => {
      const range = document.createRange();
      range.setStart(run, offset); range.collapse(true);
      const bounds = range.getBoundingClientRect();
      const x = bounds.left + .45, y = bounds.top + bounds.height / 2;
      const caret = document.caretRangeFromPoint(x, y);
      return { x, y, offset: caret?.startOffset, node: caret?.startContainer.parentElement.closest('[data-paragraph]')?.dataset.paragraph };
    });
  })()`);
  assert.deepEqual([start.node, end.node, start.offset, end.offset], [wordId, wordId, 0, text.length]);
  await evaluate(`(() => {
    const from = document.caretRangeFromPoint(${start.x}, ${start.y});
    const to = document.caretRangeFromPoint(${end.x}, ${end.y});
    getSelection().setBaseAndExtent(from.startContainer, from.startOffset, to.endContainer, to.endOffset);
    from.startContainer.parentElement.dispatchEvent(new PointerEvent('pointerup', { bubbles:true, button:0 }));
  })()`);
  await until(() => evaluate('getSelection().toString() === ' + JSON.stringify(text)), 'the two rendered hit points map to the exact Word text');
  const clicked = await evaluate(`(() => {
    const range = getSelection().getRangeAt(0);
    const bounds = [...range.getClientRects()].find(rect => rect.width && rect.height);
    if (!bounds) return;
    const clientX = Math.round(bounds.x + bounds.width / 2), clientY = Math.round(bounds.y + bounds.height / 2);
    const target = document.elementFromPoint(clientX, clientY);
    const id = target?.closest('[data-paragraph]')?.dataset.paragraph;
    if (!id) return;
    const selected = range.toString();
    target.dispatchEvent(new MouseEvent('contextmenu', { bubbles:true, cancelable:true, button:2, clientX, clientY }));
    return { id, selected };
  })()`);
  assert.deepEqual(clicked, { id: wordId, selected: text });
  const menu = '[role=menuitem][aria-label="添加到会话"]';
  await until(() => evaluate('Boolean(' + ui(menu) + ')'), 'right-clicking the native Word selection opens its reference command');
  await shot('docx-42-native-range-reference-command');
  await hit('add the Word range to the current workspace conversation draft', menu);
  const draft = async () => (await host.runtime.dispatch('workbench.list'))
    .find(item => item.kind === 'composer' && item.workspaceId === workspace.id && !item.sessionId)?.value.references ?? [];
  const reference = await until(async () => (await draft()).find(item => item.kind === 'document' && item.documentId === id),
    'the assistant draft stores the actual Word AST range');
  assert.equal(reference.revision, before.revision);
  assert.equal(reference.version, before.version);
  assert.equal(reference.excerpt, undefined);
  assert.equal(reference.anchor.format, 'docx');
  assert.deepEqual(reference.anchor.start, { paragraphId: wordId, offset: 0 });
  assert.deepEqual(reference.anchor.end, { paragraphId: wordId, offset: text.length });
  const lookup = await host.runtime.dispatch('document.preview', { id, view:'word-agent-ast', selector: {
    scope:'paragraph', id:reference.anchor.start.paragraphId,
    offset:reference.anchor.start.offset, limit:reference.anchor.end.offset - reference.anchor.start.offset,
  } });
  assert.equal(lookup.document.revision, reference.revision);
  assert.equal(lookup.content.word.text, text);

  await host.runtime.dispatch('document.command', { id, revision:reference.revision, command:{
    kind:'word.setRunFormat', paragraphId:reference.anchor.start.paragraphId,
    startOffset:reference.anchor.start.offset, endOffset:reference.anchor.end.offset, format:{ color:'#5a168c' },
  } });
  const selectedRun = () => evaluate(`[...${ui(paragraph)}?.querySelectorAll('span') ?? []]
    .some(run => run.textContent === ${JSON.stringify(text)} && getComputedStyle(run).color === 'rgb(90, 22, 140)')`);
  await until(selectedRun, 'the native selection edit repaints the affected Word text range');
  await saveDocument();
  await reopenSavedOffice(selectionSource, paragraph);
  await until(selectedRun, 'the compiled Word file paints the same selected run when reopened');
  assert.equal(await evaluate(ui(paragraph) + '.textContent'), initialText);
  const path = join(project, selectionSource);
  const xml = Buffer.from(unzipSync(readFileSync(path))['word/document.xml']).toString();
  assert.match(xml, /<w:color w:val="5A168C"\s*\/>[\s\S]*?<w:t>Selected<\/w:t>/iu);
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'docx-42-reference-range-reopened.docx'));
  await shot('docx-42-native-range-reopened');
  passed('DOCX-R404', 'DOCX-R405', 'DOCX-R406', 'DOCX-U013', 'DOCX-U014');

  await toggleMax(false);
  const remove = '.composer-attachment[data-reference-kind=document] > button:last-child';
  await hit('remove the test native range from the composer', remove);
  await until(async () => !(await draft()).some(item => item.documentId === id), 'leave the workspace composer clear');
  await resize(1280, 900);
}

export async function checkDocxAstProjection({ openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate,
  until, shot, passed, hit, toggleMax, resize, project, savedChecklistSamples, host, ui }) {
  const picture = firstPaper + ' [data-word-picture] img';
  const source = firstPaper + ' [data-paragraph]';
  const tab = name => '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
  const select = name => hit('show editor tab for ' + name, tab(name));
  const tailId = 'word:para:00004208';
  const editedId = 'word:para:00004207';
  const leading = 'Calibration replay witness';
  const expanded = leading + ' ' + 'The quality auditor checks the station log and writes down the control reading. '.repeat(120);
  const target = id => '.document-body [data-paragraph=' + JSON.stringify(id) + ']';
  const pageOf = id => evaluate(ui(target(id)) + '?.closest("[data-document-page]")?.dataset.documentPage');
  const editedMarker = () => evaluate(ui(target(editedId)) + '?.textContent.startsWith(' + JSON.stringify(leading) + ')');
  await resize(1536, 960);
  await evaluate(`(() => {
    const transport = window.fetch.bind(window);
    const test = window.__wordProjection = { responses: [], assets: [], forbidden: [], held: null, aborts: 0 };
    test.restore = () => { window.fetch = transport; delete window.__wordProjection; };
    window.fetch = async (url, init) => {
      const item = typeof init?.body === 'string' && init.body.startsWith('{') ? JSON.parse(init.body) : undefined;
      const action = item?.action, args = item?.args;
      if (test.assetId && ['document.download','document.export','file.read','file.write'].includes(action)) test.forbidden.push(action);
      const response = await transport(url, init);
      if (!response.ok) return response;
      if (action === 'document.open' && args.path?.endsWith('/' + ${JSON.stringify(picturedSource)})) {
        test.assetId = (await response.clone().json()).result.id;
      }
      if (action === 'document.resource' && args.id === test.assetId) test.assets.push(args.resource);
      if (action !== 'document.preview' || (!test.assetId || args.id !== test.assetId) && args.id !== test.target) return response;
      const { result } = await response.clone().json();
      if (!result.content.word) return response;
      if (args.id === test.target) {
        test.responses.push(result.document.revision);
        if (test.hold) {
          test.hold = false;
          return new Promise(resolve => {
            init.signal?.addEventListener('abort', () => { test.aborts++; }, { once:true });
            test.held = result.document.revision;
            test.release = () => { test.released = true; resolve(response); };
          });
        }
        return response;
      }
      const { kind, format, word, resources } = result.content;
      test.assetAst = { paragraphs:word.blocks.length, resources:Object.keys(resources).length };
      return Response.json({ result:{ document:result.document, content:{ kind, format, word, resources } } });
    };
  })()`);
  await openOffice(picturedSource, source);
  await until(() => evaluate(ui(picture) + '?.naturalWidth > 0'), 'the Word paper paints its referenced image from native AST and resource handles alone');
  const projected = await evaluate('window.__wordProjection.assetAst');
  assert.ok(projected?.paragraphs > 0 && projected?.resources > 0);
  assert.ok(await evaluate('window.__wordProjection.assets.some(part => part.startsWith("word/media/"))'));
  assert.deepEqual(await evaluate('window.__wordProjection.forbidden'), []);
  await shot('docx-23-rendered-from-ast-and-resources');
  passed('DOCX-R409');

  await toggleMax(false);
  await openOffice(selectionSource, source);
  const id = await activeDocument();
  const original = await host.runtime.dispatch('document.preview', { id });
  const baseline = await pageOf(tailId);
  const originalHeading = await pageOf('word:para:00004203');
  assert.equal(baseline, '1');
  const search = async id => (await host.runtime.dispatch('document.preview', { id, view:'word-agent-ast',
    selector:{ scope:'search', query:leading } })).content.word.items;
  assert.deepEqual(await search(id), []);
  await select(picturedSource);
  await until(() => evaluate(ui(picture) + '?.naturalWidth > 0'), 'the other Word tab is active');
  await evaluate(`window.__wordProjection.target = ${JSON.stringify(id)}; window.__wordProjection.hold = true`);
  await select(selectionSource);
  await until(() => evaluate('window.__wordProjection.held === ' + original.document.revision), 'a real old-revision response is in flight');
  await select(picturedSource);
  await until(() => evaluate('window.__wordProjection.aborts === 1'), 'switching tabs cancels the pending earlier projection');
  await host.runtime.dispatch('document.mode', { id, edit:true });
  await host.runtime.dispatch('document.command', { id, command:{ kind:'word.setParagraph', paragraphId:editedId, runs:[{ text:expanded }] } });
  const revision = (await host.runtime.dispatch('document.status', { id })).revision;
  assert.ok(revision > original.document.revision);
  await select(selectionSource);
  await until(editedMarker, 'the latest edited AST displays its replacement text');
  await until(async () => Number(await pageOf(tailId)) > Number(baseline), 'editing one AST paragraph reflows later paper content');
  const reflowedPage = await pageOf(tailId);
  assert.equal(await pageOf('word:para:00004203'), originalHeading);
  assert.ok(await evaluate('window.__wordProjection.responses.includes(' + revision + ')'));
  await evaluate('window.__wordProjection.release()');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  assert.equal(await activeDocument(), id);
  assert.equal(await editedMarker(), true);
  assert.equal(await pageOf(tailId), reflowedPage);
  assert.ok(await evaluate('window.__wordProjection.released'));
  assert.equal((await search(id))[0]?.paragraphId, editedId);
  await shot('docx-42-current-revision-reflow');
  await evaluate('window.__wordProjection.restore()');

  await saveDocument();
  await reopenSavedOffice(selectionSource, source);
  await until(editedMarker, 'the recompiled document recreates the same reflow');
  assert.equal(await pageOf(tailId), reflowedPage);
  assert.equal((await search(await activeDocument()))[0]?.paragraphId, editedId);
  const path = join(project, selectionSource);
  const xml = Buffer.from(unzipSync(readFileSync(path))['word/document.xml']).toString();
  assert.match(xml, /Calibration replay witness/u);
  assert.doesNotMatch(xml, /data-document-page|data-paragraph|word-agent-ast/u);
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'docx-42-reflow-reopened.docx'));
  await shot('docx-42-reopened-native-reflow');
  passed('DOCX-A012', 'DOCX-A014', 'DOCX-R407', 'DOCX-R413');
  await toggleMax(false);
  await resize(1280, 900);
}
