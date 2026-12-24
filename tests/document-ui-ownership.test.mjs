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
import { documentEditorFixture } from './document-editor-fixture.mjs';
import { pdfConversationAnchor, revealPdfAnchor } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-conversation.js';
import { sheetConversationAnchor, revealSheetAnchor } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/ui/sheet-conversation.js';
import { createSlideReferences } from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/ui/slide-conversation.js';
import { createSlideSelection } from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/ui/slide-selection.js';
import { SelectionHistory } from '../dist/tree/node_modules/@mokrew/document/dist/ui/selection-history.js';
import { captureDocumentRevision } from '../dist/tree/node_modules/@mokrew/document/dist/ui/document-output.js';
import { waitForDocumentMatch } from '../dist/tree/node_modules/@mokrew/document/dist/ui/document-search.js';
import assert from 'node:assert/strict';
import test from 'node:test';
import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { restorePdfSelection, samePdfEditorNode, pdfSelectionCaption } from '../dist/tree/node_modules/@mokrew/growth.document.pdf/dist/ui/pdf-selection.js';
import { workbookView } from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/ui/workbook-view.js';

test('document interfaces and the web shell are independent of format packages, including erased types', () => {
  for (const directory of ['packages/document/src', 'packages/growth.web/src/ui']) {
    for (const name of readdirSync(directory, { recursive: true })) {
      if (!name.endsWith('.ts')) continue;
      assert.doesNotMatch(readFileSync(join(directory, name), 'utf8'), /['"]@mokrew\/growth\.document\./u, name);
    }
  }
});

test('window actions accept only the installed workbook extensions', async t => {
  documentEditorFixture(t, { xlsx: ['.xlsx', '.xlsm', '.xltx', '.xltm'], docx: ['.docx'] });
  const { canOpenDocument } = await import('../dist/tree/node_modules/@mokrew/workbench/dist/ui/document-modules.js?installed-workbooks');
  for (const name of ['a.xlsx','B.XLSM','a.xltx','c.xlsm/a.XLTM']) assert.equal(canOpenDocument(name, 'xlsx'), true);
  for (const name of ['a.xls','a.xlsx.php','a.xlsm/b','file','x.docx']) assert.equal(canOpenDocument(name, 'xlsx'), false);
  assert.equal(canOpenDocument('x.docx'), true);
  assert.equal(canOpenDocument('x.pptx','pptx'), false);
});

test('the PDF projection restores reversed endpoints across a newly split native text run', () => {
  const address = { nodeId: 'run', documentId: 'one', streamIndex: 3, textOperandIndex: 2 };
  const old = { editTarget: address, text: 'abcdef', textBlockId: 'body', textBlockStart: 0 };
  const first = { ...old, text: 'abc', editTarget: { ...address, nodeId: 'left' } };
  const last = { ...old, text: 'def', editTarget: { ...address, nodeId: 'right' }, textBlockStart: 3 };
  const prior = { page: 2, text: old, selectedText: true,
    nativeTextRange: { anchor: { item: old, offset: 5 }, focus: { item: old, offset: 1 } },
    textStyleRanges: [{ text: old, start: 1, end: 5 }] };
  const restored = restorePdfSelection(prior, { textItems: [first, last] });
  assert.equal(restored.nativeTextRange.anchor.item, last);
  assert.equal(restored.nativeTextRange.focus.item, first);
  assert.equal(restored.nativeTextRange.anchor.offset, 2);
  assert.deepEqual(restored.textStyleRanges.map(({text, start, end}) => text.text.slice(start, end)), ['bc','de']);
  assert.equal(prior.nativeTextRange.anchor.item, old);
  assert.equal(samePdfEditorNode(address, { ...address, streamIndex: 4 }), false);
  assert.equal(samePdfEditorNode(address, { ...address, textOperandIndex: 0 }), false);
  assert.equal(restorePdfSelection(prior, { textItems: [{ ...old, editTarget: { ...address, documentId: 'two' } }] }), undefined);
});

test('PDF field selection after a revision holds only current field and widget records', () => {
  const field = { id:'customer', value:'new' };
  const widget = { id:'first', page:1 };
  const prior = { page:1, field: { id:'customer', widget:{ id:'first' } },
    fieldWidgets: ['first','removed'].map(id => ({field:{id:'customer'}, widget:{id}})) };
  const restored = restorePdfSelection(prior, {annotations:[widget]}, [field]);
  assert.deepEqual(restored.fieldWidgets, [{field,widget}]);
  assert.equal(restored.field.widget, widget);
  assert.equal(restored.field.value, 'new');
  assert.equal(pdfSelectionCaption(restored)[1], 'Form field');
  assert.equal(restorePdfSelection(prior, {annotations:[]}, []), undefined);
});

test('both worksheet windows reject late reads and disallow structural edits on locked workbooks', async t => {
  const descriptor = Object.getOwnPropertyDescriptor(globalThis, 'localStorage');
  Object.defineProperty(globalThis, 'localStorage', {configurable:true, value:{ getItem:() => 'not an index' }});
  t.after(() => descriptor ? Object.defineProperty(globalThis, 'localStorage', descriptor) : delete globalThis.localStorage);
  const workbook = { sheets: [{ id:'s1',name:'West' }, { id:'s2',name:'West (2)' }], views:[{activeTab:1}] };
  const request = Promise.withResolvers(), window = new AbortController(), cancel = new AbortController();
  const commands = [];
  const binding = { editable:true, storage:'workbook', signal:window.signal, revision:4,
    dispatch: async command => { commands.push(command) }, request: () => request.promise };
  const current = workbookView(workbook, binding);
  assert.equal(current.initial, 1);
  await current.tabCommands.copy('s1', 2);
  assert.deepEqual(commands, [{kind:'workbook.copySheet',sheetId:'s1',position:2,name:'West (3)'}]);
  const locked = workbookView({...workbook, protection:{lockStructure:true}},binding);
  assert.equal(locked.tabCommands, undefined);
  const final = workbookView({...workbook, documentProperties:{custom:[{name:'_MarkAsFinal',value:true}]}},binding);
  assert.equal(final.tabCommands, undefined);
  const cancelled = current.source.read({},cancel.signal);
  cancel.abort();
  request.resolve({document:{revision:4},content:{revision:4}});
  await assert.rejects(cancelled,{name:'AbortError'});
  assert.deepEqual(await current.source.read({},window.signal),{revision:4});
  const stale = workbookView(workbook,{...binding,revision:5});
  await assert.rejects(stale.source.read({},window.signal),{name:'AbortError'});
  window.abort();
  await assert.rejects(current.source.read({},new AbortController().signal),{name:'AbortError'});
});

test('deferred document selection never uses a range from a superseded search', async t => {
  const frame = Object.getOwnPropertyDescriptor(globalThis, 'requestAnimationFrame');
  const frames = [];
  globalThis.requestAnimationFrame = callback => frames.push(callback);
  t.after(() => {
    if (frame) Object.defineProperty(globalThis, 'requestAnimationFrame', frame);
    else delete globalThis.requestAnimationFrame;
  });
  let current = true, mounted;
  const result = waitForDocumentMatch(() => mounted, () => current);
  assert.equal(frames.length, 1);
  mounted = { page: 3 };
  frames.shift()();
  assert.equal(await result, mounted);

  mounted = undefined;
  const stale = waitForDocumentMatch(() => mounted, () => current);
  current = false;
  mounted = { page: 5 };
  frames.shift()();
  assert.equal(await stale, undefined);
  assert.equal(await waitForDocumentMatch(() => mounted, () => true, 0), undefined);
  assert.equal(frames.length, 0);
});

test('document output rejects a different source, later revision and closed view', () => {
  const view = new AbortController(), request = new AbortController();
  const document = { id: 'source', name: 'one', revision: 2, astRevision: 5 };
  const host = { document, signal: request.signal, lifetime: view.signal };
  const job = captureDocumentRevision(host, 'changed');
  assert.equal(job.astRevision, 5);
  job.check(document);
  assert.throws(() => job.check({id: 'unrelated', revision: 2}), /changed/);
  assert.throws(() => job.check({...document, revision: 1}), /changed/);
  assert.throws(() => job.check({ ...document, astRevision: 6 }), /changed/);
  host.document = { ...document, astRevision: 6 };
  assert.throws(job.check, /changed/);
  host.document = { ...document, id: 'other' };
  assert.throws(job.check, /changed/);
  host.document = { ...document, revision: 3 };
  assert.throws(job.check, /changed/);
  request.abort();
  assert.equal(job.signal.aborted, true);
  assert.throws(job.check, { name: 'AbortError' });
  host.signal = new AbortController().signal;
  const next = captureDocumentRevision(host, 'changed');
  view.abort();
  assert.throws(next.check, { name: 'AbortError' });
  assert.throws(() => captureDocumentRevision(host, 'changed'), { name: 'AbortError' });
});

test('selection restoration follows the committed undo edge and drops abandoned redo positions', () => {
  const history = new SelectionHistory();
  history.record(1, 'p1', 'p2');
  history.record(2, 'p2', 'p3');
  history.record(3, 'p3', 'p4');
  assert.equal(history.restore('undo', 3, 2), 'p3');
  assert.equal(history.restore('redo', 2, 3), 'p4');
  history.record(2, 'p2', 'replacement');
  assert.equal(history.restore('redo', 1, 2), 'replacement');
  assert.equal(history.restore('redo', 2, 3), undefined);
  assert.equal(history.restore('undo', 1, 0), 'p1');
  assert.equal(history.restore('edit', 1, 2), undefined);
});

test('typing and replacement preserve the first selection and only refine the committed result', () => {
  const history = new SelectionHistory();
  history.refine(1, 'orphan');
  assert.equal(history.restore('redo', 0, 1), undefined);
  history.record(1, { anchor: 0 }, { anchor: 1 });
  history.record(1, { anchor: 1 }, { anchor: 2 }, true);
  history.refine(1, { anchor: 3 });
  assert.deepEqual(history.restore('undo', 1, 0), { anchor: 0 });
  assert.deepEqual(history.restore('redo', 0, 1), { anchor: 3 });
  history.record(2, undefined, 'provisional');
  history.record(2, 'fallback', 'new', true);
  assert.equal(history.restore('undo', 2, 1), 'fallback');
  history.discardFrom(2);
  assert.equal(history.restore('redo', 1, 2), undefined);
  assert.deepEqual(history.restore('redo', 0, 1), { anchor: 3 });
  history.clear();
  assert.equal(history.restore('undo', 1, 0), undefined);
});

test('independent views cannot share a selection or review target at the same cursor', () => {
  const a = new SelectionHistory(), b = new SelectionHistory();
  const notes = { id: undefined, resolvedIndex: 0 };
  a.record(1, { id: 'review-1' }, notes);
  b.record(1, { page: 1 }, { page: 3 });
  assert.deepEqual(a.restore('redo', 0, 1), notes);
  assert.deepEqual(b.restore('redo', 0, 1), { page: 3 });
  a.clear();
  assert.deepEqual(b.restore('undo', 1, 0), { page: 1 });
});

test('slide selections stay scoped to each viewport, ignoring hidden or locked descendants', () => {
  const page = {id:'p1', elements:[
    {id:'visible'}, {id:'group',hidden:true,children:[{id:'child'}]},
    {id:'locked',locks:{noSelect:true},children:[{id:'inherited'}]},
  ]};
  const cursor = {shapes:['missing','child','inherited','visible']};
  const first = createSlideSelection(cursor, {}), second = createSlideSelection(cursor, {});
  first.remember(page.id);
  cursor.shapes.length = 0;
  assert.equal(second.recall(page), undefined);
  assert.deepEqual(first.recall(page).ids, ['visible']);
  assert.deepEqual(first.available(page, {ids:['child','inherited']}, true).ids, ['child']);
  first.remember(page.id);
  assert.equal(first.recall(page), undefined);
});

test('restoring a slide checks table merges and chart visibility against the current AST view', () => {
  const focus = createSlideSelection({}, {});
  const page = {elements:[
    {id:'t',type:'table',columns:[{},{},{}],rows:[{cells:[
      {id:'a',row:0,column:0}, {id:'b',row:0,column:1}, {id:'c',row:0,column:2,horizontalMerge:true},
    ]}]},
    {id:'c',type:'chart',chartAppearance:{hiddenSeries:[2],titlePresent:false}},
  ]};
  const table = (cell, cellEnd) => focus.available(page,{ids:['t'],cell,cellEnd});
  assert.equal(table('a','b').cellEnd,'b');
  assert.equal(table('a','c').cellEnd,undefined);
  assert.equal(table('c','b').cell,undefined);
  const chart = target => focus.available(page,{ids:['c'],chart:target}).chart;
  assert.deepEqual(chart({kind:'series',seriesIndex:2}),{kind:'plot'});
  assert.deepEqual(chart({kind:'title'}),{kind:'area'});
  assert.deepEqual(chart({kind:'legend'}),{kind:'area'});
  assert.equal(focus.available(page,{ids:['c','t'],chart:{kind:'title'},cell:'a'}).cell,undefined);
});

test('slide navigation tracks copied active page, last-page deletion and retained thumbnail focus', () => {
  const thumbnails = {ids:new Set()}, changes = [];
  const cursor = {
    presentation:{slides:['a','b','c','d'].map(id=>({id}))}, slide:0, thumbnails,
    documentRoot:{querySelector:()=>null}, openPage:number=>changes.push(number),
  };
  const focus = createSlideSelection(cursor, {
    syncThumbnails:focused=>changes.push([focused,thumbnails.pivot,...thumbnails.ids]),
  });
  focus.finishNavigation({kind:'copy',active:'b',slideIds:['a','b']},undefined,new Set(['a','b']));
  assert.deepEqual(changes,[4,['d','d','c','d']]);
  cursor.presentation.slides.pop();
  focus.finishNavigation({kind:'delete',active:'d',position:3});
  assert.deepEqual(changes.slice(-2),[3,['c','c','c']]);
  focus.finishNavigation({kind:'retain',active:'b'},{ids:['a','d','b']});
  assert.deepEqual(changes.slice(-2),[2,['b','b','a','b']]);
});

test('worksheet references distinguish the formula bar, disjoint selections and an outside cell', () => {
  const selected = { sheet: 'Revenue', cell: 'B4', range: 'B4:C6', ranges: ['B4:C6', 'F8:G8'] };
  const target = (cell, row, column) => ({ matches: () => !cell, closest: () => ({ dataset: { cell, row, column } }) });
  const ref = sheetConversationAnchor(target('G8', 8, 7), selected);
  assert.deepEqual(ref.ranges, selected.ranges);
  selected.ranges.pop();
  assert.deepEqual(ref.ranges, ['B4:C6', 'F8:G8']);
  assert.deepEqual(sheetConversationAnchor(target(), selected).ranges, ['B4']);
  assert.deepEqual(sheetConversationAnchor(target('D4', 4, 4), selected).ranges, ['D4']);
  let restored;
  const view = { restoreSelection(selection) { restored = selection } };
  assert.equal(revealSheetAnchor(ref, view), true);
  assert.deepEqual(restored.active, { row: 4, column: 2 });
  assert.deepEqual(restored.extent, { row: 6, column: 3 });
  assert.deepEqual(restored.additional[0].start, { row: 8, column: 6 });
  assert.equal(revealSheetAnchor(ref), false);
  assert.equal(revealSheetAnchor({ ...ref, ranges: ['#REF!'] }, view), false);
});

test('presentation references restore a table text range only on its own cell', () => {
  const range = { slideId: '256', shapeId: '7', cellId: 'a', start: 1, end: 4 };
  const capture = () => ({ slideId: '256', ids: ['7'], cell: 'a', range });
  const target = id => ({ closest: selector => selector.startsWith('.slide-surface')
    ? { dataset: { slideId: '256' } } : selector === '[data-slide-cell]' ? { dataset: { slideCell: id } } : null });
  let selection;
  const references = createSlideReferences({ capture, restore(value) { selection = value; return true } });
  const ref = references.capture(target('a'));
  assert.deepEqual(ref.range, { shapeId: '7', start: 1, end: 4 });
  assert.equal(references.capture(target('b')).range, undefined);
  assert.equal(references.reveal(ref), true);
  assert.deepEqual(selection.range, range);
  assert.equal(createSlideReferences({ capture, restore: () => false }).reveal(ref), false);
});

test('PDF references preserve AST addresses, area corners and native text offsets', () => {
  const target = { closest: () => null };
  const pages = [{ pageNumber: 2, astSelection: { nodeId: 'page2', revision: 7 } }];
  const editTarget = { nodeId: 'text', revision: 7, occurrenceId: 'occurrence-1' };
  const text = { text: '文字选择', editTarget };
  const range = { start: 2, end: 4 };
  const selection = { page: 2, text, textRange: range };
  const ref = pdfConversationAnchor(target, selection, pages);
  assert.deepEqual(ref.text, range);
  assert.deepEqual(ref.targets, [{ type: 'text', address: editTarget }]);
  assert.equal(pdfConversationAnchor(target, { ...selection, textRange: { start: 2, end: 5 } }, pages).text, undefined);
  const box = { x: 10, y: 20, width: 30, height: 12 };
  const area = pdfConversationAnchor(target, { page: 2, box, selectedArea: true }, pages);
  assert.deepEqual(area.targets, [{ type: 'page', address: pages[0].astSelection }]);
  assert.equal(revealPdfAnchor(ref), false);
  const calls = [];
  const reader = { jump: page => calls.push(page), showOcrRegion: (...args) => calls.push(args) };
  assert.equal(revealPdfAnchor(ref, reader), true);
  assert.equal(revealPdfAnchor(area, reader), true);
  assert.deepEqual(calls, [2, [2, [10, 20, 40, 32]]]);
  assert.equal(pdfConversationAnchor(target, { page: 2 }, pages), undefined);
});
