import { captureOutput } from '../dist/tree/node_modules/@mokrew/document/dist/ui/document-output.js';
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
  const prior = Object.getOwnPropertyDescriptor(globalThis, 'document');
  t.after(() => prior ? Object.defineProperty(globalThis, 'document', prior) : delete globalThis.document);
  const documentEditors = JSON.stringify({xlsx:['.xlsx','.xlsm','.xltx','.xltm'],docx:['.docx']});
  Object.defineProperty(globalThis, 'document', {configurable:true, value:{documentElement:{dataset:{documentEditors}}}});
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
  const job = captureOutput(host, 'changed');
  assert.equal(job.astRevision, 5);
  job.check(document);
  assert.throws(() => job.check({id: 'unrelated', revision: 2}), /changed/);
  assert.throws(() => job.check({...document, revision: 1}), /changed/);
  host.document = { ...document, id: 'other' };
  assert.throws(job.check, /changed/);
  host.document = { ...document, revision: 3 };
  assert.throws(job.check, /changed/);
  request.abort();
  assert.equal(job.signal.aborted, true);
  assert.throws(job.check, { name: 'AbortError' });
  host.signal = new AbortController().signal;
  const next = captureOutput(host, 'changed');
  view.abort();
  assert.throws(next.check, { name: 'AbortError' });
  assert.throws(() => captureOutput(host, 'changed'), { name: 'AbortError' });
});
