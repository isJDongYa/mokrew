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
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';

// Keep collection observable in an isolated process without changing the engine's GC policy.
if (!global.gc) {
  const child = spawnSync(process.execPath, ['--expose-gc', fileURLToPath(import.meta.url)], {stdio:'inherit'});
  if (child.error) throw child.error;
  process.exit(child.status ?? 1);
}
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open} = await import('../xlsx-session.mjs');
const options = {preview:false};
const sheet = 'workbook:sheet:1';
const set = (cell,value) => ({kind:'sheet.setCell',sheet,cell,value});
const read = (book,selector) => book.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const cell = (book,cell) => read(book,{scope:'cell',sheetId:sheet,cell}).cell;
const inspect = book => book.historyInfo({breakdown:true});
const changes = book => book.changes({generation:book.state().generation});
const filename = 'private-doc-8472.xlsx';
const seed = blank(filename, options);
seed.apply(set('A1','private-source-8472'));
const bytes = seed.save();
seed.close();

function trail(book, kinds) {
  const entries = book.auditTrail();
  assert.deepEqual(entries.map(item=>item.kind),kinds);
  for (const item of entries) {
    assert.ok(Object.isFrozen(item));
    assert.deepEqual(Object.keys(item).sort(),['actor','approved','generation','kind','nodes','parts','sessionId','time']);
    assert.equal(item.sessionId,book.state().id);
    assert.equal(item.actor,'local');
    assert.equal(item.approved,false);
    assert.ok(Number.isInteger(item.generation) && Number.isFinite(Date.parse(item.time)));
    assert.ok(item.nodes > 0 && item.parts > 0);
  }
  assert.doesNotMatch(JSON.stringify(entries),/private-|8472\.xlsx|UNDEFINED_AUDIT_FN|Sheet1!|<worksheet/iu);
  entries.length = 0;
  assert.equal(book.auditTrail().length,kinds.length);
}

test('C-030 open, AST read, committed edits, undo and redo, derived publication, save, reopen and close',()=>{
  const book = open(filename,bytes,options);
  const initial = book.state();
  trail(book,[]);
  assert.equal(cell(book,'A1').value,'private-source-8472');
  for (const scope of ['overview','diagnostics','package']) read(book,{scope});
  const handle = book.observeCell(sheet,'A1');
  assert.equal(book.resolveCell(handle).cell,'A1');
  const plan = book.prepare(set('C2','private-draft-8472'));
  assert.equal(book.cancel(plan.token),true);
  assert.deepEqual(book.state(),initial);
  trail(book,[]);
  assert.ok(book.apply(set('B2','private-value-8472')).changed);
  trail(book,['sheet.setCell']);
  assert.equal(changes(book).direction,'apply');
  assert.ok(changes(book).items.some(node=>node.endsWith(':B2')));
  assert.ok(book.undo());
  assert.equal(changes(book).direction,'undo');
  assert.equal(cell(book,'B2').present,false);
  assert.ok(book.redo());
  assert.equal(changes(book).direction,'redo');
  const kinds = ['sheet.setCell','undo','redo'];
  trail(book,kinds);
  const before = {audit:book.auditTrail(),history:inspect(book),state:book.state()};
  const derived = book.applyDerived(set('C3',19));
  assert.equal(cell(book,'C3').value,19);
  assert.equal(changes(book).direction,'derived');
  assert.equal(book.state().generation,before.state.generation+1);
  assert.equal(book.state().revision,before.state.revision);
  assert.deepEqual(inspect(book),before.history);
  assert.deepEqual(book.auditTrail(),before.audit);
  derived.rollback();
  assert.equal(changes(book).direction,'rollback');
  assert.equal(cell(book,'C3').present,false);
  assert.deepEqual(book.auditTrail(),before.audit);
  assert.ok(book.serialize().byteLength);
  assert.ok(book.outputReceipt());
  const saved = book.save();
  assert.equal(book.state().dirty,false);
  assert.deepEqual(book.auditTrail(),before.audit);
  const copy = open('reopened.xlsx',saved,options);
  assert.notEqual(copy.state().id,book.state().id);
  assert.equal(cell(copy,'B2').value,'private-value-8472');
  trail(copy,[]);
  copy.close();
  trail(book,kinds);
  book.close();
  assert.deepEqual(book.auditTrail(),[]);
  assert.throws(()=>book.apply(set('C4',4)),{code:'XLSX_CLOSED'});
  assert.throws(()=>book.resolveCell(handle),{code:'XLSX_CLOSED'});
  assert.throws(()=>book.changes({generation:book.state().generation}),{code:'XLSX_CLOSED'});
  assert.deepEqual(book.auditTrail(),[]);
});

test('C-030 batch failure and formula diagnosis locate the exact sheet and cell without auditing original text',()=>{
  const book = open(filename,bytes,options);
  const pin = book.ast();
  assert.throws(()=>book.apply({kind:'document.batch',commands:[set('D2','private-rolled-back-8472'),set('XFE9',12)]}),
    error=>{
      assert.equal(error.code,'XLSX_INVALID_ARGUMENT');
      assert.deepEqual([error.commandIndex,error.commandKind,error.sheetId,error.cell],[1,'sheet.setCell',sheet,'XFE9']);
      assert.doesNotMatch(error.message,/private-/u);
      return true;
    });
  assert.equal(book.ast(),pin);
  assert.equal(cell(book,'D2').present,false);
  trail(book,[]);
  book.apply({...set('B2',null),formula:{kind:'normal',text:'UNDEFINED_AUDIT_FN(1)'}});
  const issue = read(book,{scope:'diagnostics',sheetId:sheet}).items.find(item=>item.kind==='formula');
  assert.deepEqual([issue.sheetId,issue.cell,issue.source,issue.code],[sheet,'B2','Sheet1!B2','#NAME?']);
  assert.doesNotMatch(JSON.stringify(issue),/private-/u);
  trail(book,['sheet.setCell']);
  book.close();
});

test('C-030 replay identifies its actor, a saved derived value survives a late rollback without adding user commands',()=>{
  const book = open(filename,bytes,options);
  book.replay(set('A2','private-replay-8472'));
  assert.equal(book.auditTrail().length,1);
  assert.equal(book.auditTrail()[0].actor,'replay');
  const audit = book.auditTrail();
  assert.doesNotMatch(JSON.stringify(audit),/private-/u);
  const change = book.applyDerived(set('C5',17));
  assert.equal(changes(book).direction,'derived');
  const saved = book.save();
  const savedState = book.state();
  change.rollback();
  assert.deepEqual(book.state(),savedState);
  assert.equal(cell(book,'C5').value,17);
  assert.deepEqual(book.auditTrail(),audit);
  const copy = open('derived.xlsx',saved,options);
  assert.equal(cell(copy,'C5').value,17);
  trail(copy,[]);
  book.close();
  copy.close();
});

async function collected(ref, label) {
  for (let i=0;i<8;i++) {
    await setImmediate();
    global.gc();
    if (ref.deref() === undefined) return;
  }
  assert.fail(label + ' is still reachable');
}

test('C-030 old snapshots expire on history eviction and fork, audit retains the last 1024 actions, close releases both', async()=>{
  const book = open(filename,bytes,{...options,historyLimit:2});
  const original = new WeakRef(book.ast());
  book.apply(set('D1','private-first-8472'));
  const oldest = new WeakRef(book.ast());
  const firstAction = new WeakRef(book.auditTrail()[0]);
  for (let i=2;i<=4;i++) book.apply(set('D1',i));
  assert.equal(inspect(book).discarded,2);
  assert.equal(inspect(book).undo,2);
  await collected(oldest,'evicted AST');
  const discarded = new WeakRef(book.ast());
  assert.ok(book.undo());
  book.apply(set('D1',5));
  assert.equal(book.redo(),false);
  await collected(discarded,'discarded redo AST');
  for (let i=0;i<515;i++) {
    assert.ok(book.undo());
    assert.ok(book.redo());
  }
  const generation = book.state().generation;
  assert.equal(book.auditTrail().length,1024);
  assert.equal(book.auditTrail()[0].generation,generation-1023);
  assert.equal(book.auditTrail().at(-1).generation,generation);
  await collected(firstAction,'evicted audit row');
  const current = new WeakRef(book.ast());
  const latest = new WeakRef(book.auditTrail().at(-1));
  book.serialize();
  const pending = book.prepare(set('E1','private-pending-8472'));
  book.close();
  assert.equal(book.ast(),undefined);
  assert.equal(book.outputReceipt(),undefined);
  assert.equal(book.cancel(pending.token),false);
  assert.deepEqual(book.auditTrail(),[]);
  const history = inspect(book);
  assert.deepEqual([history.bytes,history.undo,history.redo,history.discarded],[0,0,0,0]);
  assert.ok(Object.values(history.usage).every(value=>value===0));
  await collected(original,'closed original AST');
  await collected(current,'closed AST');
  await collected(latest,'closed audit row');
  assert.equal(book.ast(),undefined); // The closed session itself remains alive.
});
