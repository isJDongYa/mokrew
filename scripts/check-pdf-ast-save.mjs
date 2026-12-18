import assert from 'node:assert/strict';
import fs from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import { dirname } from 'node:path';
import { spawn } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import test from 'node:test';
import * as canvas from '@napi-rs/canvas';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = (name, file) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', file)).href);
const { RunningTree } = await load('tree', 'startup.js');
const { versionOf } = await load('contracts', 'file-text.js');
const { documentEngine } = await load('contracts', 'document-engine.js');
const { create: createPdf } = await load('growth.document.pdf', 'format.js');
const { createBlankPdf } = await load('growth.document.pdf', 'blank-pdf.js');
const { readPdfDocumentBuffer } = await load('growth.document.pdf', 'engine/pdfRuntime/pdfEngine.js');

// Standalone callers can still exercise a newly created document. The
// acceptance runner supplies a registered image-only source and a private
// evidence directory. Its original content must survive each injected fault.
const sample = process.argv[2] && join(resolve(process.argv[2]), 'pdf-05-image-only-ocr.pdf');
function retain(name, bytes) {
  if (!process.argv[3]) return;
  const output = resolve(process.argv[3]);
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name + '.pdf'), bytes);
}

async function openedPdf() {
  const scratch = mkdtempSync(join(tmpdir(), 'mokrew-pdf-save-'));
  const folder = join(scratch, 'workspace');
  mkdirSync(folder);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(scratch, 'default-workspace');
  const runtime = new RunningTree(join(scratch, 'state'));
  const close = async () => {
    try { await runtime.close(); }
    finally { rmSync(scratch, { recursive: true, force: true }); }
  };
  try {
    const workspace = await runtime.dispatch('workspace.add', { path: folder });
    const file = join(folder, 'save-witness.pdf');
    const original = sample ? readFileSync(sample) : Buffer.from(createBlankPdf());
    writeFileSync(file, original);
    const { id } = await runtime.dispatch('document.open', { workspace: workspace.id, path: file });
    const args = { id, workspace: workspace.id };
    await runtime.dispatch('document.mode', { ...args, edit: true });
    const append = (text, y) => runtime.dispatch('document.command', { ...args,
      command: { kind: 'pdf.appendText', pageNumber: 1, x: 30, y, text } });
    const preview = async () => (await runtime.dispatch('document.preview', { ...args, page: 1 })).content;
    const status = () => runtime.dispatch('document.status', args);
    const save = path => runtime.dispatch('document.save', { ...args, path });
    const history = direction => runtime.dispatch('document.command',{...args,direction});
    return { runtime, file, original, close, append, preview, status, save, history, args };
  } catch (error) {
    await close();
    throw error;
  }
}

const textRuns = projection => projection.pages[0].textItems.map(item => item.text);
const reopenedTextRuns = async (file, bytes) => textRuns(await readPdfDocumentBuffer(file, bytes));

test('PDF-C008/C011 keep the current AST dirty and the last valid PDF after a failed atomic publication', async () => {
  const document = await openedPdf();
  let owner;
  let files;
  try {
    await document.append('Pending after publication failure', 100);
    const before = await document.preview();
    assert.equal((await document.status()).dirty, true);
    owner = document.runtime.tree.startById('mokrew.documents');
    files = owner.files;
    let attempted;
    const patchedFiles = Object.create(files, { atomicWrite: { value(target, bytes, mode) {
      if (realpathSync(target) !== realpathSync(document.file)) return files.atomicWrite(target, bytes, mode);
      attempted = Buffer.from(bytes);
      throw new Error('Synthetic PDF publication failure');
    } } });
    owner.files = patchedFiles;
    await assert.rejects(document.save(), /Synthetic PDF publication failure/u);
    owner.files = files;
    assert.ok(attempted, 'the compiler produced bytes and save reached atomic publication');
    assert.deepEqual(await reopenedTextRuns(document.file, attempted), ['Pending after publication failure']);
    assert.deepEqual(readFileSync(document.file), document.original);
    const after = await document.preview();
    assert.deepEqual(after.astRevision, before.astRevision);
    assert.deepEqual(textRuns(after), ['Pending after publication failure']);
    assert.equal((await document.status()).dirty, true);
    await document.save();
    assert.equal((await document.status()).dirty, false);
    assert.deepEqual(await reopenedTextRuns(document.file, readFileSync(document.file)), ['Pending after publication failure']);
  } finally {
    if (owner && files) owner.files = files;
    await document.close();
  }
});

for (const race of ['editor','agent','competing']) test(race==='agent'
  ? 'PDF-KT-005 Agent receipt binds the published revision while a later human edit stays dirty'
  : race==='competing'
  ? 'PDF-C010/K-049 rejects an older late publication after a newer snapshot was saved'
  : 'PDF-K-049 publishes frozen V1 while V2 remains dirty and undoable', { timeout: 30_000 }, async () => {
  const laterSave=race==='competing';
  const document = await openedPdf();
  const entered = Promise.withResolvers();
  const release = Promise.withResolvers();
  let pending;
  try {
    const contract = documentEngine('pdf');
    const fixture = 'fixture.pdf-ast.save-race';
    let pause = true;
    document.runtime.tree.register({
      declaration: { id: fixture, version: '1.0.0', entry: './fixture.js',
        provides: [contract], needs: [], environment: [], dependencies: [], optionalDependencies: [] },
      start: () => {
        const pdf = createPdf({ context: async () => canvas }, { existsSync, readFileSync }, { spawn });
        const serialize = pdf.serialize.bind(pdf);
        pdf.serialize = async (...args) => {
          const bytes = await serialize(...args);
          if (pause) {
            pause = false;
            entered.resolve(Buffer.from(bytes));
            await release.promise;
          }
          return bytes;
        };
        return pdf;
      },
      release: pdf => pdf.release(),
    });
    await document.runtime.tree.replace('mokrew.documents', contract, fixture);
    await document.append('First compiled revision', 120);
    const oldView = await document.preview();
    const approved=await document.status();
    if (race==='agent') {
      const {workspace,id}=document.args;
      const {id:session}=await document.runtime.dispatch('session.new',{workspace,name:'PDF snapshot receipt'});
      const owner=document.runtime.tree.startById('mokrew.documents');
      const base=owner.context({workspace,session},new AbortController().signal);
      const context={...base,callId:'save-receipt',turnId:'save',session:{...base.session,permissionMode:'approval',
        turns:[{input:{references:[{kind:'document',documentId:id}]},steps:[]}]}};
      const plan=await owner.tools.prepare('document_save',{id,revision:approved.revision},context);
      pending=plan.execute();
    } else pending = laterSave ? assert.rejects(document.save(), /当前文档已变更，请重新保存/u) : document.save();
    const bytes = await Promise.race([entered.promise,pending.then(()=>assert.fail('expected pending serialization'))]);
    retain(laterSave ? 'v1-late' : 'v1-first', bytes);
    assert.deepEqual(await reopenedTextRuns(document.file, bytes), ['First compiled revision']);
    await document.append('Concurrent later edit', 90);
    const updated = await document.preview();
    assert.ok(updated.astRevision.revision > oldView.astRevision.revision);
    assert.deepEqual(textRuns(updated), ['First compiled revision', 'Concurrent later edit']);
    if (laterSave) await document.save();
    release.resolve();
    const receipt=await pending;
    if (race==='agent') {
      assert.ok(receipt.ok);
      const response=JSON.parse(receipt.text);
      assert.deepEqual(response.saved,{id:approved.id,path:document.file,revision:approved.revision,
        version:versionOf(readFileSync(document.file)),historyNode:approved.historyNode});
      assert.ok(response.dirty && response.revision>approved.revision);
      assert.notEqual(response.saved.historyNode,response.historyNode);
      if (process.argv[3]) writeFileSync(join(resolve(process.argv[3]),'published.json'),JSON.stringify({
        approved,receipt:response,astBefore:oldView.astRevision,astAfter:updated.astRevision
      },null,2));
    }
    assert.deepEqual((await document.preview()).astRevision, updated.astRevision);
    assert.equal((await document.status()).dirty, !laterSave);
    if (!laterSave) {
      assert.deepEqual(readFileSync(document.file),bytes);
      assert.deepEqual(await reopenedTextRuns(document.file, readFileSync(document.file)), ['First compiled revision']);
      await document.history('undo');
      assert.equal((await document.status()).dirty, false);
      assert.deepEqual(textRuns(await document.preview()), ['First compiled revision']);
      await document.history('redo');
      assert.equal((await document.status()).dirty, true);
      await document.save();
    }
    assert.equal((await document.status()).dirty, false);
    const finalBytes = readFileSync(document.file);
    assert.deepEqual(await reopenedTextRuns(document.file, finalBytes), ['First compiled revision', 'Concurrent later edit']);
    retain(laterSave ? 'v2-first' : 'v2-final', finalBytes);
  } finally {
    release.resolve();
    await pending?.catch(() => {});
    await document.close();
  }
});

test('PDF-K-036/046 rejection by the state store leaves the earlier history, tool and projection intact',async()=>{
  const document=await openedPdf();
  const owner=document.runtime.tree.startById('mokrew.documents');
  const store=owner.store;
  const read=async()=>{
    let result=await document.runtime.dispatch('tool.invoke',{workspace:document.args.workspace,name:'document_read',
      input:{id:document.args.id,pdf:{scope:'text'}}});
    if (result.detailResource) result=JSON.parse(document.runtime.resources.bytes(result.detailResource));
    return JSON.parse(result.text).content;
  };
  try {
    await document.append('Committed before failure',100);
    const before=await read();
    const status=await document.status();
    let failures=0;
    owner.store=Object.create(store,{write:{value(){failures++;throw new Error('Injected history rejection')}}});
    await assert.rejects(document.append('Must not survive',80),/Injected history rejection/u);
    owner.store=store;
    assert.equal(failures,1);
    assert.deepEqual(await document.status(),status);
    assert.deepEqual(textRuns(await document.preview()),['Committed before failure']);
    assert.deepEqual(await read(),before);
    await document.append('Retried after failure',75);
    assert.deepEqual((await read()).items.map(i=>i.text),['Committed before failure','Retried after failure']);
    await document.history('undo');
    assert.deepEqual(textRuns(await document.preview()),['Committed before failure']);
    await document.history('redo');
    await document.save();
    assert.deepEqual(await reopenedTextRuns(document.file,readFileSync(document.file)),['Committed before failure','Retried after failure']);
  } finally {
    owner.store=store;
    await document.close();
  }
});

test('PDF-K-041/048/173/179 external replacement survives a rejected save and an independent Save As',async()=>{
  const doc=await openedPdf();
  try {
    const twin=doc.file+'.unchanged.pdf';
    await doc.preview();
    await doc.save(twin);
    assert.deepEqual(readFileSync(twin),doc.original);
    assert.equal((await doc.status()).path,realpathSync(twin));
    await doc.append('Private draft',110);
    const foreign=Buffer.concat([doc.original,Buffer.from('\n% another local writer\n')]);
    writeFileSync(twin,foreign);
    await assert.rejects(doc.save(),/外部修改/u);
    assert.deepEqual(readFileSync(twin),foreign);
    assert.equal((await doc.status()).dirty,true);
    assert.deepEqual(textRuns(await doc.preview()),['Private draft']);
    const copy=doc.file+'.rescued.pdf';
    const saved=await doc.save(copy);
    assert.equal(saved.dirty,false);
    assert.equal(saved.path,realpathSync(copy));
    assert.deepEqual(await reopenedTextRuns(copy,readFileSync(copy)),['Private draft']);
    await doc.append('Post Save-As',70);
    await doc.save();
    assert.deepEqual(await reopenedTextRuns(copy,readFileSync(copy)),['Private draft','Post Save-As']);
    assert.deepEqual(readFileSync(twin),foreign);
    assert.deepEqual(readFileSync(doc.file),doc.original);
    retain('external-version', readFileSync(twin));
    retain('rescued-version', readFileSync(copy));
  } finally { await doc.close(); }
});

test('PDF-K-036/046/178 recovery baseline failure and real staged EACCES, ENOSPC, EIO and late source replacement',async()=>{
  const doc=await openedPdf();
  const owner=doc.runtime.tree.startById('mokrew.documents');
  const files=owner.files;
  const {openSync,writeFileSync:write,fsyncSync}=fs;
  function restore(){
    Object.assign(fs,{openSync,writeFileSync:write,fsyncSync});
    syncBuiltinESMExports();
  }
  const read=async()=>{
    let reply=await doc.runtime.dispatch('tool.invoke',{workspace:doc.args.workspace,name:'document_read',
      input:{id:doc.args.id,pdf:{scope:'text'}}});
    if(reply.detailResource) reply=JSON.parse(doc.runtime.resources.bytes(reply.detailResource));
    return JSON.parse(reply.text).content;
  };
  try {
    const before=await read();
    const status=await doc.status();
    const originalRecords=fs.readdirSync(owner.folder);
    owner.files=Object.create(files,{atomicWriteNew:{value(){
      throw new Error('Injected baseline write refusal');
    }}});
    await assert.rejects(doc.append('Discard this',100),/baseline write refusal/);
    owner.files=files;
    assert.deepEqual(await doc.status(),status);
    assert.deepEqual(await read(),before);
    assert.deepEqual(fs.readdirSync(owner.folder),originalRecords);
    await doc.append('Retry after baseline failure',100);
    const changed=await read();
    const directory=realpathSync(dirname(doc.file));
    for(const fault of ['EACCES','ENOSPC','EIO','replacement']) {
      let handle,staging,partial=0;
      const fail=()=>{throw Object.assign(new Error('Write simulation '+fault),{code:fault})};
      const foreign=Buffer.concat([doc.original,Buffer.from('\n% changed while saving\n')]);
      fs.openSync=function(path,flags,...args) {
        if(typeof path==='string' && flags==='wx' && path.endsWith('.tmp') && dirname(path)===directory){
          staging=path;
          if(fault==='EACCES') fail();
          return handle=openSync(path,flags,...args);
        }
        return openSync(path,flags,...args);
      };
      fs.writeFileSync=function(fd,bytes,...args){
        if(fd===handle && handle!==undefined && (fault==='EIO' || fault==='ENOSPC')) {
          partial=Math.floor(bytes.length/2);
          write(fd,bytes.subarray(0,partial));
          fail();
        }
        return write(fd,bytes,...args);
      };
      fs.fsyncSync=function(fd){
        fsyncSync(fd);
        if(fd===handle && fault==='replacement') write(doc.file,foreign);
      };
      syncBuiltinESMExports();
      try {
        await assert.rejects(doc.save(),fault==='replacement'?/外部修改/u:new RegExp(fault));
      } finally {restore()}
      assert.ok(staging);
      assert.equal(existsSync(staging),false);
      if(fault==='EIO'||fault==='ENOSPC') assert.ok(partial>0);
      assert.deepEqual(readFileSync(doc.file),fault==='replacement'?foreign:doc.original);
      assert.deepEqual(await reopenedTextRuns(doc.file,readFileSync(doc.file)),[]);
      assert.equal((await doc.status()).dirty,true);
      assert.deepEqual((await read()).items,changed.items);
      assert.deepEqual(textRuns(await doc.preview()),['Retry after baseline failure']);
      if(fault==='replacement') write(doc.file,doc.original);
      console.log('Measured staging',fault,{partial,removed:true,dirty:true});
    }
    await doc.history('undo');
    assert.deepEqual(textRuns(await doc.preview()),[]);
    await doc.history('redo');
    assert.equal((await doc.save()).dirty,false);
    assert.deepEqual(await reopenedTextRuns(doc.file,readFileSync(doc.file)),['Retry after baseline failure']);
    retain('after-write-failure', readFileSync(doc.file));
  } finally {
    restore();
    owner.files=files;
    await doc.close();
  }
});
