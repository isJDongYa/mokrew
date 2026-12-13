import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { chmodSync, copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/docx');
const output = resolve(process.argv[3] ?? 'dist/test-results/docx-versions-native');
const { RunningTree } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/startup.js')).href);
const register = 'docx-61-version-register.docx';
const diskFile = 'docx-61-external-register.docx';
const reviewed = 'docx-61-annotated-share.docx';
const oldText = 'Package Custody Register';
const localTitle = 'Editor Schedule at Bay 61';
const diskTitle = 'Disk Reading at Bay 61';
const reviewText = 'Local review at Bay 61 requires a second witness.';
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const fixture = name => join(fixtures, name);
mkdirSync(output, { recursive:true });

async function withDocument(name, testCase) {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-docx-61-')));
  const project = join(root, 'project');
  const data = join(root, 'data');
  mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'default');
  const path = join(project, name);
  copyFileSync(fixture(name), path);
  let runtime = new RunningTree(data);
  try {
    const workspace = await runtime.dispatch('workspace.add', { path:project, name:'Version tests' });
    const scope = { workspace:workspace.id, homeWorkspace:workspace.id };
    const call = (action, args = {}) => runtime.dispatch(action, { ...scope, ...args });
    const opened = await call('document.open', { path });
    const restart = async () => {
      await runtime.close();
      runtime = new RunningTree(data);
    };
    const preview = async (id, part = {}) => (await call('document.preview', { id, ...part })).content;
    const copy = async (id, target, kind, version) => {
      const state = await call('document.status', { id });
      return call('document.save', { id, path:target, copy:kind, version, revision:state.revision });
    };
    await testCase({ call, preview, copy, restart, id:opened.id, path, project, scope, runtime });
  } finally {
    await runtime.close();
    rmSync(root, { force:true, recursive:true });
  }
}

test('DOCX-K-014/015/238 unsaved AST remains addressable after disconnection and competing saves', () =>
  withDocument('docx-04-multilingual-formatting.docx',async ({call,runtime,id,path,project})=>{
    await call('document.mode',{id,edit:true});
    const read = async (target,word) => {
      let reply = await call('tool.invoke',{name:'document_read',input:{...target,word}});
      if (reply.detailResource) reply=JSON.parse(runtime.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok,true);
      return JSON.parse(reply.text);
    };
    const overview = await read({id},{scope:'search',query:'普通文字 Normal'});
    const paragraphId=overview.content.word.items[0].paragraphId;
    const selector={scope:'paragraph',id:paragraphId};
    const change = text=>({kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:0,text});
    const atStart = await read({path},selector);
    await call('document.command',{id,revision:overview.document.revision,command:change('甲')});
    const live=await read({id},selector);
    assert.equal(live.content.word.text,'甲'+atStart.content.word.text);
    const version = await call('document.status',{id});
    const disk=await read({path},selector);
    assert.equal(disk.source.kind,'saved');
    assert.equal(disk.source.version,atStart.source.version);
    assert.equal(disk.content.word.text,atStart.content.word.text);
    const initial=readFileSync(path);
    const {createDocxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js')).href);
    const outside=open(path,initial);
    outside.apply(change('外'));
    const external=outside.save();
    rmSync(path);
    assert.deepEqual(await read({id},selector),live);
    assert.equal((await call('document.preview',{id,view:'word-reference-selection',materialize:true,
      anchor:{format:'docx',start:{paragraphId,offset:0},end:{paragraphId,offset:5}}})).content.text,'甲普通文字');
    await assert.rejects(read({path},selector));
    writeFileSync(path,external);
    const competing=await read({path},selector);
    assert.notEqual(competing.source.version,disk.source.version);
    assert.equal(competing.content.word.text,'外'+atStart.content.word.text);
    assert.equal((await read({id},selector)).content.word.text,live.content.word.text);
    await assert.rejects(call('document.save',{id}),{code:'word-save-conflict'});
    const conflict=await call('document.status',{id});
    assert.equal(conflict.cursor,version.cursor);
    assert.equal(conflict.revision,version.revision);
    assert.equal(conflict.dirty,true);
    const output=join(project,'my copy.docx');
    await call('document.save',{id,path:output});
    assert.deepEqual(readFileSync(path),external);
    assert.equal((await read({path:output},selector)).content.word.text,live.content.word.text);
    await call('document.command',{id,command:change('续')});
    await call('document.save',{id});
    assert.equal((await read({path:output},selector)).content.word.text,'续'+live.content.word.text);
    assert.deepEqual(readFileSync(path),external);
  }));

test('DOCX-E267 recovers the previous usable disk backup to a distinct Word file after restart', () => withDocument(register, async ({ call, preview, copy, restart, id, path, project }) => {
  const initial = readFileSync(path);
  await call('document.mode', { id, edit:true });
  const append = text => call('document.command', { id, command:{ kind:'word.insertParagraph', text } });
  await append('First native checkpoint at Bay 61.');
  await call('document.save', { id });
  const first = readFileSync(path);
  const beforeSecond = await preview(id, { view:'word-file-versions' });
  assert.equal(beforeSecond.backup.version, hash(initial));
  assert.equal(beforeSecond.disk.file.version, hash(first));
  await append('Second native checkpoint replaced the live file.');
  await call('document.save', { id });
  const second = readFileSync(path);
  await call('document.discard', { id });
  await restart();
  const reopened = (await call('document.open', { path })).id;
  const versions = await preview(reopened, { view:'word-file-versions' });
  assert.equal(versions.backup.version, hash(first));
  assert.equal(versions.loadedVersion, hash(second));
  assert.equal(versions.conflict, false);
  const target = join(project,'backup-recovered.docx');
  await assert.rejects(copy(reopened, target, 'word-backup', hash(initial)), /备份已变更/u);
  const saved = await copy(reopened, target, 'word-backup', versions.backup.version);
  assert.equal(saved.version, hash(first));
  assert.deepEqual(readFileSync(target), first);
  assert.deepEqual(readFileSync(path), second);
  await assert.rejects(copy(reopened, target, 'word-backup', versions.backup.version), /EEXIST/u);
  const recovered = (await call('document.open', { path:target })).id;
  const word = (await preview(recovered)).word;
  assert.ok(word.blocks.some(block => block.text === 'First native checkpoint at Bay 61.'));
  assert.ok(!word.blocks.some(block => block.text?.startsWith('Second native checkpoint')));
  writeFileSync(join(output, 'backup-recovered.docx'), first);
}));

test('DOCX-E269 reports readable file and shared attachment source versions', () => withDocument(register, async ({ call, preview, id, path }) => {
  const bytes = readFileSync(path);
  const current = await preview(id, { view:'word-file-versions' });
  assert.deepEqual([current.source.kind, current.source.path, current.source.version], ['file', path, hash(bytes)]);
  assert.equal(current.disk.state, 'available');
  assert.equal(current.disk.file.size, bytes.length);
  assert.equal(current.disk.file.version, hash(bytes));
  assert.ok(Number.isFinite(Date.parse(current.disk.file.modifiedAt)));
  const resource = await call('resource.import', { path });
  const shared = await call('document.open', { resource:resource.id });
  const report = await preview(shared.id, { view:'word-file-versions' });
  assert.deepEqual([report.source.kind, report.source.resourceId, report.source.path, report.loadedVersion],
    ['resource', resource.id, path, hash(bytes)]);
  assert.equal(report.disk.file.version, hash(bytes));
  const external = readFileSync(fixture(diskFile));
  writeFileSync(path, external);
  const unchangedAttachment = await preview(shared.id, { view:'word-file-versions' });
  assert.equal(unchangedAttachment.loadedVersion, hash(bytes));
  assert.equal(unchangedAttachment.disk.file.version, hash(external));
  assert.equal(unchangedAttachment.conflict, false);
}));

test('DOCX-E270 compares unsaved working content and the actual externally replaced file safely', () => withDocument(register, async ({ call, preview, id, path }) => {
  await call('document.mode', { id, edit:true });
  const source = (await preview(id)).word.blocks.find(block => block.text === oldText);
  await call('document.command', { id, command:{ kind:'word.editTextSelection',
    paragraphId:source.id, startOffset:0, endOffset:source.text.length, text:localTitle } });
  const external = readFileSync(fixture(diskFile));
  writeFileSync(path, external);
  await assert.rejects(call('document.save', { id }), { code:'word-save-conflict' });
  const state = await call('document.status', { id });
  const versions = await preview(id, { view:'word-file-versions' });
  assert.equal(versions.conflict, true);
  assert.equal(versions.dirty, true);
  await assert.rejects(call('document.preview', { id, view:'compare-word-file-version', version:'stale' }), /再次变化/u);
  const comparison = await call('document.preview', { id, view:'compare-word-file-version', version:hash(external), granularity:'word' });
  assert.equal(comparison.reference.version, hash(external));
  assert.ok(comparison.content.rows.some(row => row.left?.text === localTitle && row.right?.text === diskTitle));
  assert.ok(comparison.content.changes.some(change => change.before.includes('Editor') && change.after.includes('Disk')));
  const after = await call('document.status', { id });
  assert.equal(after.revision, state.revision);
  assert.equal(after.dirty, true);
  assert.deepEqual(readFileSync(path), external);
  rmSync(path);
  const missing = await preview(id, { view:'word-file-versions' });
  assert.equal(missing.conflict, true);
  assert.notEqual(missing.disk.state, 'available');
  await assert.rejects(call('document.preview', { id, view:'compare-word-file-version' }), /不可读取/u);
}));

test('DOCX-E271 writes a native reviewed copy with unsaved comments and revision markup', () => withDocument(reviewed, async ({ call, preview, copy, id, path, project }) => {
  await call('document.mode', { id, edit:true });
  const originalBytes = readFileSync(path);
  const word = (await preview(id)).word;
  assert.ok(word.revisions.length > 0 && word.comments.length > 0);
  const target = word.blocks.find(block => block.type === 'paragraph' && block.text?.startsWith('Gate Station'));
  await call('document.command', { id, command:{ kind:'word.addComment', startParagraphId:target.id, endParagraphId:target.id,
    startOffset:0, endOffset:4, author:'Review coordinator', text:reviewText } });
  const state = await call('document.status', { id });
  const share = join(project, 'native-reviewed-copy.docx');
  const copied = await copy(id, share, 'word-reviewed');
  const saved = readFileSync(share);
  assert.equal(copied.version, hash(saved));
  assert.deepEqual(readFileSync(path), originalBytes);
  const after = await call('document.status', { id });
  assert.deepEqual([after.path, after.dirty, after.revision], [state.path, true, state.revision]);
  await assert.rejects(copy(id, path, 'word-reviewed'), /EEXIST/u);
  const other = (await call('document.open', { path:share })).id;
  const result = (await preview(other)).word;
  assert.ok(result.comments.some(comment => comment.text === reviewText));
  assert.equal(result.comments.length, word.comments.length + 1);
  assert.deepEqual(result.revisions.map(item => item.id), word.revisions.map(item => item.id));
  const packageParts = unzipSync(saved);
  assert.ok(Object.keys(packageParts).some(name => name.endsWith('/comments.xml')));
  assert.match(Buffer.from(packageParts['word/document.xml']).toString(), /<(?:\w+:)?\w+PrChange\b/u);
  writeFileSync(join(output, 'native-reviewed-copy.docx'), saved);
}));


test('DOCX-V100 failed atomic write leaves the original usable and permits a retry', {
  skip: process.platform === 'win32' || process.getuid?.() === 0,
}, () => withDocument(register, async ({ call, preview, id, path, project }) => {
  const original = readFileSync(path);
  const mode = statSync(project).mode & 0o777;
  const text = 'The dock operator retried a failed write.';
  await call('document.mode', { id, edit:true });
  await call('document.command', { id, command:{ kind:'word.insertParagraph', text } });
  try {
    chmodSync(project, mode & ~0o222);
    await assert.rejects(call('document.save', { id }), { code:'EACCES' });
    assert.deepEqual(readFileSync(path), original);
    assert.ok((await call('document.status', { id })).dirty);
    const version = await preview(id, { view:'word-file-versions' });
    assert.equal(version.backup, undefined);
    assert.equal(version.disk.file.version, hash(original));
  } finally {
    chmodSync(project, mode);
  }
  await call('document.save', { id });
  await call('document.discard', { id });
  const reopened = (await call('document.open', { path })).id;
  assert.ok((await preview(reopened)).word.blocks.some(block => block.text === text));
  writeFileSync(join(output, 'write-retried.docx'), readFileSync(path));
}));

test('DOCX-V101 competing native saves preserve the losing editor and permit more changes', () => withDocument(register,
  async ({ call, preview, id, path, project, scope }) => {
    const session = await call('session.new', { workspace:scope.workspace, name:'Competing Word editor' });
    const other = (await call('document.open', { path, session:session.id, homeWorkspace:undefined })).id;
    const contestants = [
      { options:{ id }, text:'One editor logged the first watch.' },
      { options:{ id:other, session:session.id, homeWorkspace:undefined }, text:'A second editor logged the next watch.' },
    ];
    for (const { options, text } of contestants) {
      await call('document.mode', { ...options, edit:true });
      await call('document.command', { ...options, command:{ kind:'word.insertParagraph', text } });
    }
    const saves = await Promise.allSettled(contestants.map(({ options }) => call('document.save', options)));
    assert.equal(saves.filter(result => result.status === 'fulfilled').length, 1);
    const losing = saves.findIndex(result => result.status === 'rejected');
    assert.equal(saves[losing].reason.code, 'word-save-conflict');
    const { options, text } = contestants[losing];
    const winner = readFileSync(path);
    assert.ok((await call('document.status', options)).dirty);
    const extra = 'Typing continues after the other writer has saved.';
    await call('document.command', { ...options, command:{ kind:'word.insertParagraph', text:extra } });
    const state = await call('document.status', options);
    assert.ok(state.dirty);
    const copy = join(project, 'parallel-word-reviewed.docx');
    await call('document.save', { ...options, path:copy, copy:'word-reviewed', revision:state.revision });
    assert.deepEqual(readFileSync(path), winner);
    const saved = (await call('document.open', { path:copy })).id;
    const blocks = (await preview(saved)).word.blocks;
    assert.ok(blocks.some(block => block.text === text));
    assert.ok(blocks.some(block => block.text === extra));
    writeFileSync(join(output, 'parallel-word-reviewed.docx'), readFileSync(copy));
  }));

test('DOCX-C008–C012 retain the native AST and bind saved bytes to the compiled revision', () => withDocument(register,
  async ({ call, preview, id, path, project, runtime }) => {
    const original = readFileSync(path);
    const compiled = Promise.withResolvers();
    const release = Promise.withResolvers();
    const first = 'The operator confirmed the first native AST revision.';
    const second = 'The next edit arrived during compilation.';
    const insert = text => call('document.command', { id, command: { kind: 'word.insertParagraph', text } });
    const contents = async document => (await preview(document)).word.blocks.map(block => block.text);
    await call('document.mode', { id, edit: true });
    await insert(first);
    const liveDocument = runtime.tree.startById('mokrew.document.docx').get(id);
    const native = liveDocument.native;

    let staleSave;
    try {
      liveDocument.native = {
        ...native,
        async serialize() {
          const bytes = native.serialize();
          compiled.resolve();
          await release.promise;
          return bytes;
        },
      };
      staleSave = call('document.save', { id });
      await Promise.race([
        compiled.promise,
        staleSave.then(() => { throw new Error('Expected the save to wait for the compiled revision'); }),
      ]);
      await insert(second);
      release.resolve();
      await assert.rejects(staleSave, /当前文档已变更，请重新保存/u);

      liveDocument.native = {
        ...native,
        serialize() { throw new Error('Controlled DOCX compilation failure'); },
      };
      await assert.rejects(call('document.save', { id }), /Controlled DOCX compilation failure/u);
      assert.deepEqual(readFileSync(path), original);
      assert.equal((await call('document.status', { id })).dirty, true);
      const blocks = await contents(id);
      assert.ok(blocks.includes(first) && blocks.includes(second));
    } finally {
      release.resolve();
      await staleSave?.catch(() => {});
      liveDocument.native = native;
    }

    const external = readFileSync(fixture(diskFile));
    writeFileSync(path, external);
    await assert.rejects(call('document.save', { id }), { code: 'word-save-conflict' });
    assert.deepEqual(readFileSync(path), external);
    const destination = join(project, 'compiled-revision.docx');
    const latest = await call('document.save', { id, path: destination });
    assert.equal(latest.path, destination);
    assert.equal(latest.dirty, false);
    assert.deepEqual(readFileSync(path), external);
    await call('document.discard', { id });
    const reopened = (await call('document.open', { path: destination })).id;
    const reread = await contents(reopened);
    assert.ok(reread.includes(first) && reread.includes(second));
    writeFileSync(join(output, 'compiled-revision.docx'), readFileSync(destination));
  }));

test('DOCX-K-003 two open copies with identical paragraph and picture IDs keep their own references',()=>
  withDocument('docx-23-valve-marker-pictures.docx',async({call,id,path,project,restart})=>{
    const copy=join(project,'23-second.docx');
    copyFileSync(path,copy);
    const other=(await call('document.open',{path:copy})).id;
    await call('document.mode',{id,edit:true});
    await call('document.mode',{id:other,edit:true});
    const read=async (doc,selector)=>(await call('document.preview',{id:doc,view:'word-agent-ast',selector})).content.word;
    const body=await read(id,{scope:'body',limit:1});
    const para=(await read(id,{scope:'body'})).items.find(p=>p.type==='paragraph'&&p.preview);
    assert.ok(para && body.nextCursor);
    const selector={scope:'paragraph',id:para.id};
    const source=await read(id,selector);
    const ref=source.nodeRef;
    const [pic]=(await read(id,{scope:'resources'})).items;
    assert.equal((await read(id,{...selector,nodeRef:ref})).text,source.text);
    const command={kind:'word.editTextSelection',paragraphId:para.id,startOffset:0,endOffset:0,text:'甲',nodeRef:ref};
    const asset={resource:pic.path,nodeRef:pic.nodeRef};
    const original=await call('document.resource',{id,...asset});
    assert.ok(original.base64.length);
    const denied=async doc=>{
      const before=await call('document.status',{id:doc});
      await assert.rejects(read(doc,{...selector,nodeRef:ref}),/nodeRef/u);
      await assert.rejects(call('document.resource',{id:doc,...asset}),/nodeRef/u);
      await assert.rejects(read(doc,{scope:'body',cursor:body.nextCursor}),/续读/u);
      await assert.rejects(call('document.command',{id:doc,command,revision:before.revision}),/nodeRef/u);
      const after=await call('document.status',{id:doc});
      assert.equal(after.revision,before.revision);
      assert.equal(after.cursor,before.cursor);
    };
    await denied(other);
    await call('document.command',{id,command,revision:(await call('document.status',{id})).revision});
    const updated=await read(id,selector);
    assert.equal(updated.text,'甲'+source.text);
    assert.notEqual(updated.nodeRef,ref);
    await denied(id);
    assert.equal((await read(other,selector)).text,source.text);
    await restart();
    assert.equal((await read(id,selector)).text,updated.text);
    await call('document.discard',{id});
    const reopened=(await call('document.open',{path})).id;
    assert.notEqual(reopened,id);
    await call('document.mode',{id:reopened,edit:true});
    await denied(reopened);
    assert.equal((await read(reopened,selector)).text,source.text);
    assert.deepEqual(readFileSync(copy),readFileSync(path));
  }));
