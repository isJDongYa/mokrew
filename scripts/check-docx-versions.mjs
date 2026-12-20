import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import fs from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import { chmodSync, copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';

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
  const backupView={id:reopened,view:'compare-word-file-version',versionSource:'backup',version:hash(first),revision:versions.revision};
  const backupPreview=await call('document.preview',backupView);
  assert.equal(backupPreview.reference.version,hash(first));
  assert.ok(backupPreview.content.rows.some(row=>row.left?.text?.includes('Second native checkpoint')));
  assert.ok(!backupPreview.content.rows.some(row=>row.right?.text?.includes('Second native checkpoint')));
  assert.ok(backupPreview.content.rows.some(row=>row.right?.text?.includes('First native checkpoint')));
  for(const change of [{version:hash(initial)},{version:undefined},{revision:-1},{versionSource:'other'}]){
    await assert.rejects(call('document.preview',{...backupView,...change}),/备份已变更|编辑器中的版本已变更|未知的本地版本来源/u);
  }
  assert.deepEqual(await preview(reopened,{view:'word-file-versions'}),versions);
  assert.deepEqual(readFileSync(path),second);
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
        async serializeForSave(...args) {
          const bytes = native.serializeForSave(...args);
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
        serializeForSave() { throw new Error('Controlled DOCX compilation failure'); },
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

test('DOCX-K-033/034/035/040/041 shared editor, alternating authors, grouped history and recovery',()=>withDocument(
  'docx-04-multilingual-formatting.docx',async({call,id,path,project,runtime,restart})=>{
    const {createDocxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js')).href);
    const original=readFileSync(path), native=open(path,original);
    const p=native.ast().word.blocks.find(p=>p.text?.startsWith('普通文字'));
    const paragraphId=p.id;
    const editorPath=join(project,'04-editor.docx');
    copyFileSync(path,editorPath);
    const editor=(await call('document.open',{path:editorPath})).id;
    for(const doc of [editor,id])await call('document.mode',{id:doc,edit:true});
    const status=doc=>call('document.status',{id:doc});
    const invoke=async(name,input)=>{
      let reply=await call('tool.invoke',{name,input});
      if(reply.detailResource)reply=JSON.parse(runtime.resources.bytes(reply.detailResource).toString());
      assert.ok(reply.ok,reply.text);
      return JSON.parse(reply.text);
    };
    const read=async doc=>(await call('document.preview',{id:doc,view:'word-agent-ast',
      selector:{scope:'paragraph',id:paragraphId}})).content.word;
    const cmd=(text,offset)=>({kind:'word.editTextSelection',text,paragraphId,startOffset:offset,endOffset:offset});
    const shape=r=>[r.changedParts,r.changedNodeIds,r.structuralChanges,r.positionChanges];
    const base=await status(id), baseEditor=await status(editor);
    const one=cmd('甲',0);
    const a=native.apply(one);
    const human=await call('document.command',{id:editor,revision:baseEditor.revision,command:one});
    const agent=await invoke('document_edit',{id,revision:base.revision,requestId:'one',command:one});
    assert.deepEqual(shape(human.change),shape(agent.change));
    assert.deepEqual(shape(agent.change),JSON.parse(JSON.stringify(shape(a))));
    const grid=async(doc)=>{const {nodeRef,...content}=await read(doc);return content};
    assert.deepEqual(await grid(id),await grid(editor));
    assert.equal(agent.change.origin,'agent');assert.equal(human.change.origin,'editor');
    assert.equal(agent.change.documentId,id);
    const nav=(doc,direction)=>call('document.command',{id:doc,direction});
    await nav(id,'undo');await nav(editor,'undo');native.undo();
    assert.deepEqual(await grid(id),await grid(editor));
    assert.equal((await read(id)).text,p.text);
    await nav(id,'redo');await nav(editor,'redo');native.redo();
    await call('document.save',{id});await call('document.save',{id:editor});
    const expected=native.save();
    for(const file of [path,editorPath])assert.deepEqual(unzipSync(readFileSync(file)),unzipSync(expected));
    const state=await status(editor);
    const fail={...cmd('乙',1),paragraphId:'word:unknown'};
    await assert.rejects(call('document.command',{id:editor,revision:state.revision,command:{
      kind:'document.batch',commands:[cmd('甲',1),fail]}}),error=>{
      assert.equal(error.commandIndex,1);assert.equal(error.target.paragraphId,fail.paragraphId);
      assert.equal(error.revision,undefined);return true;
    });
    assert.equal((await status(editor)).revision,state.revision);
    const action=async (text,at,revision,typingGroup='keyboard')=>{
      const response=await call('document.command',{id:editor,revision,command:cmd(text,at),typingGroup});
      assert.equal(response.change.baseRevision,revision);
      assert.equal(response.change.selection.end.offset,at+text.length);
      return response.change;
    };
    const first=await action('a',1,state.revision);
    const next=await action('b',2,first.revision);
    const last=await action('c',3,next.revision);
    assert.equal(next.historyMerged,true);
    assert.equal(last.historyMerged,true);
    const atABC=await status(editor);
    assert.equal(atABC.cursor,state.cursor+1);
    const external=await invoke('document_edit',{id:editor,revision:last.revision,command:cmd('乙',4)});
    await assert.rejects(action('错',4,last.revision),{code:'docx-revision-conflict',action:'refresh'});
    const d=await action('d',5,external.change.revision);
    const e=await action('e',6,d.revision);
    assert.equal(d.historyMerged,false);assert.equal(e.historyMerged,true);
    assert.equal((await status(editor)).cursor,state.cursor+3);
    const prefix='甲abc乙de';
    assert.equal((await read(editor)).text,prefix+p.text);
    await restart();
    assert.equal((await read(editor)).text,prefix+p.text);
    const log=[];
    for(const [direction,offset] of [['undo',5],['undo',4],['undo',1],['redo',4],['redo',5],['redo',7]]){
      const previous=await status(editor);
      const result=await nav(editor,direction);
      const draft=await read(editor);
      assert.equal(draft.text,prefix.slice(0,offset)+p.text);
      assert.equal(result.change.selection.start.offset,offset);
      assert.equal(result.revision,previous.revision+1);
      assert.equal(result.dirty,offset!==1);
      if(offset===4)await assert.rejects(action('错',4,last.revision),{code:'docx-revision-conflict'});
      log.push([direction,result.revision,result.cursor,offset]);
    }
    await call('document.save',{id:editor});
    const clean=await status(editor);
    const extension=await action('f',7,clean.revision);
    assert.equal(extension.historyMerged,false);
    assert.equal((await nav(editor,'undo')).dirty,false);
    assert.equal(open(editorPath,readFileSync(editorPath)).read({scope:'paragraph',id:paragraphId}).word.text,prefix+p.text);
    writeFileSync(join(output,'04-history-positions.json'),JSON.stringify(log));
    native.close();
  }));

test('DOCX-K-237 staged write, read-back, rename and late conflict fail without moving the saved cursor',()=>
  withDocument(register,async({call,preview,id,path,project,restart})=>{
    const original=readFileSync(path),text='Hold the transfer until the next shift.';
    const report=[];
    await call('document.mode',{id,edit:true});
    await call('document.command',{id,command:{kind:'word.insertParagraph',text}});
    const status=()=>call('document.status',{id});
    const first=await status();
    // Patch only descriptors for our disposable project copy. State storage
    // and backup staging use their actual filesystem implementations.
    const system={openSync:fs.openSync,writeFileSync:fs.writeFileSync,renameSync:fs.renameSync,fsyncSync:fs.fsyncSync};
    for(const mode of ['write','checksum','rename','external','new-file-checksum']) {
      const target=mode==='new-file-checksum'?join(project,'new.docx'):path;
      let temporary,fd,hit=false;
      const inject=()=>{hit=true;throw Object.assign(new Error('test '+mode),{code:'EIO'})};
      try {
        fs.openSync=(name,flags,...rest)=>{
          const handle=system.openSync(name,flags,...rest);
          if(flags==='wx' && typeof name==='string' && name.startsWith(project+'/.') && name.endsWith('.tmp')){
            temporary=name;fd=handle;
          }
          return handle;
        };
        fs.writeFileSync=(file,data,...rest)=>{
          if(fd===file && mode==='write'){
            system.writeFileSync(file,data.subarray(0,100),...rest);
            hit=true;throw Object.assign(new Error('out of space'),{code:'ENOSPC'});
          }
          return system.writeFileSync(file,data,...rest);
        };
        fs.fsyncSync=file=>{
          system.fsyncSync(file);
          if(file!==fd)return;
          if(mode.endsWith('checksum')){hit=true;system.writeFileSync(temporary,Buffer.from('truncated'))}
          if(mode==='external'){hit=true;system.writeFileSync(path,readFileSync(fixture(diskFile)))}
        };
        fs.renameSync=(from,to)=>{
          if(mode==='rename' && from===temporary && to===path)inject();
          return system.renameSync(from,to);
        };
        syncBuiltinESMExports();
        await assert.rejects(call('document.save',{id,...(target===path?{}:{path:target})}),error=>{
          if(mode==='external')assert.match(error.message,/外部修改/u);
          else assert.equal(error.code,mode.endsWith('checksum')?'docx-save-verification':mode==='write'?'ENOSPC':'EIO',error.message);
          return true;
        });
      } finally {
        Object.assign(fs,system);syncBuiltinESMExports();
      }
      assert.ok(hit,mode+' failed to exercise the staging fault');
      assert.equal(fs.existsSync(temporary),false);
      if(target!==path)assert.equal(fs.existsSync(target),false);
      const disk=readFileSync(path);
      assert.deepEqual(disk,mode==='external'?readFileSync(fixture(diskFile)):original);
      if(mode==='external')writeFileSync(path,original);
      const state=await status();
      assert.ok(state.dirty);
      assert.equal(state.cursor,first.cursor);assert.equal(state.cleanCursor,first.cleanCursor);
      assert.equal(state.version,first.version);
      assert.ok((await preview(id)).word.blocks.some(b=>b.text===text));
      assert.equal((await preview(id,{view:'word-file-versions'})).backup,undefined);
      report.push({mode,cursor:state.cursor,clean:state.cleanCursor,disk:hash(disk),dirty:state.dirty});
    }
    await restart();
    assert.ok((await preview(id)).word.blocks.some(b=>b.text===text));
    await call('document.save',{id});
    assert.equal((await status()).dirty,false);
    await call('document.discard',{id});
    const fresh=await call('document.open',{path});
    assert.ok((await preview(fresh.id)).word.blocks.some(b=>b.text===text));
    writeFileSync(join(output,'staging-retry.docx'),readFileSync(path));
    writeFileSync(join(output,'staging-failures.json'),JSON.stringify(report,null,2));
  }));

for(const name of ['docx-04-multilingual-formatting.docx','docx-16-character-formatting.docx',
  'docx-43-east-canal-shift-register.docx','docx-54-editable-ranges.docx','docx-76-protected-inspection-form.docx',
  'docx-06-content-controls.docx']){
  test('DOCX-K-043/212/258 matching allowed and rejected requests through editor, tool, native and derived edits '+name,
    ()=>withDocument(name,async({call,runtime,id,path,project})=>{
      const {createDocxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js')).href);
      const code=name.slice(5,7), source=readFileSync(path), native=open(name,source);
      const peerPath=join(project,code+'-editor.docx');copyFileSync(path,peerPath);
      const editor=(await call('document.open',{path:peerPath})).id;
      const status=id=>call('document.status',{id});
      for(const doc of [id,editor])await call('document.mode',{id:doc,edit:true});
      const invoke=async command=>{
        const input={id,command,revision:(await status(id)).revision};
        let reply=await call('tool.invoke',{name:'document_edit',input});
        if(reply.detailResource)reply=JSON.parse(runtime.resources.bytes(reply.detailResource).toString());
        if(!reply.ok)throw Error(reply.text);
        return JSON.parse(reply.text);
      };
      const ui=async command=>call('document.command',{id:editor,revision:(await status(editor)).revision,command});
      const report={name,source:hash(source),requests:[]};
      const same=async command=>{
        const script=native.apply(command), desktop=await ui(command), agent=await invoke(command);
        const canonical=r=>JSON.parse(JSON.stringify([r.changedParts,r.changedNodeIds,r.structuralChanges,r.positionChanges]));
        assert.deepEqual(canonical(script),canonical(desktop.change));
        assert.deepEqual(canonical(script),canonical(agent.change));
        assert.equal(desktop.change.origin,'editor');assert.equal(agent.change.origin,'agent');
        report.requests.push({command,ok:true,change:canonical(script),revision:agent.revision});
      };
      const w=native.ast().word;
      const paragraph=w.blocks.find(p=>code==='54'?p.text?.startsWith('Protected text.'):code==='16'?p.text?.startsWith('START'):
        code==='04'?p.text?.startsWith('普通文字'):p.type==='paragraph' && p.text?.length>5);
      const paragraphId=paragraph.id;
      const edit=(startOffset,endOffset,text)=>({kind:'word.editTextSelection',paragraphId,startOffset,endOffset,text});
      let valid=edit(2,3,'验'),bad=[{...edit(2,3,'错'),expectedText:'outdated'}];
      if(code==='16')valid=edit(13,14,'测');
      if(code==='54'){
        const start=paragraph.text.indexOf('Flow'),end=paragraph.text.indexOf('. Locked tail.');
        const range={start:{paragraphId,offset:start},end:{paragraphId,offset:end}};
        await same({kind:'word.setEditableRange',range});
        await same({kind:'word.setDocumentProtection',protection:{edit:'readOnly',enforcement:true,formatting:false}});
        valid=edit(start,end,'Dwell time verified');
        bad=[edit(0,9,'错'),edit(start,end+2,'跨界'),{kind:'word.setRunFormat',paragraphId,startOffset:0,endOffset:5,format:{bold:true}}];
      }else if(code==='06'){
        const [site,date,list]=w.contentControls;
        const fill=(c,value)=>({kind:'word.updateContentControl',contentControlId:c.contentControlId,value});
        valid=fill(site,'站点 A06');
        bad=[fill(date,'2026-02-31'),fill(date,'2025-02-29'),fill(date,'2026-08-04T24:61:30Z'),fill(list,'不允许的值')];
      }else if(code==='76'){
        const [field,,locked]=w.contentControls;
        const host=w.blocks.find(p=>p.text?.includes(field.text));
        const edge=host.text.indexOf(field.text);
        assert.ok(edge>0);
        valid={kind:'word.updateContentControl',contentControlId:field.contentControlId,value:'韩力'};
        bad=[{...valid,contentControlId:locked.contentControlId},{kind:'word.setParagraph',paragraphId,runs:[{text:'错'}]},
          edit(0,4,'改'),{kind:'word.updateContentControlOptions',contentControlId:field.contentControlId,options:[]},
          {kind:'word.deleteParagraph',paragraphId:host.id},
          {...edit(edge-1,edge+2,'跨控件'),paragraphId:host.id,expectedLength:host.text.length},
          {kind:'word.pasteParagraphs',paragraphId:host.id,startOffset:0,endOffset:host.text.length,
            paragraphs:[{runs:[{text:'整段粘贴'}]},{runs:[{text:'第二段'}]}]}];
      }
      for(const command of bad) {
        const original=native.ast(),prior=native.state(),left=await status(editor),right=await status(id);
        let message;
        assert.throws(()=>native.apply(command),e=>{message=e.message;return true});
        assert.throws(()=>native.applyDerived(command),e=>e.message===message);
        assert.throws(()=>native.plan(command),e=>e.message===message);
        await assert.rejects(ui(command),e=>e.message.includes(message));
        await assert.rejects(invoke(command),e=>e.message.includes(message));
        assert.strictEqual(native.ast(),original);assert.deepEqual(native.state(),prior);
        for(const before of [left,right]){
          const after=await status(before.id);
          for(const key of ['cursor','revision','dirty','version'])assert.equal(after[key],before[key]);
        }
        report.requests.push({command,ok:false,message});
      }
      const before=native.ast();
      const derived=native.applyDerived(valid);
      assert.ok(derived.changed);derived.rollback();assert.strictEqual(native.ast(),before);
      await same(valid);
      const changed=native.ast();assert.notStrictEqual(changed,before);
      const compare=async ast=>{
        for(const doc of [editor,id]){
          const result=await call('document.preview',{id:doc,view:'word-agent-ast',selector:{scope:'paragraph',id:paragraphId}});
          const target=ast.word.blocks.find(b=>b.id===paragraphId);
          assert.equal(result.content.word.text,target.text);
          if(code==='76'||code==='06'){
            const response=await call('document.preview',{id:doc,view:'word-agent-ast',selector:{scope:'controls'}});
            assert.equal(response.content.word.items[0].text,ast.word.contentControls[0].text);
          }
        }
      };
      await compare(changed);
      assert.ok(native.undo());
      for(const doc of [editor,id])await call('document.command',{id:doc,direction:'undo'});
      await compare(before);
      assert.ok(native.redo());
      for(const doc of [editor,id])await call('document.command',{id:doc,direction:'redo'});
      await compare(changed);
      const bytes=native.save();
      for(const [doc,file] of [[editor,peerPath],[id,path]]){
        await call('document.save',{id:doc});
        const saved=readFileSync(file);
        assert.deepEqual(unzipSync(saved),unzipSync(bytes));
        const cold=open(name,saved);
        assert.equal(cold.read({scope:'paragraph',id:paragraphId}).word.text,native.read({scope:'paragraph',id:paragraphId}).word.text);
        if(code==='76')assert.equal(cold.ast().word.contentControls[0].text,'韩力');
        if(code==='06')assert.equal(cold.ast().word.contentControls[0].text,'站点 A06');
        cold.close();
      }
      report.saved=hash(bytes);
      writeFileSync(join(output,code+'-routes.json'),JSON.stringify(report,null,2));
      writeFileSync(join(output,code+'-routes.docx'),bytes);
      native.close();
    }));
}

test('DOCX-K-032/056 committed draft visibility, version compare, recovery and clean save count actual compiler calls',async()=>{
  const events=channel('mokrew.docx.engine');
  const steps=[];
  let step='open';
  const capture=({stage})=>steps.push({step,stage});
  const compilations=()=>steps.filter(e=>e.stage==='compile-archive'||e.stage==='compile-parts');
  events.subscribe(capture);
  try{
    await withDocument('docx-04-multilingual-formatting.docx',async({call,id,path,restart,preview})=>{
      const bytes=readFileSync(path);
      await call('document.mode',{id,edit:true});
      const status=()=>call('document.status',{id});
      const read=selector=>preview(id,{view:'word-agent-ast',selector}).then(result=>result.word);
      const p=(await preview(id)).word.blocks.find(p=>p.text?.startsWith('对照混排'));
      const paragraphId=p.id,term=p.text.slice(0,4);
      const search=()=>read({scope:'search',query:term});
      const current=()=>read({scope:'paragraph',id:paragraphId});
      const replace=(startOffset,endOffset,text)=>({kind:'word.editTextSelection',paragraphId,startOffset,endOffset,text});
      const check=async()=>{
        assert.equal((await current()).text,'已修订'+p.text.slice(4));
        assert.ok(!(await search()).items.some(b=>b.paragraphId===paragraphId));
        const anchor={format:'docx',start:{paragraphId,offset:0},end:{paragraphId,offset:3}};
        assert.equal((await preview(id,{view:'word-reference-selection',materialize:true,anchor})).text,'已修订');
        for(const selector of [{scope:'overview'},{scope:'body'},{scope:'digest'}])
          assert.ok(!JSON.stringify(await read(selector)).includes(term));
      };
      step='search';
      assert.ok((await search()).items.some(b=>b.paragraphId===paragraphId));
      step='edit';
      await call('document.command',{id,revision:(await status()).revision,command:replace(0,4,'已修订')});
      await check();
      step='compare';
      const diff=await call('document.preview',{id,view:'compare-word-file-version',version:hash(bytes),granularity:'word'});
      assert.ok(diff.content.changes.length>0);
      step='history';
      await call('document.command',{id,direction:'undo'});
      assert.equal((await current()).text,p.text);
      await call('document.command',{id,direction:'redo'});
      await check();
      step='restart';
      await restart();await check();
      const version=(await status()).revision;
      step='race';
      const results=await Promise.allSettled(['甲','乙'].map(text=>call('document.command',{id,revision:version,command:replace(0,0,text)})));
      assert.equal(results.filter(r=>r.status==='fulfilled').length,1);
      const failed=results.find(r=>r.status==='rejected').reason;
      assert.equal(failed.code,'docx-revision-conflict');assert.equal(failed.action,'refresh');
      const last=await current();
      assert.match(last.text,/^[甲乙]已修订/u);
      assert.equal((await status()).revision,version+1);
      assert.deepEqual(bytes,readFileSync(path));
      assert.ok(steps.some(e=>e.stage==='publish'));
      assert.deepEqual(compilations(),[]);
      step='save';
      await call('document.save',{id});
      assert.equal(compilations().filter(e=>e.stage==='compile-archive').length,1);
      const count=compilations().length;
      step='clean';
      await call('document.save',{id});
      assert.equal(compilations().length,count);
      await call('document.discard',{id});
      const cold=await call('document.open',{path});
      const value=await preview(cold.id,{view:'word-agent-ast',selector:{scope:'paragraph',id:paragraphId}});
      assert.equal(value.word.text,last.text);
    });
  }finally{
    events.unsubscribe(capture);
    writeFileSync(join(output,'draft-compiler-calls.json'),JSON.stringify(steps,null,2));
  }
});

test('DOCX-K-017 default, scoped and reference reads propagate AST failures without another source',()=>
  withDocument('docx-22-relay-cabinet-stories.docx',async({call,id,path,runtime})=>{
    const {docxReadScopes}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/contracts/dist/docx-read.js')).href);
    const entry=runtime.tree.startById('mokrew.document.docx').get(id);
    const native=entry.native;
    const {word}=native.ast(),p=word.blocks.find(b=>b.text?.length>3),table=word.blocks.find(b=>b.rows);
    const ids={paragraph:p.id,section:word.sections[0].id,table:table.id,cell:table.rows[0].cells[0].id};
    const counters={query:0,preview:0,entries:0,serialize:0,source:0,engine:[]};
    const responses=[];
    const events=channel('mokrew.docx.engine'), observe=({stage})=>counters.engine.push(stage);
    const fail=key=>()=>{counters[key]++;throw Error('Injected DOCX '+key+' failure')};
    const read=word=>call('tool.invoke',{name:'document_read',input:{id,word}});
    const initial=await read({scope:'search',query:'zero-match-control-142299'});
    assert.ok(initial.ok);
    assert.deepEqual(JSON.parse(initial.text).content.word.items,[]);
    const original=readFileSync(path);
    rmSync(path);
    events.subscribe(observe);
    try{
      entry.native={...native,ast:fail('query'),reviewAst:fail('query'),preview:fail('preview'),
        serialize:fail('serialize'),entries:fail('entries'),readPart:fail('source')};
      const check=async(label,action)=>{
        const count=counters.query;
        await assert.rejects(action(),/Injected DOCX query failure/u);
        assert.equal(counters.query,count+1,label);
        responses.push(label);
      };
      await check('document_read',()=>read(undefined));
      for(const scope of docxReadScopes) {
        const request={scope,...(ids[scope]?{id:ids[scope]}:scope==='search'?{query:'zero-match-control-142299'}:{})};
        await check('document_read.'+scope,()=>read(request));
        await check('document.preview.'+scope,()=>call('document.preview',{id,view:'word-agent-ast',selector:request}));
      }
      await check('reference',()=>call('document.preview',{id,view:'word-reference-selection',materialize:true,
        anchor:{format:'docx',start:{paragraphId:p.id,offset:0},end:{paragraphId:p.id,offset:1}}}));
      for(const key of ['source','preview','serialize','entries'])assert.equal(counters[key],0);
      assert.deepEqual(counters.engine.filter(e=>['parse-input','compile-archive','compile-parts','read-xml','encode-xml'].includes(e)),[]);
    }finally{
      entry.native=native;events.unsubscribe(observe);writeFileSync(path,original);
      writeFileSync(join(output,'read-faults.json'),JSON.stringify({responses,counters},null,2));
    }
    const recovered=await read({scope:'paragraph',id:p.id});
    assert.equal(JSON.parse(recovered.text).content.word.text,p.text);
  }));

test('DOCX-K-240 relative links retain their authored target and only Save As switches the active path',()=>
  withDocument('docx-37-canal-service-notice-strict.docx',async({call,id,path,project,preview})=>{
    await call('document.discard',{id});
    const entries=unzipSync(readFileSync(path)),rel='_rels/brief.xml.rels';
    const link='./guides/canal.docx#service';
    entries[rel]=Buffer.from(Buffer.from(entries[rel]).toString().replace('https://example.org/canal#service',link));
    const seed=Buffer.from(zipSync(entries));
    writeFileSync(path,seed);
    const owner=await call('document.open',{path});
    await call('document.mode',{id:owner.id,edit:true});
    const paragraphId='word:para:E0000003';
    const read=async id=>(await preview(id,{view:'word-agent-ast',selector:{scope:'paragraph',id:paragraphId}})).word;
    const original=await read(owner.id);
    assert.equal(original.runs.at(-1).href,link);
    const edit=text=>call('document.command',{id:owner.id,command:{kind:'word.editTextSelection',paragraphId,startOffset:0,endOffset:0,text}});
    const folder=join(project,'move');mkdirSync(folder);
    const dest=join(folder,'moved.docx');
    await edit('甲');
    const as=await call('document.save',{id:owner.id,path:dest});
    assert.equal(as.id,owner.id);assert.equal(as.path,dest);assert.equal(as.dirty,false);
    assert.deepEqual(readFileSync(path),seed);
    const saved=readFileSync(dest);
    assert.deepEqual(Buffer.from(unzipSync(saved)[rel]),entries[rel]);
    await edit('乙');
    await call('document.command',{id:owner.id,direction:'undo'});
    assert.equal((await read(owner.id)).text,'甲'+original.text);
    await call('document.command',{id:owner.id,direction:'redo'});
    const after=await call('document.save',{id:owner.id});
    assert.equal(after.path,dest);
    assert.deepEqual(readFileSync(path),seed);
    const again=readFileSync(dest);
    assert.notDeepEqual(again,saved);
    assert.deepEqual(Buffer.from(unzipSync(again)[rel]),entries[rel]);
    await call('document.discard',{id:owner.id});
    const reopened=await call('document.open',{path:dest});
    const latest=await read(reopened.id);
    assert.equal(latest.text,'乙甲'+original.text);
    assert.equal(latest.runs.at(-1).href,link);
    writeFileSync(join(output,'37-relative-link.docx'),again);
  }));

test('DOCX-K-077 composing two inserts and a split matches one transaction and restores the exact caret',()=>withDocument(
  'docx-08-long-document-breaks.docx', async({call,id,path,project})=>{
    const {mapWordPoint} = await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/docx/positions.js')).href);
    const otherPath=join(project,'batch.docx');
    copyFileSync(path,otherPath);
    const other=(await call('document.open',{path:otherPath})).id;
    for(const doc of [id,other])await call('document.mode',{id:doc,edit:true});
    const paragraphId='word:para:E0000003', newParagraphId='word:para:050000CC';
    const commands=['甲','乙'].map((text,i)=>({kind:'word.editTextSelection',paragraphId,startOffset:6+i,endOffset:6+i,text}));
    commands.push({kind:'word.splitAtSelection',paragraphId,startOffset:8,endOffset:8,newParagraphId});
    const positions=[6,7,8,0].map((offset,i)=>({paragraphId:i===3?newParagraphId:paragraphId,offset}));
    const collapsed=p=>({start:p,end:p});
    const status=doc=>call('document.status',{id:doc});
    const submit=async (doc,command)=>(await call('document.command',{id:doc,command,revision:(await status(doc)).revision})).change;
    const move=async (doc,direction)=>(await call('document.command',{id:doc,direction})).change;
    const updates=[];
    let current=positions[0];
    for (const [i,command] of commands.entries()){
      const result=await submit(id,command);
      updates.push(...result.positionChanges);
      current=mapWordPoint(current,result.positionChanges);
      assert.deepEqual(current,positions[i+1]);
      assert.deepEqual(result.selection,collapsed(current));
    }
    const together=await submit(other,{kind:'document.batch',commands});
    assert.deepEqual(together.positionChanges,updates);
    assert.deepEqual(mapWordPoint(positions[0],updates),current);
    assert.deepEqual(together.selection,collapsed(current));
    for(const i of [2,1,0]) assert.deepEqual((await move(id,'undo')).selection,collapsed(positions[i]));
    assert.deepEqual((await move(other,'undo')).selection,collapsed(positions[0]));
    for(const i of [1,2,3])assert.deepEqual((await move(id,'redo')).selection,collapsed(positions[i]));
    assert.deepEqual((await move(other,'redo')).selection,collapsed(current));
    for(const doc of [id,other])await call('document.save',{id:doc});
    assert.deepEqual(unzipSync(readFileSync(path)),unzipSync(readFileSync(otherPath)));
    const {createDocxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js')).href);
    for(const file of [path,otherPath]){
      const cold=open(file,readFileSync(file));
      const blocks=cold.ast().word.blocks, i=blocks.findIndex(b=>b.id===paragraphId);
      assert.equal(blocks[i].text.slice(6),'甲乙');
      assert.equal(blocks[i+1].id,newParagraphId);
      cold.close();
    }
    writeFileSync(join(output,'08-mapped-selection.json'),JSON.stringify({positions,updates,together},null,2));
  }));


test('DOCX-K-201 typed and Agent insertions in the same tracked paragraph stay independently attributable',()=>
  withDocument('docx-04-multilingual-formatting.docx',async({id,call,preview,runtime,path})=>{
    await call('document.mode',{id,edit:true});
    const status=()=>call('document.status',{id});
    const apply=async command=>call('document.command',{id,revision:(await status()).revision,command});
    const invoke=async command=>{
      let reply=await call('tool.invoke',{name:'document_edit',input:{id,revision:(await status()).revision,command}});
      if(reply.detailResource)reply=JSON.parse(runtime.resources.bytes(reply.detailResource).toString());
      assert.ok(reply.ok,reply.text);
      return JSON.parse(reply.text);
    };
    const word=async target=>(await preview(target??id)).word;
    const first=(await word()).blocks[0];
    const write=text=>({kind:'word.setParagraph',paragraphId:first.id,runs:[{text}]});
    await apply({kind:'word.setTrackChanges',enabled:true});
    const human=await apply(write('甲'+first.text));
    const agent=await invoke(write('甲'+first.text+'乙'));
    assert.equal(human.change.origin,'editor');
    assert.equal(agent.change.origin,'agent');
    const after=await word();
    const [a,b]=after.revisions;
    assert.equal(after.revisions.length,2);
    assert.equal(a.text,'甲');
    assert.equal(b.text,'乙');
    assert.equal(b.author,'Mokrew Agent');
    assert.notEqual(a.author,b.author);
    const previous=await status();
    for (const commands of [
      [{...write('绕过'),materializeDirect:true}],
      [{kind:'word.setTrackChanges',enabled:false},write('不留记录')],
      [write('替换原修订'+first.text+'乙')],
    ]){
      await assert.rejects(apply({kind:'document.batch',commands}),/tracking|unresolved revisions/u);
      assert.equal((await status()).revision,previous.revision);
      assert.deepEqual((await word()).revisions,after.revisions);
    }
    await apply({kind:'word.resolveRevision',resolution:'reject',revisionId:a.id});
    await call('document.command',{id,direction:'undo'});
    assert.deepEqual((await word()).revisions,after.revisions);
    await call('document.command',{id,direction:'redo'});
    const check=w=>{
      assert.equal(w.blocks[0].text,first.text+'乙');
      assert.deepEqual(w.revisions.map(r=>[r.author,r.id,r.text]),[[b.author,b.id,'乙']]);
    };
    check(await word());
    await call('document.save',{id});
    await call('document.discard',{id});
    check(await word((await call('document.open',{path})).id));
    writeFileSync(join(output,'k201-authors.json'),JSON.stringify(after.revisions));
  }));


test('DOCX-K-013/032 live reads, indirect context, resources and explicit snapshots agree on their source',()=>
  withDocument('docx-04-multilingual-formatting.docx',async({call,id,path,runtime,project})=>{
    const reads=[],sources=channel('mokrew.docx.source');
    const capture=event=>reads.push(event);
    const invoke=async(name,input)=>{
      let reply=await call('tool.invoke',{name,input});
      if(reply.detailResource)reply=JSON.parse(runtime.resources.bytes(reply.detailResource).toString());
      if(!reply.ok)throw Error(reply.text);
      return reply;
    };
    const read=async(target,word)=>JSON.parse((await invoke('document_read',{...target,word})).text);
    const resource=await call('resource.import',{path});
    const attachment=await call('document.open',{resource:resource.id});
    const term='对照混排文字';
    const search={scope:'search',query:term};
    await call('document.mode',{id,edit:true});
    sources.subscribe(capture);
    try {
      const seeded=await read({id},search);
      assert.equal(seeded.content.word.items.length,1);
      const {paragraphId,startOffset,endOffset}=seeded.content.word.items[0];
      const selector={scope:'paragraph',id:paragraphId};
      const original=await read({id},selector);
      const cached=await read({id});
      await call('document.command',{id,revision:original.document.revision,
        command:{kind:'word.editTextSelection',paragraphId,startOffset,endOffset,text:'本次校验'}});
      const revision=(await call('document.status',{id})).revision;
      const visible={kind:'session',id,revision};
      for(const sel of [undefined,{scope:'body'},{scope:'readingOrder'},selector,search,{scope:'search',query:term,storyId:'*'}]) {
        const reply=await read({id},sel);
        assert.deepEqual(reply.source,visible);
        assert.ok(!JSON.stringify(reply.content).includes(term));
        if(sel?.scope==='search')assert.equal(reply.content.word.items.length,0);
      }
      assert.notEqual(cached.source.revision,revision);
      const anchor={format:'docx',start:{paragraphId,offset:startOffset},end:{paragraphId,offset:startOffset+4}};
      for(const params of [{},{view:'word-agent-ast',selector},{view:'word-reference-selection',anchor,materialize:true}]) {
        const reply=await call('document.preview',{id,...params});
        assert.deepEqual(reply.source,visible);
        assert.ok(JSON.stringify(reply.content).includes('本次校验'));
        assert.ok(!JSON.stringify(reply.content).includes(term));
      }
      const disk=await read({path},search);
      assert.deepEqual(disk.source,{kind:'saved',path,version:hash(readFileSync(path))});
      assert.ok(disk.content.word.items.some(i=>i.paragraphId===paragraphId));
      assert.equal((await read({id:attachment.id},search)).content.word.items[0].paragraphId,paragraphId);
      await assert.rejects(invoke('file_read',{path}),/document_read/u);
      await assert.rejects(invoke('file_read',{resource:resource.id}),/document_read/u);
      for (const [name,input] of [['file_inspect',{path,preview:true}],['file_search',{path:project,kind:'content',query:term}]]) {
        const data=await invoke(name,input);
        assert.ok(!data.text.includes(term) && !data.value?.base64);
      }
      for(const alias of ['docx_read','word_read','read_document'])
        await assert.rejects(invoke(alias,{id}));
      const imagePath=join(project,'pictures.docx');
      copyFileSync(join(fixtures,'docx-23-valve-marker-pictures.docx'),imagePath);
      const {id:doc}=await call('document.open',{path:imagePath});
      const first=(await read({id:doc},{scope:'resources'})).content.word.items.find(item=>item.path.endsWith('.png'));
      assert.ok(first);
      const asset=await call('document.resource',{id:doc,resource:first.path,nodeRef:first.nodeRef});
      assert.ok(asset.base64);
      for(const target of [{id:doc},{path:imagePath}])await invoke('document_render',{...target,resource:first.path});
      assert.ok(reads.some(e=>e.route==='resource'));
      assert.ok(reads.some(e=>e.scope==='word-reference-selection'));
      for (const route of ['document_read','document_render'])for(const source of ['session','saved'])
        assert.ok(reads.some(e=>e.route===route && e.source===source),route+' '+source);
      for(const event of reads)assert.match(event.snapshot,/^[a-f0-9]{64}$/u);
      assert.ok(!JSON.stringify(reads).includes(term) && !JSON.stringify(reads).includes(path));
      writeFileSync(join(output,'k013-source-trace.json'),JSON.stringify(reads,null,2));
    } finally {sources.unsubscribe(capture)}
  }));
