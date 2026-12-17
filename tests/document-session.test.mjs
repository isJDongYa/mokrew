import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtempSync, mkdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { DocumentSessions, astRequest } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/document-session.js';
import { NativeFormat } from '../dist/tree/node_modules/@mokrew/document/dist/native.js';

test('small Agent catalogues keep all document AST selectors and edit constraints', async t => {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-document-catalogue-')));
  const app = new RunningTree(join(root, 'state'));
  t.after(async () => {
    await app.close();
    rmSync(root, { recursive: true, force: true });
  });
  const catalogue = async inputBudget => {
    const { tools } = await app.tools.requestCatalogue({ mode: 'full', inputBudget }, new AbortController().signal);
    return Object.fromEntries(tools.map(({ name, parameters }) => [name, parameters]));
  };
  const small = await catalogue(23_592);
  const full = await catalogue(128_000);
  for (const name of ['document_read', 'document_edit', 'document_render']) {
    const withoutHelp = JSON.stringify(full[name], (key, value) =>
      key === 'description' && typeof value === 'string' ? undefined : value);
    assert.deepEqual(small[name], JSON.parse(withoutHelp));
    assert.ok(Buffer.byteLength(withoutHelp) < Buffer.byteLength(JSON.stringify(full[name])));
  }
  for (const key of ['word', 'xlsx', 'pptx', 'pdf']) {
    assert.ok(small.document_read.properties[key].properties.scope);
  }
  assert.deepEqual(small.document_edit.required, ['id', 'revision']);
});

test('an expired callback cannot cross a rebind or a revision, closing drains writes per session', async () => {
  const engine = {};
  const sessions = new DocumentSessions(() => engine);
  const entry = {id:'A',format:'docx',revision:10,version:'v1'};
  const binding = {format:entry.format,provider:engine,ready:Promise.resolve()};
  sessions.bindings.set('A',binding);
  const verify = sessions.guard(entry, engine);
  const generation = sessions.generation('A');
  assert.throws(() => verify({...entry,revision:11}), {code:'DOCUMENT_STALE_RESULT'});
  sessions.bindings.set('A',{...binding});
  assert.notEqual(sessions.generation('A'),generation);
  assert.throws(() => verify(entry), {code:'DOCUMENT_STALE_RESULT'});
  const gate = Promise.withResolvers();
  const order = [];
  const save = sessions.run('A',async () => { await gate.promise; order.push('save') });
  const edit = sessions.run('A',async () => order.push('edit'));
  await sessions.run('B',async () => order.push('independent'));
  assert.deepEqual(order,['independent']);
  const close = sessions.drain();
  gate.resolve();
  await Promise.all([save,edit,close]);
  assert.deepEqual(order,['independent','save','edit']);
  await assert.rejects(sessions.run('A',async () => 1), /关闭/u);
});

test('a save acknowledgement belongs to a live document and survives a copied output buffer', async () => {
  const accepted = [];
  const engine = new NativeFormat('docx',{open:async ({id}) => ({
    serialize:() => new Uint8Array([1,2]), acceptSaved:() => accepted.push(id), close:() => {},
  })});
  const open = id => engine.open({ id, name:id+'.docx', bytes:new Uint8Array(), history:[],cursor:0,cleanCursor:-1 });
  await open('a');
  await open('b');
  const bytes = await engine.serialize('a',false,{saveId:'one'});
  const copy = await engine.serialize('a',false);
  assert.deepEqual(bytes,copy);
  assert.throws(() => engine.saved('b',bytes,'one'), {code:'DOCUMENT_STALE_SAVE'});
  assert.throws(() => engine.saved('a',bytes.slice()), {code:'DOCUMENT_STALE_SAVE'});
  const wrong = bytes.slice();
  wrong[0] += 1;
  assert.throws(() => engine.saved('a',wrong,'one'), {code:'DOCUMENT_STALE_SAVE'});
  assert.deepEqual(accepted,[]);
  engine.saved('a',bytes.slice(),'one');
  assert.throws(() => engine.saved('a',bytes,'one'), {code:'DOCUMENT_STALE_SAVE'});
  await engine.serialize('a',false,{saveId:'two'});
  engine.close('a');
  await open('a');
  assert.throws(() => engine.saved('a',bytes,'two'), {code:'DOCUMENT_STALE_SAVE'});
  assert.deepEqual(accepted,['a']);
  await engine.release();
});

for (const format of ['docx','xlsx','pptx','pdf']) test(format+' isolated engine, actual session history, save, fork and cold read', async t => {
  const root = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-session-')));
  const project = join(root,'workspace');
  mkdirSync(project);
  const path = join(project,'history.'+format);
  const originalWorkspace = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = project;
  let app;
  t.after(async () => {
    await app?.close();
    if (originalWorkspace === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = originalWorkspace;
    rmSync(root,{recursive:true,force:true});
  });
  app = new RunningTree(join(root,'state'));
  const workspace = (await app.dispatch('workspace.add',{path:project})).id;
  const invoke = async (name,input) => {
    let result = await app.dispatch('tool.invoke',{name,input,workspace});
    if (result.detailResource) result = JSON.parse(app.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok,true,result.text);
    return result.value;
  };
  const digest = () => createHash('sha256').update(readFileSync(path)).digest('hex');
  await invoke('document_create',{path});
  const {id} = await invoke('document_open',{path});
  const call = (op, input={}) => app.dispatch('document.'+op,{workspace,id,...input});
  const before = await invoke('document_read',{id});
  const sheet = before.content.xlsx?.items[0]?.id;
  assert.ok(astRequest(format,{}).view.endsWith('-agent-ast'));
  const command = value => ({
    docx:{kind:'word.insertParagraph',text:"arch07-"+value+"-q91"},
    xlsx:{kind:'sheet.setCell',sheet,cell:'A1',value:'arch07-'+value+'-q91'},
    pptx:{kind:'presentation.addSlide',name:"arch07-"+value+"-q91"},
    pdf:{kind:'pdf.duplicatePage',pageNumber:1,position:value==='first'?2:1},
  })[format];
  const original = digest();
  const beforeEdit = await call('mode',{edit:true});
  const input = {revision:beforeEdit.revision,requestId:'retry-one',command:command('first')};
  await call('command', input);
  const first = await call('status');
  await call('command',input);
  assert.equal((await call('status')).revision,first.revision);
  await assert.rejects(call('command',{...input,command:command('second')}));
  const selector = format==='xlsx' ? {xlsx:{scope:'cell',sheetId:sheet,cell:'A1'}} : {};
  const live = await invoke('document_read',{id,...selector});
  const disk = await invoke('document_read',{path,...selector});
  assert.equal(live.document.revision,first.revision);
  assert.equal(digest(),original);
  if (format!=='pdf') {
    assert.match(JSON.stringify(live.content),/arch07-first-q91/);
    assert.doesNotMatch(JSON.stringify(disk.content),/arch07-first-q91/);
  }
  assert.deepEqual(app.tree.instances().filter(i=>i.id.startsWith('mokrew.document.')).map(i=>i.id),['mokrew.document.'+format]);
  const saved = await call('save',{revision:first.revision});
  assert.equal(saved.dirty,false);
  assert.ok(saved.historyNode && saved.historyNode === first.historyNode);
  const bytes = readFileSync(path);
  const move = async direction => {
    await call('command',{revision:(await call('status')).revision,direction});
    return call('status');
  };
  assert.equal((await move('undo')).dirty,true);
  assert.equal((await move('redo')).historyNode,saved.historyNode);
  const undo = await move('undo');
  await call('command',{revision:undo.revision,command:command('second')});
  const fork = await call('status');
  assert.equal(fork.cursor,saved.cursor);
  assert.notEqual(fork.historyNode,saved.historyNode);
  assert.equal(fork.dirty,true);
  assert.equal(fork.canRedo,false);
  assert.equal(fork.savedNode,undefined);
  await assert.rejects(call('command',{revision:first.revision,command:command('stale')}));
  writeFileSync(path,Buffer.concat([bytes,Buffer.from('external')]));
  const external = digest();
  await assert.rejects(call('save',{revision:fork.revision}));
  assert.equal(digest(),external);
  assert.equal((await call('status')).dirty,true);
  writeFileSync(path,bytes);
  const final = await call('save',{revision:fork.revision});
  assert.equal(final.dirty,false);
  const output = digest();
  await call('discard',{revision:final.revision});
  await app.close();
  app = new RunningTree(join(root,'cold'));
  const ws = await app.dispatch('workspace.add',{path:project});
  const reopened = await app.dispatch('document.open',{workspace:ws.id,path});
  assert.equal(reopened.dirty,false);
  assert.equal(reopened.version,output);
  const content = (await app.dispatch('document.preview',{id:reopened.id,workspace:ws.id,...astRequest(format,selector)})).content;
  if (format!=='pdf') assert.match(JSON.stringify(content),/arch07-second-q91/);
  else assert.equal(content.pageCount,2);
  t.diagnostic(JSON.stringify({format,original,output,first:first.historyNode,fork:fork.historyNode,revision:final.revision}));
});

test('a format owns target exceptions, standard fallback and derived cache identity', async () => {
  const engine = new NativeFormat('docx',{open:async () => undefined,
    policy:target => target.product==='fixture' && target.version==='1'
      ? [{rule:'line',behavior:'reserve',basis:'observed',evidence:'fixture/line-1'}] : []});
  await engine.open({id:'local',name:'local.docx',bytes:new Uint8Array([1]),history:[],cursor:0,cleanCursor:0});
  const lookup = (product, version='1', fonts='local') => engine.project('local',{view:'document-policy',
    target:{product,version,platform:'macOS',language:'zh',fonts,purpose:'display'}});
  const base = await lookup('standard');
  assert.equal((await lookup('fixture')).decisions[0].behavior,'reserve');
  assert.deepEqual((await lookup('fixture','2')).decisions,[]);
  assert.notEqual((await lookup('standard','1','fallback')).key,base.key);
  assert.deepEqual(await lookup('standard'),base);
  await assert.rejects(lookup(''),/无效/);
  await engine.release();
});
