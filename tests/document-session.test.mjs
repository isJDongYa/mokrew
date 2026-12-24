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
import { createHash } from 'node:crypto';
import { chmodSync, statSync, mkdtempSync, mkdirSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { DocumentSessions, astRequest } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/document-session.js';
import { NativeFormat } from '../dist/tree/node_modules/@mokrew/document/dist/native.js';

test('document tools have one compact catalogue and enforce full AST contracts on the host', async t => {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-document-catalogue-')));
  const app = new RunningTree(join(root, 'state'));
  t.after(async () => {
    await app.close();
    rmSync(root, { recursive: true, force: true });
  });
  const catalogue = async (inputBudget, mode = 'full') => {
    const { tools } = await app.tools.requestCatalogue({ mode, inputBudget }, new AbortController().signal);
    return tools.filter(item => item.name.startsWith('document_'));
  };
  const small = await catalogue(23_592);
  assert.deepEqual(small, await catalogue(128_000));
  assert.deepEqual(small, await catalogue(undefined, 'approval'));
  assert.ok(Buffer.byteLength(JSON.stringify(small)) < 4096);
  const fields = Object.fromEntries(small.map(item => [item.name, item.parameters]));
  assert.deepEqual(Object.keys(fields).sort(), ['document_create','document_edit','document_open','document_read','document_render','document_save']);
  const readonly = await catalogue(23_592, 'read-only');
  assert.deepEqual(readonly, small.filter(item => ['document_read','document_render','document_open'].includes(item.name)));
  assert.deepEqual(fields.document_edit.required, ['id', 'revision']);

  const prepare = (name, args) => app.tools.prepare(name, args, {
    session: { id: 'model', permissionMode: 'full' }, callId: 'test', signal: new AbortController().signal,
  });
  for (const key of ['word', 'xlsx', 'pptx', 'pdf']) {
    assert.deepEqual(fields.document_read.properties[key].properties.scope, { type: 'string' });
    await assert.rejects(prepare('document_read', { id: 'doc', [key]: { scope: 'not-an-ast-scope' } }),
      error => error.message.includes(key + '.scope'));
    await assert.rejects(prepare('document_read', { path: 'a', [key]: { scope: 'overview', raw: true } }),
      error => error.message.includes(key + '.raw'));
  }
  await assert.rejects(prepare('document_read', { path: 'a', pptx: { scope: 'text', range: { start: 0 } } }), /pptx\.range\.end/u);
  await assert.rejects(prepare('document_edit', { id:'doc', revision:0, edit: { operation:'replaceText', flow:'none' } }), /edit\.flow/u);
  await assert.rejects(prepare('document_edit', { id:'doc', revision:0, command: { kind:'sheet.setCell', formula:{} } }), /command\.formula\.kind/u);
  await assert.rejects(prepare('document_render', { id:'doc', expectedRegion:{ x:0, y:0, width:20, height:10, other:1 } }), /expectedRegion\.other/u);
  await assert.rejects(prepare('document_edit', { id:'doc', command: { kind:'word.insertParagraph' } }), /revision/u);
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

test('edit retries ignore field order but preserve command sequence, values and revision', async () => {
  const sessions = new DocumentSessions(() => undefined);
  const command = { kind: 'document.batch', commands: [
    { kind: 'op', bounds: { x: 1, y: 2 } }, { kind: 'op', bounds: { x: 3, y: 4 } },
  ] };
  const input = { revision: 3, command, requestId: 'batch' };
  const reordered = { commands: [{ bounds: { y: 2, x: 1 }, kind: 'op' }, command.commands[1]], kind: command.kind };
  let writes = 0;
  const run = async args => sessions.edit('a', args, true, async () => ({ cursor: ++writes }));
  const [first, replay] = await Promise.all([run(input), run({ ...input, command: reordered })]);
  assert.deepEqual(first, { cursor: 1 });
  assert.deepEqual(replay, first);
  assert.notEqual(first, replay);
  await assert.rejects(run({ ...input, revision: 4 }));
  await assert.rejects(run({ ...input, command: { ...command, commands: command.commands.toReversed() } }));
  await assert.rejects(run({ ...input, command: { ...command, commands: [command.commands[0], command.commands[0]] } }));
  assert.deepEqual(await run(input), first);
  assert.equal(writes, 1);
  await sessions.drain();
});

test('only a correlated save may publish, even before a first save or after a failed compile', async t => {
  const accepted = [];
  let broken = false;
  let receipts = 0, restored = 0;
  const engine = new NativeFormat('docx', { open: async () => ({
    serialize() { if (broken) throw new Error('interrupted'); return Uint8Array.of(1) },
    restoreCleanCursor() { restored++ },
    outputReceipt() { return ++receipts },
    acceptSaved(value) { accepted.push(value) }, close() {},
  }) });
  t.after(() => engine.release());
  await engine.open({id:'doc', name:'one.docx', bytes:Uint8Array.of(0), history:[], cursor:0, cleanCursor:0});
  const stale = {code:'DOCUMENT_STALE_SAVE'};
  assert.equal(restored, 1);
  assert.deepEqual(accepted, []);
  const out = await engine.serialize('doc', false);
  assert.equal(receipts, 0);
  for (const arg of [out, 0, undefined]) assert.throws(() => engine.saved('doc', arg), stale);
  await assert.rejects(engine.serialize('doc', false, {saveId:''}));
  const first = await engine.serialize('doc', false, {saveId:'1'});
  broken = true;
  await assert.rejects(engine.serialize('doc', false, {saveId:'2'}), /interrupted/);
  for (const id of ['1','2']) assert.throws(() => engine.saved('doc', first, id), stale);
  broken = false;
  const second = await engine.serialize('doc', false, {saveId:'3'});
  assert.throws(() => engine.saved('doc', undefined, '3'), stale);
  assert.throws(() => engine.saved('doc', 0, '3'), stale);
  await engine.serialize('doc', false);
  engine.saved('doc', second.slice(), '3');
  assert.deepEqual(accepted, [2]);
  assert.throws(() => engine.saved('doc', second, '3'), stale);
});

test('discarding an unpublished compilation never acknowledges it or cancels its successor', async () => {
  const accepted = [];
  const gate = Promise.withResolvers();
  const arrived = Promise.withResolvers();
  let suspended = true;
  let next = 0;
  const engine = new NativeFormat('xlsx', { open:async () => ({
    serializeForSave: async () => {
      if (suspended) { arrived.resolve(); await gate.promise }
      return Uint8Array.of(7);
    },
    restoreCleanCursor() {},
    outputReceipt: () => ++next, acceptSaved: ticket => accepted.push(ticket), close() {},
  }) });
  const open = () => engine.open({ id:'book', name:'book.xlsx', bytes:new Uint8Array(), history:[],cursor:0,cleanCursor:0 });
  const compile = saveId => engine.serialize('book',false,{saveId});
  const stale = {code:'DOCUMENT_STALE_SAVE'};
  await open();
  const pending = compile('pending');
  await arrived.promise;
  engine.discardSave('book','pending');
  suspended = false;
  gate.resolve();
  await assert.rejects(pending,stale);
  const abandoned = await compile('blocked');
  engine.discardSave('book','blocked');
  assert.throws(() => engine.saved('book',abandoned,'blocked'),stale);
  const published = await compile('retry');
  assert.deepEqual(abandoned,published);
  engine.discardSave('book','blocked');
  engine.saved('book',published,'retry');
  engine.discardSave('book','retry');
  await compile('closing');
  engine.close('book');
  engine.discardSave('book','closing');
  await open();
  const active = await compile('new');
  engine.discardSave('book','closing');
  engine.saved('book',active,'new');
  assert.deepEqual(accepted,[2,4]);
  await engine.release();
});

test('a save acknowledgement belongs to a live document and survives a copied output buffer', async () => {
  const accepted = [];
  const engine = new NativeFormat('docx',{open:async ({id}) => ({
    serialize:() => new Uint8Array([1,2]), outputReceipt:() => id, acceptSaved:value => accepted.push(value), close:() => {},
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
  assert.throws(() => engine.saved('a',copy), {code:'DOCUMENT_STALE_SAVE'});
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
  // The same JSON object can return through another transport with its keys
  // in a different order. A different value still conflicts with this ID.
  const reordered = Object.fromEntries(Object.entries(input.command).reverse());
  await call('command', { ...input, command: reordered });
  await assert.rejects(call('command',{...input,command:command('second')}));
  const replay = await call('status');
  assert.equal(replay.revision, first.revision);
  assert.equal(replay.cursor, first.cursor);
  assert.equal(replay.historyNode, first.historyNode);
  assert.equal(digest(), original);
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
  if (format!=='pdf' && process.getuid?.()!==0 && process.platform!=='win32') {
    // Refuse publication in the real directory. The same revision must be
    // retryable, without a ghost save, a cleared draft or a history jump.
    const mode=statSync(project).mode & 0o777;
    chmodSync(project,0o555);
    try {
      await assert.rejects(call('save',{revision:first.revision}), /EACCES|EPERM|权限|禁止|写入/u);
      assert.equal(digest(),original);
      assert.deepEqual(await call('status'),first);
    } finally { chmodSync(project,mode) }
  }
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

test('an incomplete Office compilation cannot acquire an ordinary save receipt',async t=>{
  const {zipSync,strToU8}=await import('fflate');
  const part=strToU8('<root/>');
  const manifest=type=>strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/items/primary.xml" ContentType="'+type+'"/></Types>');
  const target=(path,mode='Internal')=>strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="'+path+'" TargetMode="'+mode+'"/></Relationships>');
  const names={'[Content_Types].xml':manifest('application/x-test+xml'),'_rels/.rels':target('items/primary.xml'),'items/primary.xml':part,
    'items/_rels/primary.xml.rels':strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r" Type="urn:example:private" Target="picture.bin#fragment"/><Relationship Id="u" Type="urn:example:private" Target="already-missing.bin"/></Relationships>'),
    'items/picture.bin':new Uint8Array([82,17])};
  const {'items/picture.bin':_,...missing}=names;
  const source=zipSync(names);
  for(const format of ['docx','xlsx','pptx']) {
    let candidate,receipts=0,accepted=0;
    const engine=new NativeFormat(format,{
      open:async()=>({close(){},restoreCleanCursor(){},serialize:()=>candidate,
        outputReceipt(){return ++receipts},acceptSaved(){accepted++}}),
    });
    t.after(()=>engine.close('local'));
    await engine.open({id:'local',name:'file.'+format,bytes:source,history:[],cursor:0,cleanCursor:0});
    const save=()=>engine.serialize('local',false,{saveId:'current'});
    for(candidate of [new Uint8Array(),source.slice(0,-10),zipSync({'items/primary.xml':part}),
      zipSync({...names,'_rels/.rels':new Uint8Array()}),
      zipSync({...names,'[Content_Types].xml':manifest('application/x-other+xml')}),
      zipSync({...names,'_rels/.rels':target('items/lost.xml')}),
      zipSync({...names,'_rels/.rels':target('https://example.invalid/item','External')}),
      zipSync({...names,'items/primary.xml':new Uint8Array()}),
      zipSync({...names,'items/primary.xml':strToU8('<root><element/>')}),
      zipSync({...names,'items/primary.xml':strToU8('<another/>')}),
      zipSync(missing),zipSync({...names,'items/picture.bin':new Uint8Array()})]) {
      await assert.rejects(save(),{code:'DOCUMENT_INCOMPLETE_OUTPUT'});
      assert.throws(()=>engine.saved('local',source,'current'),{code:'DOCUMENT_STALE_SAVE'});
    }
    assert.equal(receipts,0);
    candidate=zipSync({...names,'items/primary.xml':strToU8('<root><edited/></root>')});
    engine.saved('local',await save(),'current');
    assert.equal(accepted,1);
    assert.equal(receipts,1);
  }
});

test('an unowned package branch must survive ordinary publication even when the writer removes all its links',async t=>{
  const {strToU8,zipSync}=await import('fflate');
  const rels=xml=>strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+xml+'</Relationships>');
  const primary='<Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="doc.xml"/>';
  const privateLink='<Relationship Id="r1" Type="urn:example:aux" Target="data/vault.bin#mark"/>';
  const outside='<Relationship Id="remote" Type="urn:example:note" TargetMode="External" Target="https://example.invalid/a"/>';
  const nested='<Relationship Id="more" Type="urn:example:extra" Target="item.bin"/>';
  const content=type=>strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+
    '<Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="'+type+'"/></Types>');
  const root='_rels/.rels',side='data/_rels/vault.bin.rels',binding='[Content_Types].xml';
  const main={[binding]:content('application/octet-stream'),[root]:rels(primary),'doc.xml':strToU8('<doc/>')};
  const original={...main,[root]:rels(primary+privateLink),'data/vault.bin':strToU8('a'),
    'data/item.bin':strToU8('b'),[side]:rels(outside+nested),
    'data/_rels/item.bin.rels':rels(nested.replace('item.bin','vault.bin'))};
  for(const format of ['docx','xlsx','pptx']){
    let output,receipts=0;
    const engine=new NativeFormat(format,{open:async()=>({restoreCleanCursor(){},close(){},
      serialize:()=>zipSync(output),outputReceipt:()=>++receipts,acceptSaved(){}})});
    t.after(()=>engine.close('doc'));
    await engine.open({id:'doc',name:'doc.'+format,bytes:zipSync(original),history:[],cursor:0,cleanCursor:0});
    const save=()=>engine.serialize('doc',false,{saveId:'trial'});
    for(output of [main,{...original,[root]:rels(primary+privateLink.replace('vault','item'))},
      {...original,[binding]:content('application/x-other')},{...original,'data/item.bin':strToU8('c')},
      {...original,[side]:rels(outside+nested.replace('item','vault'))},
      {...original,[side]:rels(outside.replace('/a','/b')+nested)}]){
      await assert.rejects(save(),{code:'DOCUMENT_INCOMPLETE_OUTPUT'});
    }
    assert.equal(receipts,0);
    // A normal edit can still add document metadata and reorder package bindings.
    const props='<Relationship Id="props" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="props.xml"/>';
    output={...original,[root]:rels(privateLink+primary+props),'props.xml':strToU8('<metadata/>'),'doc.xml':strToU8('<doc>edited</doc>')};
    engine.saved('doc',await save(),'trial');
    assert.equal(receipts,1);
  }
});
