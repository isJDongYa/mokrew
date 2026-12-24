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
// Exercise native edit and save invariants using the desktop run for the same build.
import assert from 'node:assert/strict';
import {createHash,randomUUID} from 'node:crypto';
import {copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';

const format = process.argv[2];
const tests = {docx:typing, xlsx:receipts, pptx:preflight, pdf:protectedQueries};
assert.ok(Object.hasOwn(tests,format));
const ev = realpathSync('tmp/arch07');
const tree = realpathSync(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const digest = path => sha(readFileSync(path));
const desktop = JSON.parse(readFileSync(process.env.MOKREW_SESSION_EVIDENCE,'utf8'));
assert.ok(desktop.name.endsWith('.' + format));
const original = join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__',format,desktop.name);
const result = mkdtempSync(join(ev,'transaction-'));
console.log(result);
assert.equal(digest(join(tree,'tree-lock.json')),desktop.build);
assert.equal(digest(original),desktop.original);
const audit = {format,build:desktop.build,source:original,sha:desktop.original,steps:[]};
const record = (stage,info) => {
  audit.steps.push({stage,...info});
  writeFileSync(join(result,'report.json'),JSON.stringify(audit,null,2)+'\n');
};
const folder = join(result,'workspace');
mkdirSync(folder);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = folder;
const {RunningTree} = await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
const app = new RunningTree(join(result,'state'));
let workspace;
try {
  workspace = (await app.dispatch('workspace.add',{path:folder})).id;
  await tests[format]();
  if (format !== 'pdf') await protectedSave();
  assert.equal(digest(original),desktop.original);
  record('verified',{untouched:true});
  console.log('verified',format);
} finally {
  await app.close();
}

async function open(name,existing=false,options={}) {
  const path = join(folder,name+'.'+format);
  if (!existing) copyFileSync(original,path);
  const {id} = await app.dispatch('document.open',{workspace,path,...options});
  const call = (op,args={}) => app.dispatch('document.'+op,{workspace,id,...args});
  const engine = app.tree.startById('mokrew.document.'+format);
  const owner = app.tree.startById('mokrew.documents');
  // Only use identity for the read-side immutability assertion. Read values through the tool.
  const root = () => engine.get(id).native.ast();
  const state = async () => {
    const {revision,binding,historyNode,savedNode,dirty,cursor,version} = await call('status');
    const entry = owner.store.read().documents.find(d=>d.id===id);
    return {id,path,revision,binding,historyNode,savedNode,dirty,cursor,version,
      history:sha(JSON.stringify(entry.history)),disk:digest(path)};
  };
  const tool = async (name,args) => {
    let r = await app.dispatch('tool.invoke',{workspace,name,input:{id,...args}});
    if (r.detailResource) r = JSON.parse(app.resources.bytes(r.detailResource));
    if (!r.ok) throw new Error(r.text);
    return r.value ?? JSON.parse(r.text);
  };
  const inspect = async (stage,expected) => {
    const before = await state();
    const obj = root();
    const selector={
      docx:{word:{scope:'paragraph',id:'word:para:E0000000'}},
      xlsx:{xlsx:{scope:'cell',sheetId:'workbook:sheet:1',cell:'A1'}},
      pptx:{pptx:{scope:'slide',page:1}},
    }[format];
    const {document,content} = await tool('document_read',selector);
    const value = content.word?.text ?? content.xlsx?.cell.value ?? content.pptx?.shapes.items[0].text;
    assert.equal(document.revision,before.revision);
    assert.equal(value,expected);
    assert.ok(obj===root());
    assert.deepEqual(await state(),before);
    record(stage,{value,state:before});
    return before;
  };
  const move = async direction => call('command',{direction,revision:(await state()).revision});
  return {id,path,call,engine,root,state,tool,inspect,move};
}

async function typing() {
  const doc = await open('typing');
  await doc.call('mode',{edit:true});
  const start = await doc.inspect('before','ALPHA 417');
  let value = 'ALPHA 417';
  let revision = start.revision;
  for (const c of '273') {
    const command = {kind:'word.editTextSelection',paragraphId:'word:para:E0000000',
      startOffset:value.length,endOffset:value.length,text:c};
    const request = {revision,typingGroup:'hardware-keyboard',wordParagraphUpdate:true,command};
    const prior = doc.root();
    const {change} = await doc.call('command',request);
    record('insert',{request,change});
    assert.notEqual(prior,doc.root());
    assert.equal(change.baseRevision,revision);
    assert.equal(change.revision,revision+1);
    assert.equal(change.historyMerged,revision!==start.revision);
    assert.ok(change.paragraphUpdate);
    assert.equal(change.selection.end.offset,value.length+1);
    value += c;
    revision++;
    const current = await doc.inspect('published',value);
    assert.equal(current.cursor,start.cursor+1);
    assert.equal(current.revision,revision);
    assert.equal(current.disk,start.disk);
  }
  await doc.move('undo');
  const undo = await doc.inspect('undo','ALPHA 417');
  assert.equal(undo.cursor,start.cursor);
  await doc.move('redo');
  await doc.inspect('redo',value);
  await doc.call('save');
  const saved = await doc.inspect('saved',value);
  assert.equal(saved.dirty,false);
  await doc.call('discard');
  const other = await open('typing',true);
  assert.notEqual(other.id,doc.id);
  const cold = await other.inspect('reopen',value);
  assert.equal(cold.disk,saved.disk);
}

async function receipts() {
  const a = await open('data-a');
  const b = await open('data-b');
  assert.notEqual(a.id,b.id);
  assert.notEqual(a.path,b.path);
  assert.notEqual(a.root(),b.root());
  const edit = async (doc,value) => {
    await doc.call('mode',{edit:true});
    const revision = (await doc.state()).revision;
    await doc.call('command',{revision,command:{kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'A1',value}});
    const state = await doc.inspect('edited',value);
    assert.equal(state.dirty,true);
    assert.equal(state.disk,desktop.original);
  };
  await edit(a,4172);
  await edit(b,4179);
  const pending = await b.state();
  const root = b.root();
  const receipt = 'transaction-a-'+a.id;
  const bytes = await a.engine.serialize(a.id,false,{saveId:receipt});
  await b.engine.serialize(b.id,false,{saveId:'transaction-b-'+b.id});
  const reject = async stage => {
    await assert.rejects(async()=>b.engine.saved(b.id,Uint8Array.from(bytes),receipt),error=>{
      record(stage,{message:error.message,code:error.code,receipt});
      return error.code==='DOCUMENT_STALE_SAVE';
    });
    assert.ok(b.root()===root);
    assert.deepEqual(await b.inspect('unchanged',4179),pending);
  };
  await reject('foreign-before-publish');
  await a.call('save');
  const first = await a.inspect('saved-a',4172);
  assert.equal(first.dirty,false);
  assert.equal(first.disk,sha(bytes));
  await reject('foreign-after-publish');
  await b.move('undo');
  await b.inspect('undo-b',417);
  await b.move('redo');
  await b.inspect('redo-b',4179);
  await b.call('save');
  const second=await b.inspect('saved-b',4179);
  assert.equal(second.dirty,false);
  assert.notEqual(first.disk,second.disk);
  assert.deepEqual(await a.state(),first);
  await a.call('discard');
  await b.call('discard');
  for (const [name,value,hash] of [['data-a',4172,first.disk],['data-b',4179,second.disk]]) {
    const doc=await open(name,true);
    const r=await doc.inspect('reopen-'+name,value);
    assert.equal(r.disk,hash);
    for (const [cell,expected,expression] of [['B1',value+1,'A1+1'],['C1',(value+1)*2,'B1*2']]) {
      const {content}=await doc.tool('document_read',{xlsx:{scope:'cell',sheetId:'workbook:sheet:1',cell}});
      assert.equal(content.xlsx.cell.value,expected);
      assert.equal(content.xlsx.cell.formula.text,expression);
      record('dependent',{name,cell,expected,expression});
    }
  }
}

async function preflight() {
  const doc=await open('title');
  const initial=await doc.inspect('initial','ALPHA 417');
  const make=(revision,search,replacement)=>({revision,enterEdit:true,command:{
    kind:'presentation.replaceText',slideId:'256',search,replacement}});
  const dry=async input=>{
    const state=await doc.state();
    const root=doc.root();
    const {preflight}=await doc.tool('document_edit',{...input,dryRun:true});
    assert.ok(preflight.valid && preflight.wouldChange);
    assert.deepEqual(preflight.affectedSlideIds,['256']);
    assert.deepEqual(await doc.state(),state);
    assert.ok(doc.root()===root);
    record('dry',{input,preflight,unchanged:state});
    return preflight;
  };
  const stale=make(initial.revision,'ALPHA 417','ALPHA 4172');
  const first=await dry(stale);
  await doc.inspect('cancelled','ALPHA 417');
  await doc.tool('document_edit',make(initial.revision,'ALPHA 417','ALPHA 4173'));
  const update=await doc.inspect('intervening','ALPHA 4173');
  assert.equal(update.revision,initial.revision+1);
  const active=doc.root();
  await assert.rejects(doc.tool('document_edit',stale),error=>{
    record('refused',{message:error.message});
    return /重新|修订|版本|过期|revision/iu.test(error.message);
  });
  assert.ok(doc.root()===active);
  assert.deepEqual(await doc.state(),update);
  const refreshed=make(update.revision,'ALPHA 4173','ALPHA 4172');
  const second=await dry(refreshed);
  const {receipt}=await doc.tool('document_edit',refreshed);
  assert.deepEqual(first.changedNodeIds,second.changedNodeIds);
  for (const key of ['changedNodeIds','affectedSlideIds','changes','resourceChanges'])
    assert.deepEqual(second[key],receipt[key]);
  record('published',{receipt});
  const edited=await doc.inspect('author','ALPHA 4172');
  assert.equal(edited.cursor,initial.cursor+2);
  assert.equal(edited.disk,desktop.original);
  await doc.move('undo');
  await doc.inspect('undo','ALPHA 4173');
  await doc.move('redo');
  await doc.inspect('redo','ALPHA 4172');
  await doc.call('save');
  await doc.call('discard');
  const cold=await open('title',true);
  await cold.inspect('reopen','ALPHA 4172');
}

async function protectedQueries() {
  const source = join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__',format,'pdf-04-annotations-and-attachment.pdf');
  const checksum = digest(source);
  copyFileSync(source,join(folder,'policy.pdf'));
  const base = await open('policy',true,{editor:true});
  const {content} = await base.tool('document_read',{pdf:{scope:'attachments'}});
  const resource = content.items[0].resourceId;
  const asset = await base.call('resource',{resource});
  assert.ok(asset.base64);
  const first = await base.state();
  record('owner',{source,checksum,first,resource,asset:sha(Buffer.from(asset.base64,'base64'))});
  const path = join(folder,'restricted.pdf');
  const userPassword = 'mock-read-permissions';
  await base.call('pdfProtect',{path,revision:first.revision,method:'password',permissions:[],
    encryptMetadata:true,userPassword,ownerPassword:'mock-owner-permissions'});
  const deny = async (name,action,pattern) => {
    await assert.rejects(action(),error=>{
      record('denied',{name,message:error.message});
      assert.doesNotMatch(error.message,/NORTH BAY|FIELD TEST|fixture-reading.csv/iu);
      return pattern.test(error.message);
    });
  };
  await base.call('discard');
  await deny('retired-resource',()=>base.call('resource',{resource}),/不存在|未打开|找不到|关闭|失效|无权|授权|不可用|未找到|not found/iu);
  const target = await open('restricted',true,{editor:true,password:userPassword});
  const state = await target.state();
  // Protected, read-only documents have no writable native instance.
  // Compare the actual public AST revision and retained source binding.
  const sourceBinding = target.engine.get(target.id).source;
  const revision = async () => (await target.call('preview',{page:1})).content.astRevision;
  const snapshot = await revision();
  assert.ok(snapshot!==undefined);
  const {policy} = (await target.call('preview',{view:'security',policy:true})).content;
  assert.equal(policy.file,'user');
  for (const key of ['copy','agentRead','extract']) assert.equal(policy.actions[key],false);
  assert.equal(policy.actions.display,true);
  record('protected',{state,policy,snapshot});
  for (const [name,action] of [
    ['text',()=>target.tool('document_read',{pdf:{scope:'text',page:1}})],
    ['image',()=>target.tool('document_render',{page:1})],
    ['ocr',()=>target.tool('document_read',{pdf:{scope:'ocr-candidates',page:1}})],
    ['search',()=>target.tool('document_read',{pdf:{scope:'search',query:'BAY'}})],
    ['attachment',()=>target.call('resource',{resource})],
  ]) {
    await deny(name,action,/权限|不允许|未授权|只读|保护|授权|拷贝|限制|复制|读取|permission|protected/iu);
    assert.deepEqual(await target.state(),state);
    assert.ok(target.engine.get(target.id).source===sourceBinding);
    assert.deepEqual(await revision(),snapshot);
  }
  const assist = await target.call('preview',{view:'pdf-accessible-page',page:1});
  assert.ok(assist.content.pages[0].textItems.some(t=>t.text==='NORTH BAY FIELD TEST'));
  assert.deepEqual(await target.state(),state);
  assert.equal(digest(source),checksum);
  assert.equal(digest(first.path),checksum);
  assert.deepEqual(assist.content.astRevision,snapshot);
  record('recheck',{sameSource:true,snapshot:assist.content.astRevision,sameHistory:true,assistive:true,protected:digest(path)});
}

async function protectedSave() {
  const password=randomUUID();
  const other=randomUUID();
  const source=await open('public',false,{password:other});
  const initial=format==='xlsx'?417:'ALPHA 417';
  const edited=format==='xlsx'?4172:'ALPHA 4172';
  const command={
    docx:{kind:'word.editTextSelection',paragraphId:'word:para:E0000000',startOffset:9,endOffset:9,text:'2'},
    pptx:{kind:'presentation.replaceText',slideId:'256',search:initial,replacement:edited},
    xlsx:{kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'A1',value:edited},
  }[format];
  const mutate=async doc=>{
    await doc.call('mode',{edit:true});
    const revision=(await doc.state()).revision;
    await doc.call('command',{command,revision});
  };
  const saveCopy=async(doc,name,secret)=>{
    const before=await doc.state();
    await doc.call('save',{path:join(folder,name+'.'+format),password:secret,revision:before.revision});
    assert.deepEqual(await doc.state(),before);
  };
  const locked=async(name,secret,reject)=>{
    const expected={code:'office-password-required'};
    await assert.rejects(open(name,true),expected);
    await assert.rejects(open(name,true,{password:reject}),expected);
    return open(name,true,{password:secret});
  };
  await saveCopy(source,'private',password);
  // A supplied opening credential alone must not encrypt a plain document.
  await mutate(source);
  await source.call('save');
  await source.call('discard');
  const plain=await open('public',true);
  await plain.inspect('public-reopen',edited);
  await plain.call('discard');
  const doc=await locked('private',password,other);
  const before=await doc.inspect('protected-original',initial);
  await doc.call('save');
  assert.equal(digest(doc.path),before.disk);
  await mutate(doc);
  await doc.move('undo');
  await doc.inspect('protected-undo',initial);
  await doc.move('redo');
  await doc.inspect('protected-redo',edited);
  await doc.call('save');
  const saved=await doc.inspect('protected-saved',edited);
  assert.equal(saved.dirty,false);
  assert.notEqual(saved.disk,before.disk);
  await saveCopy(doc,'separate',other);
  await doc.call('discard');
  const reopened=await locked('private',password,other);
  await reopened.inspect('protected-reopen',edited);
  await reopened.call('discard');
  const copy=await locked('separate',other,password);
  await copy.inspect('protected-copy',edited);
  await copy.call('discard');
}
