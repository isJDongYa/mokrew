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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const fixture = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx/'
  + 'regressions/xsd-modify-verifier/pptx-strict-portable-modify-verifier.pptx');
const evidence = resolve(process.argv[3] ?? 'dist/test-results/pptx-modify-verifier-lifecycle');
const load = (name,path) => import(pathToFileURL(join(tree,'node_modules/@mokrew',name,'dist',path)));
const [{RunningTree},{create},{documentEngine,pptxModifyPasswordRequiredCode}] = await Promise.all([
  load('tree','startup.js'), load('growth.document.pptx','format.js'), load('contracts','document-engine.js'),
]);
const lock = readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const fixturePassword = 'Mokrew 口令🧪 sample';
const titleAfterUserEdit = 'Title edited after authenticating';
const titleAfterAgentEdit = 'Title changed by the current Agent';
const area = realpathSync(mkdtempSync(join(tmpdir(),'mokrew-pptx-modify-lifecycle-')));
const state = join(area,'state');
const project = join(area,'project');
const file = join(project,basename(fixture));
const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area,'home');
mkdirSync(project);
copyFileSync(fixture,file);
mkdirSync(evidence,{recursive:true});
const original = readFileSync(file);
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const parts = unzipSync(original);
let runtime = new RunningTree(state);
let provider;
const locked = {code:pptxModifyPasswordRequiredCode};
const record = doc => runtime.store.read().documents.find(entry => entry.id===doc);
const credentials = () => join(runtime.store.paths.credentials,'entries');
const owner = () => runtime.tree.startById('mokrew.documents');
try {
  const {id:workspace} = await runtime.dispatch('workspace.add',{path:project});
  const dispatch = (action,args={}) => runtime.dispatch(action,{workspace,...args});
  const first = await dispatch('document.open',{path:file});
  const {id} = first;
  const call = (action,args={}) => dispatch(action,{id,...args});
  const preview = async () => call('document.preview');
  const start = await preview();
  const slide = start.content.presentation.slides[0];
  const candidate = slide.elements.find(row => row.type==='shape' && typeof row.text==='string' && row.text.trim());
  assert.ok(candidate?.text,'fixture has native title text to test');
  const title = async () => (await preview()).content.presentation.slides[0].elements.find(row => row.id===candidate.id).text;
  const command = (search,replacement) => ({kind:'presentation.replaceText',slideId:slide.id,search,replacement,matchCase:true});
  const tool = async (name,args={}) => {
    let result = await dispatch('tool.invoke',{name,input:{id,...args}});
    if(result.detailResource) result=JSON.parse(runtime.resources.bytes(result.detailResource).toString());
    return result;
  };

  assert.equal(first.mode,'read');
  assert.equal(await title(),candidate.text);
  const toolRead = await tool('document_read',{pptx:{scope:'text',slideId:slide.id,shapeId:candidate.id}});
  assert.equal(toolRead.ok,true,toolRead.text);
  assert.equal(JSON.parse(toolRead.text).content.pptx.paragraphs.items[0].text,candidate.text);
  const previousCredentials = readdirSync(credentials()).sort();
  await assert.rejects(call('document.mode',{edit:true}),locked);
  await assert.rejects(call('document.save'),locked);
  const {id: copySession} = await dispatch('session.new',{name:'Read-only PPTX copy'});
  const {id: copyDocument} = await dispatch('document.open',{path:file,session:copySession});
  const copyPath = join(project,'read-only-copy.pptx');
  await dispatch('document.save',{id:copyDocument,path:copyPath,session:copySession});
  assert.deepEqual(readFileSync(copyPath),original);
  await assert.rejects(dispatch('document.mode',{id:copyDocument,session:copySession,edit:true}),locked);
  await assert.rejects(dispatch('document.save',{id:copyDocument,session:copySession}),locked);
  await dispatch('document.discard',{id:copyDocument,session:copySession});
  const reopenedCopy=await dispatch('document.open',{path:copyPath,session:copySession});
  await assert.rejects(dispatch('document.mode',{id:reopenedCopy.id,session:copySession,edit:true}),locked);
  assert.deepEqual(readFileSync(copyPath),original);
  await dispatch('document.discard',{id:reopenedCopy.id,session:copySession});
  await assert.rejects(call('document.mode',{edit:true,modifyPassword:fixturePassword+'x'}),locked);
  assert.equal(record(id).modifyPasswordCredential,undefined);
  assert.equal(record(id).history.length,0);
  assert.deepEqual(readdirSync(credentials()).sort(),previousCredentials);
  const fromAgent = command(candidate.text,titleAfterAgentEdit);
  await assert.rejects(tool('document_edit',{enterEdit:true,revision:first.revision,command:fromAgent}),locked);
  assert.equal((await call('document.status')).revision,first.revision);
  assert.equal(await title(),candidate.text);

  const documents = owner();
  const credentialDriver = documents.credentials;
  try {
    documents.credentials = {
      get: credential => credentialDriver.get(credential),
      put: () => { throw new Error('test vault refused the credential'); },
      remove: credential => credentialDriver.remove(credential),
    };
    await assert.rejects(call('document.mode',{edit:true,modifyPassword:fixturePassword}),/test vault refused/u);
  } finally { documents.credentials = credentialDriver }
  await assert.rejects(call('document.mode',{edit:true}),locked);
  assert.equal(record(id).mode,'read');
  assert.deepEqual(readdirSync(credentials()).sort(),previousCredentials);

  const enabled = await call('document.mode',{edit:true,modifyPassword:fixturePassword,revision:first.revision});
  assert.equal(enabled.mode,'edit');
  assert.equal(enabled.dirty,false);
  assert.equal(enabled.modifyPasswordCredential,undefined);
  const entry = record(id);
  assert.equal(entry.password,undefined,'modify password must not populate package encryption');
  assert.equal(entry.history.length,0,'successful unlock does not create a document command');
  const credentialPath = join(credentials(),entry.modifyPasswordCredential);
  assert.deepEqual(readdirSync(credentials()).sort(),[...previousCredentials,entry.modifyPasswordCredential].sort());
  assert.ok(!readFileSync(credentialPath).includes(Buffer.from(fixturePassword)));
  assert.ok(!JSON.stringify(runtime.store.read()).includes(fixturePassword));
  const nativeProvider = runtime.tree.startById('mokrew.document.pptx');
  assert.equal(nativeProvider.get(id).source.modifyPassword,undefined,'provider does not retain clear password');

  const userEdit = await call('document.command',{revision:enabled.revision,command:command(candidate.text,titleAfterUserEdit)});
  assert.equal(userEdit.dirty,true);
  assert.equal(await title(),titleAfterUserEdit);
  const readMode = await call('document.mode',{edit:false});
  await assert.rejects(tool('document_edit',{revision:readMode.revision,command:command(titleAfterUserEdit,titleAfterAgentEdit)}),/只读/u);
  const authorizedAgent = await tool('document_edit',{enterEdit:true,revision:readMode.revision,command:command(titleAfterUserEdit,titleAfterAgentEdit)});
  assert.equal(authorizedAgent.ok,true,authorizedAgent.text);
  assert.equal(await title(),titleAfterAgentEdit);
  const editingAgain = await call('document.mode',{edit:true});
  assert.equal(editingAgain.mode,'edit');
  await call('document.command',{revision:(await call('document.status')).revision,direction:'undo'});
  assert.equal(await title(),titleAfterUserEdit);
  assert.equal((await call('document.status')).canRedo,true);
  assert.deepEqual(readFileSync(file),original);

  await runtime.close();
  runtime = new RunningTree(state);
  const restored = await preview();
  assert.equal(restored.document.mode,'edit');
  assert.equal(restored.document.dirty,true);
  assert.equal(restored.document.canRedo,true);
  assert.equal(await title(),titleAfterUserEdit);
  assert.equal(record(id).modifyPasswordCredential,entry.modifyPasswordCredential);

  provider = create();
  const verifyCandidate = await owner().validateProvider(documentEngine('pptx'),provider);
  verifyCandidate();
  const projected = await provider.project(id,{});
  assert.equal(projected.presentation.slides[0].elements.find(row=>row.id===candidate.id).text,titleAfterUserEdit);
  assert.equal(provider.get(id).source.modifyPassword,undefined);
  assert.equal(provider.redo(id),true);
  assert.equal((await provider.project(id,{})).presentation.slides[0].elements.find(row=>row.id===candidate.id).text,titleAfterAgentEdit);
  await provider.release();
  provider = undefined;

  await call('document.command',{revision:(await call('document.status')).revision,direction:'redo'});
  assert.equal(await title(),titleAfterAgentEdit);
  const stored = await call('document.save');
  assert.equal(stored.dirty,false);
  const bytes = readFileSync(file);
  const saved = unzipSync(bytes);
  const changes = Object.keys(parts).filter(part=>!Buffer.from(parts[part]).equals(saved[part]));
  assert.deepEqual(Object.keys(parts).sort(),Object.keys(saved).sort());
  assert.deepEqual(changes,[slide.partPath]);
  assert.match(Buffer.from(saved['ppt/presentation.xml']).toString(),/modifyVerifier/u);
  assert.ok(!bytes.includes(Buffer.from(fixturePassword)));
  copyFileSync(file,join(evidence,basename(fixture)));

  await call('document.discard');
  assert.equal(existsSync(credentialPath),false);
  const fresh = await dispatch('document.open',{path:file});
  assert.equal(fresh.mode,'read');
  assert.notEqual(fresh.id,id);
  await assert.rejects(dispatch('document.mode',{id:fresh.id,edit:true}),locked);
  const reopened = await dispatch('document.preview',{id:fresh.id});
  assert.equal(reopened.content.presentation.slides[0].elements.find(row=>row.id===candidate.id).text,titleAfterAgentEdit);
  assert.deepEqual(readdirSync(credentials()).sort(),previousCredentials);

  assert.equal(readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),lock);
  writeFileSync(join(evidence,'glue-proof.json'),JSON.stringify({
    treeLockSha256:lock,fixture,sourceSha256:digest(original),savedSha256:digest(bytes),changes,
    checks:['read without credentials','missing and wrong password keep presenter read-only','Agent without credential blocked',
      'locked overwrite blocked, protected copy remains byte-identical','vault failure rolls back live editing grant',
      'correct password persists only a vault reference','current Agent can edit same unlocked working copy',
      'normal undo/redo survives restored provider','candidate provider verifies same persisted draft',
      'native save preserves modifyVerifier and never encrypts a previously openable package','fresh reopen is read-only'],
  },null,2)+'\n');
  console.log('PPTX edit password checked through document.mode, Agent, verified history replay, provider candidate, save and cold reopen.');
} finally {
  await provider?.release();
  await runtime.close();
  if(previous===undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
  rmSync(area,{recursive:true,force:true});
}
