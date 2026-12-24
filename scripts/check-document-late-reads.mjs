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
// Run from the format tree after the session417 desktop scenario. Delay only
// delivery of already-computed results. The provider, AST and edits are real.
import { fixtureEngine } from './document-service-fixture.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {copyFileSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, statSync, writeFileSync} from 'node:fs';
import {join, resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {setTimeout as wait} from 'node:timers/promises';

const [format] = process.argv.slice(2);
const data = realpathSync('tmp/arch07');
const out = mkdtempSync(join(data, 'late-'));
console.log(out);
const read = file => JSON.parse(readFileSync(file, 'utf8'));
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const digest = value => sha(JSON.stringify(value));
const ui = read(process.env.MOKREW_SESSION_EVIDENCE ?? join(data, 'session417/files/session.json'));
const step = key => ui.steps.find(s => s.step === key);
const build = sha(readFileSync(join(tree, 'tree-lock.json')));
assert.equal(ui.build, build);
const location = join(out, 'workspace');
mkdirSync(location);
const path = join(location, ui.name);
const sample = join(process.env.MOKREW_TEST1_DIR, '__echoink_document_fixtures__', format, ui.name);
copyFileSync(sample, path);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = location;
const original = sha(readFileSync(sample));
assert.equal(original, ui.original);
const load = (pkg, name) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', pkg, 'dist', name+'.js')));
const {RunningTree} = await load('tree', 'startup');
const {documentEngine} = await load('contracts', 'document-engine');
const {start, release} = await load('growth.document.'+format, 'index');
const contract = documentEngine(format);
const installed = await fixtureEngine(format);
const candidate = 'fixture.late.' + format;
const scenario = {
  docx: {word:{scope:'paragraph', id:'word:para:E0000000'}},
  xlsx: {xlsx:{scope:'cell', sheetId:'workbook:sheet:1', cell:'A1'}},
  pptx: {pptx:{scope:'slide', page:1}},
  pdf: {pdf:{scope:'text', page:1}},
}[format];
const position = format === 'xlsx'
  ? {sheet:'workbook:sheet:1', rowStart:1, columnStart:1, rowCount:2, columnCount:3} : {page:1};
const extract = content => content.word?.text ?? content.xlsx?.cell.value ??
  content.pptx?.shapes.items[0].text ?? content.items?.[0]?.text;
const visible = content => content.word?.blocks[0].text ?? content.rows?.[0].cells[0].value ??
  content.presentation?.slides[0].elements[0].text ?? content.pages[0].textItems[0].text;
const report = {format, build, original, name:ui.name, events:[]};
function record(event, fields) {
  report.events.push({event, ...fields});
  writeFileSync(join(out, 'report.json'), JSON.stringify(report,null,2)+'\n');
}
const app = new RunningTree(join(out, 'state'));
const opened = Promise.withResolvers(), resume = Promise.withResolvers();
const held = new Set();
let armed = false;
const timeout = wait(60000, null, {ref:false}).then(() => {throw new Error('No response at gate')});
try {
  const workspace = (await app.dispatch('workspace.add', {path:location})).id;
  const {id} = await app.dispatch('document.open', {workspace, path});
  const call = (type, options={}) => app.dispatch('document.'+type, {workspace, id, ...options});
  const owner = app.tree.startById('mokrew.documents');
  const agent = async () => {
    let r = await app.dispatch('tool.invoke', {workspace, name:'document_read', input:{id,...scenario}});
    if (r.detailResource) r = JSON.parse(app.resources.bytes(r.detailResource));
    if (!r.ok) throw new Error(r.text);
    return r.value ?? JSON.parse(r.text);
  };
  const preview = () => call('preview', position);
  app.tree.register({
    child:installed.child, declaration:{...installed.declaration, id:candidate, provides:[contract]},
    start(wiring) {
      const engine = start(wiring, {store:app.store});
      const project = engine.project.bind(engine);
      engine.project = async (...args) => {
        const result = await project(...args);
        const type = args[1].view?.endsWith('-agent-ast') ? 'agent' : 'preview';
        if (armed && args[0] === id && !held.has(type)) {
          held.add(type);
          const value = (type === 'agent' ? extract : visible)(result);
          assert.equal(value, step('original').value);
          record('held', {type, value, content:digest(result)});
          if (held.size === 2) opened.resolve();
          await resume.promise;
        }
        return result;
      };
      return engine;
    }, release,
  });
  await app.tree.replace('mokrew.documents', contract, candidate);
  await call('mode', {edit:true});
  const snapshot = async () => {
    const {revision,binding,dirty,historyNode,savedNode,cursor,version} = await call('status');
    const entry = owner.store.read().documents.find(d=>d.id===id);
    return {revision,binding,dirty,historyNode,savedNode,cursor,version,history:digest(entry.history),
      disk:sha(readFileSync(path)),mtime:String(statSync(path,{bigint:true}).mtimeNs)};
  };
  const check = async (value, label) => {
    const state = await snapshot();
    const root = app.tree.startById(candidate).get(id).native.ast();
    const reads=[];
    for (let i=0; i<2; i++) {
      const a = await agent(), p = await preview();
      for (const response of [a,p]) assert.equal(response.document.revision, state.revision);
      assert.equal(extract(a.content), value);
      assert.equal(visible(p.content), value);
      const reading = {agent:digest(a.content), preview:digest(p.content)};
      if (format === 'pdf') {
        const page = p.content.pages[0];
        const {x,y,width,height,contentSource} = page.textItems[0];
        assert.deepEqual(contentSource.streamReference,[8,0]);
        assert.equal(contentSource.operatorIndex,12);
        let r = await app.dispatch('tool.invoke',{workspace, name:'document_render', input:{id,page:1}});
        if (r.detailResource) r = JSON.parse(app.resources.bytes(r.detailResource));
        assert.equal(r.ok,true,r.text);
        const resource = r.resources[0];
        const bytes = Buffer.from(app.resources.bytes(resource));
        assert.equal(bytes.subarray(1,4).toString(),'PNG');
        const pixels = [bytes.readUInt32BE(16),bytes.readUInt32BE(20)];
        assert.ok(pixels.every(v=>v>0));
        const file = label+'-'+i+'.png';
        writeFileSync(join(out,file),bytes);
        reading.image = {resource,file,pixels,sha:sha(bytes),size:[page.width,page.height],
          box:[x,y,width,height],contentSource};
        if (i) assert.equal(reading.image.sha,reads[0].image.sha);
      }
      reads.push(reading);
    }
    assert.deepEqual(await snapshot(), state);
    assert.ok(root === app.tree.startById(candidate).get(id).native.ast());
    assert.equal(state.disk, original);
    record(label,{state, value, reads, unchangedRoot:true});
    return state;
  };
  const before = await check(step('original').value, 'before');
  const command = structuredClone(step('agent-commit').input.command);
  if (format === 'pdf') {
    // Selection handles in the desktop trace are scoped to their own document.
    await assert.rejects(call('command',{revision:before.revision, command}),
      error => error.code === 'PDF_AST_INVALID_SELECTION' && /different document/u.test(error.message));
    assert.deepEqual(await snapshot(),before);
    const {content} = await agent();
    command.target = content.items[0].editTarget;
    record('reselected',{prior:step('agent-commit').input.command.target,current:command.target});
  }
  armed = true;
  const pending = Promise.allSettled([agent(),preview()]);
  await Promise.race([opened.promise, pending.then(results=>{throw new Error('Gate not reached '+JSON.stringify(results).slice(0,160))}),timeout]);
  armed = false;
  await Promise.race([call('command', {revision:before.revision, command}),timeout]);
  const edited = step('agent-live').value;
  const after = await check(edited, 'newer-before-delivery');
  assert.equal(after.cursor, before.cursor+1);
  assert.equal(after.revision, before.revision+1);
  resume.resolve();
  for (const [index,result] of (await Promise.race([pending,timeout])).entries()) {
    const type = index === 0 ? 'agent' : 'preview';
    if (result.status === 'rejected') {
      assert.match(result.reason.message, /重新读取|已更改|过期|已变化|持续更改/u);
      record('rejected',{type, code:result.reason.code, message:result.reason.message});
    } else {
      const {document,content} = result.value;
      assert.equal(document.revision,after.revision);
      assert.equal((index === 0 ? extract : visible)(content),edited);
      record('retried',{type,revision:document.revision,value:edited});
    }
  }
  assert.deepEqual(await check(edited, 'after'), after);
  assert.equal(sha(readFileSync(sample)), original);
  record('verified', {late:held.size});
  console.log('verified',format);
} finally {
  resume.resolve();
  await app.close();
}
