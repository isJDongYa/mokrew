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
import { installed, buildId, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'merge-boundaries');
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import fs from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import { basename, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';
const { RunningTree } = await installed('tree/dist/startup.js');

const samples = checkFiles.root;
const fixtures = join(samples, '__echoink_document_fixtures__', 'docx');
const output = checkFiles.output;
const picture = 'docx-23-valve-marker-pictures.docx';
const letters = 'docx-65-mail-merge-letters.docx';
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const text = bytes => Buffer.from(bytes).toString('utf8');
const unpack = bytes => Object.values(unzipSync(bytes)).map(text).join('\n');
const decode = file => Buffer.from(file.base64, 'base64');
const body = doc => doc.word.blocks.map(block => block.text).join('\n');
const source = snapshot => snapshot.word.mailMergeSource;
const data = label => Buffer.from('Contact,Address\n' +
  [1, 2, 3].map(n => label + '-Person-' + n + ',' + label + '-Address-' + n).join('\n') + '\n');
const merge = 'word-mail-merge-preview';
const finish = 'word-mail-merge-export';
const disconnect = { kind:'word.setMailMergeSource', clear:true };
const pixels = 'word/media/image1.png';
const cached = ['Stored-Contact', 'Stored-Address'];
const forbidden = /Earlier-(Person|Address)|Revised-(Person|Address)|External-(Person|Address)|\.csv|mailMergeSource|recipientData/i;

// Use D101's external data link and D034's genuine image. Only the scratch
// copy has a local source path and a pair of separately cached merge fields.
function template(csv) {
  const load = name => unzipSync(fs.readFileSync(join(fixtures, name)));
  const parts = load(picture);
  const config = load(letters);
  const rels = 'word/_rels/settings.xml.rels';
  parts['word/settings.xml'] = config['word/settings.xml'];
  parts[rels] = Buffer.from(text(config[rels]).replace('file:///Original/Operational-Recipients.csv', pathToFileURL(csv).href));
  const fields = ['Contact', 'Address'].map((name, i) =>
    '<w:p><w:fldSimple w:instr="MERGEFIELD ' + name + '"><w:r><w:t>' + cached[i] + '</w:t></w:r></w:fldSimple></w:p>').join('');
  parts['word/document.xml'] = Buffer.from(text(parts['word/document.xml']).replace('<w:body>', '<w:body>' + fields));
  return { bytes:zipSync(parts), image:sha(parts[pixels]), xml:sha(parts['word/document.xml']) };
}

function watchCsv(csv) {
  const calls = [], restore = [];
  for (const [target, names] of [[fs,['readFileSync','openSync','readFile','open','createReadStream']], [fs.promises,['readFile','open']]]) {
    for (const name of names) {
      const original = target[name];
      target[name] = function(path, ...args) {
        if (String(path) === csv || String(path) === pathToFileURL(csv).href) calls.push(name);
        return Reflect.apply(original, this, [path,...args]);
      };
      restore.push(() => { target[name] = original; });
    }
  }
  syncBuiltinESMExports();
  return () => {
    for (const reset of restore) reset();
    syncBuiltinESMExports();
    return calls;
  };
}

test('FD-15 external links, cached fields, resource isolation and selected recipients across source changes', async () => {
  fs.mkdirSync(output, {recursive:true});
  const root = fs.realpathSync(fs.mkdtempSync(join(output, 'isolated-')));
  const project = join(root, 'project');
  fs.mkdirSync(project);
  const path = join(project, 'Letter.docx');
  const csv = join(root, 'contacts.csv');
  const input = template(csv);
  fs.writeFileSync(path, input.bytes);
  fs.writeFileSync(csv, data('External'));
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'default');
  const tree = new RunningTree(join(root, 'data'));
  const log = { build:buildId(), fixtures:[letters,picture],
    templateMainPart:input.xml, resource:input.image, cachedFields:cached, resources:[], stages:[] };
  try {
    const workspace = await tree.dispatch('workspace.add', {path:project, name:'Local merge checks'});
    const scope = { workspace:workspace.id, homeWorkspace:workspace.id };
    let id;
    const call = (route, options={}) => tree.dispatch(route, { ...scope, id, ...options });
    const open = async () => {
      id = (await call('document.open',{path})).id;
      await call('document.mode',{edit:true});
    };
    const preview = async (view='workbench', options={}) => (await call('document.preview',{view,...options})).content;
    const read = async word => {
      let reply = await call('tool.invoke',{name:'document_read', input:{id, word}});
      if (reply.detailResource) reply = JSON.parse(tree.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok,true,reply.text);
      return JSON.parse(reply.text).content.word;
    };
    const revision = async () => (await call('document.status')).revision;
    const edit = async command => call('document.command', { revision:await revision(), command });
    const direction = async direction => call('document.command', { revision:await revision(), direction });
    const install = bytes => edit({kind:'word.setMailMergeSource',sourceName:basename(csv),dataBase64:bytes.toString('base64')});
    const exclude = ordinal => edit({kind:'word.setMailMergeRecipientIncluded',ordinal,include:false});
    const reopen = async stage => {
      await call('document.save',{revision:await revision()});
      await call('document.discard');
      id = undefined;
      const bytes = fs.readFileSync(path);
      const parts = unzipSync(bytes);
      assert.equal(sha(parts['word/document.xml']),input.xml);
      assert.equal(sha(parts[pixels]),input.image);
      await open();
      const snapshot = await preview();
      for (const value of cached) assert.ok(body(snapshot).includes(value));
      log.stages.push({stage,revision:await revision(),source:source(snapshot)?.kind ?? 'none',
        excluded:source(snapshot)?.excludedRecords ?? [],templateBytes:bytes.length,
        mergeParts:Object.keys(parts).filter(p=>/mailMerge|recipientData/i.test(p))});
      return unpack(bytes);
    };
    const verifyPlainRead = async () => {
      const paragraphs = JSON.stringify(await read({scope:'body'}));
      for (const value of cached) assert.ok(paragraphs.includes(value));
      assert.doesNotMatch(paragraphs, forbidden);
      const fields = await read({scope:'fields'});
      assert.deepEqual(fields.items.map(field => field.result),cached);
      assert.equal(fields.mailMergeSource?.records,undefined);
      assert.ok(!JSON.stringify(fields).includes(root));
      assert.doesNotMatch(JSON.stringify(fields), /Earlier-|Revised-|External-/);
      const assets = (await read({scope:'resources'})).items;
      assert.doesNotMatch(JSON.stringify(assets), forbidden);
      log.resources.push({ kind:fields.mailMergeSource?.kind ?? 'none', paths:assets.map(asset=>asset.path) });
      const png = assets.find(asset => asset.path === pixels);
      assert.ok(png);
      const request = {revision:await revision(),nodeRef:png.nodeRef,resource:png.path};
      assert.equal(sha(decode(await call('document.resource',request))),input.image);
      return request;
    };

    const stop = watchCsv(csv);
    try {
      await open();
      assert.equal(source(await preview()).kind,'external');
      await verifyPlainRead();
      await assert.rejects(preview(merge,{rows:[0]}),/available/);
      fs.writeFileSync(csv+'.next',data('Revised'));
      fs.renameSync(csv+'.next',csv);
      await verifyPlainRead();
      fs.renameSync(csv,csv+'.offline');
      await call('document.discard');
      id = undefined;
      await open();
      await verifyPlainRead();
      await assert.rejects(preview(finish,{destination:'combined',rows:[0]}),/available/);
    } finally {
      log.externalFileReads = stop();
    }
    assert.deepEqual(log.externalFileReads,[]);
    assert.deepEqual(fs.readFileSync(csv+'.offline'),data('Revised'));
    log.externalCases = ['present','replaced in place','moved and document reopened'];
    await edit(disconnect);
    assert.equal(source(await preview()),undefined);
    await direction('undo');
    assert.equal(source(await preview()).kind,'external');
    await direction('redo');
    assert.doesNotMatch(await reopen('external detached'),forbidden);

    fs.writeFileSync(csv,data('Earlier'));
    await install(fs.readFileSync(csv));
    await exclude(1);
    const earlier = await reopen('embedded A with one exclusion');
    assert.ok(earlier.includes('Earlier-Person-2'));
    assert.deepEqual(source(await preview()).excludedRecords, [1]);
    const oldAsset = await verifyPlainRead();
    const selected = {rows:[2],revision:await revision()};
    const first = await preview(merge, selected);
    assert.match(body(first), /Earlier-Person-3/);
    assert.doesNotMatch(body(first), /Earlier-Person-[12]/);
    assert.doesNotMatch(JSON.stringify(first.resources), forbidden);
    assert.ok(first.resources[pixels]);
    log.previewResources = Object.keys(first.resources);
    assert.doesNotMatch(body(await preview()), /Earlier-Person/);
    fs.writeFileSync(csv, data('Revised'));
    assert.equal(body(await preview(merge,selected)),body(first));
    await install(fs.readFileSync(csv));
    const changed = await preview();
    assert.equal(source(changed).records[2][0],'Revised-Person-3');
    assert.deepEqual(source(changed).excludedRecords ?? [],[]);
    assert.doesNotMatch(JSON.stringify(changed), /Earlier-Person/);
    await assert.rejects(preview(merge,selected), /版本已过期/);
    await assert.rejects(preview(finish, { ...selected,destination:'combined' }), /版本已过期/);
    await assert.rejects(call('document.resource',oldAsset), /版本|失效|过期|stale/i);
    log.staleRequestsRejected = ['preview','export','image resource'];
    await direction('undo');
    assert.deepEqual(source(await preview()).excludedRecords, [1]);
    assert.equal(source(await preview()).records[2][0],'Earlier-Person-3');
    await direction('redo');
    assert.equal(source(await preview()).records[2][0],'Revised-Person-3');
    fs.renameSync(csv,csv+'.moved');
    const revised = await reopen('embedded B, same filename, original offline');
    assert.doesNotMatch(revised,/Earlier-Person|Earlier-Address|recipientData/i);
    assert.match(revised,/Revised-Person-3/);
    await verifyPlainRead();
    await exclude(1);
    const rows = [2,1];
    log.selection = { requestedOrdinals:rows, excludedOrdinals:source(await preview()).excludedRecords, expectedRecords:[3] };
    const checkSelected = text => {
      assert.match(text,/Revised-Person-3/);
      assert.match(text,/Revised-Address-3/);
      assert.doesNotMatch(text,/Earlier-|Revised-(?:Person|Address)-[12]|Stored-(?:Contact|Address)|\.csv|recipientData|mailMergeSource|MERGEFIELD/i);
    };
    const verifyNew = async bytes => {
      checkSelected(unpack(bytes));
      assert.equal(sha(unzipSync(bytes)[pixels]),input.image);
      const copy = join(project, 'Export-' + log.outputs.length + '.docx');
      fs.writeFileSync(copy, bytes);
      const resultId = (await call('document.open',{path:copy,id:undefined})).id;
      const result = (await call('document.preview',{ id:resultId,view:'workbench' })).content;
      assert.equal(source(result),undefined);
      checkSelected(body(result));
      await call('document.discard',{id:resultId});
      log.outputs.push({bytes:bytes.length, sha256:sha(bytes),records:[3]});
    };
    log.outputs = [];
    const request = {rows,revision:await revision()};
    const combined = await preview(finish,{...request,destination:'combined'});
    assert.equal(combined.count,1);
    await verifyNew(decode(combined));
    const separate = unzipSync(decode(await preview(finish,{...request,destination:'separate'})));
    assert.equal(Object.keys(separate).length,1);
    await verifyNew(Object.values(separate)[0]);
    const print = await preview(finish,{...request,destination:'print'});
    assert.equal(print.recordCount,1);
    checkSelected(JSON.stringify(print));
    log.printPreviewRecords = print.recordCount;
    await exclude(0);
    await exclude(2);
    await reopen('all excluded, template retains recipients');
    assert.deepEqual(source(await preview()).excludedRecords,[0,1,2]);
    for (const selection of [{},{rows:[]},{rows:[0,1,2]}]) {
      await assert.rejects(preview(merge,selection),/recipient/);
      await assert.rejects(preview(finish,{destination:'combined',...selection}),/recipient/);
    }
    log.emptySelectionChecks = { implicit:true, explicit:true, allExcluded:true };
    await assert.rejects(edit({...disconnect,sourceName:'contacts.csv'}),/disconnect/);
    await edit(disconnect);
    assert.equal(source(await preview()),undefined);
    await direction('undo');
    assert.deepEqual(source(await preview()).excludedRecords,[0,1,2]);
    await direction('redo');
    assert.doesNotMatch(await reopen('embedded source detached'),forbidden);
    await verifyPlainRead();
    await assert.rejects(preview(merge,{rows:[0]}),/available/);
    await assert.rejects(preview(finish,{destination:'separate',rows:[0]}),/available/);
    assert.deepEqual(fs.readFileSync(csv+'.moved'),data('Revised'));
    assert.deepEqual(fs.readFileSync(csv+'.offline'),data('Revised'));
    log.csvCopiesUnchanged = true;
    assert.equal(log.build, buildId());
    fs.writeFileSync(join(output,'FD-15.json'),JSON.stringify(log,null,2)+'\n');
  } finally {
    await tree.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    fs.rmSync(root,{recursive:true,force:true});
  }
});
