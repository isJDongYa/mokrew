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
import { documentCheck, installed, buildId } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import { copyFileSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { extname, join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'local-package-guard');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const source = checkFiles.fixtures;
const output = checkFiles.output;

const body = 'word/document.xml', relations = 'word/_rels/document.xml.rels', vba = 'word/vbaProject.bin';
const original = 'Registry witness: measured depth 42 metres.';
const edited = original.replace('42', '43');
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const engine = channel('mokrew.docx.engine');
const treeSha256 = buildId();

// Run under Node's permission model for evidence about the native host. The
// fixture payload is opaque data. No macro is invoked, decoded or extracted.
const denied = ['child', 'worker', 'addons', 'ffi', 'wasi', 'net'];
const permissions = process.permission && Object.fromEntries(denied.map(name=>[name,process.permission.has(name)]));
if (permissions) for (const name of denied) assert.equal(permissions[name], false, name);

const samples = [
  ['D008', 'docx-01-operations-handbook.docx', 'document', 'ordinary document without macros or signatures'],
  ['D055', 'docx-41-identity.docm', 'macroDocument', 'retain the original VBA part and its internal relationship'],
  ['D056', 'docx-41-identity.dotm', 'macroTemplate', 'retain the macro template identity without inventing a payload'],
  ['D063', 'docx-41-signed-ledger.docx', 'document', 'prevent edits to the signed package and keep its signature intact'],
];

for (const [id, name, identity, title] of samples) test(id + ' ' + title, t => {
  const input = join(source, name);
  const folder = mkdtempSync(join(output, id + '-'));
  const copy = join(folder, name);
  copyFileSync(input, copy);
  const bytes = readFileSync(copy);
  const before = unzipSync(bytes);
  const events = [];
  const log = ({stage,detail}) => {
    if (['command-start','publish','compile-archive','external-source-start'].includes(stage)) events.push([stage,detail]);
  };
  engine.subscribe(log);
  t.after(() => {
    engine.unsubscribe(log);
    assert.deepEqual(readFileSync(input), bytes, 'source fixture untouched');
  });
  const session = open(copy, bytes);
  t.after(()=>session.close());
  const root = session.ast();
  const stages = [], rejected = [];
  const expectRejection = (operation, attempt, expected) => {
    assert.throws(() => {
      try { attempt() }
      catch (error) {
        rejected.push({operation, code:error.code, category:error.category, message:error.message});
        throw error;
      }
    }, expected);
  };
  const info = session.preview().wordPackage;
  const expectedMacros = id === 'D055' ? [vba] : [];
  const expectedType = {
    document:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
    macroDocument:'application/vnd.ms-word.document.macroEnabled.main+xml',
    macroTemplate:'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
  }[identity];
  const check = (s, stage, text) => {
    const state = s.state();
    const view = s.preview();
    const pkg = view.wordPackage;
    assert.equal(pkg.identity, identity);
    assert.equal(pkg.expectedExtension, extname(name));
    assert.equal(pkg.extensionMismatch, false);
    assert.equal(pkg.documentPart, body);
    assert.equal(pkg.contentType, expectedType);
    assert.deepEqual(pkg.macros, expectedMacros);
    assert.deepEqual(pkg.signatures, info.signatures);
    assert.equal(pkg.signatures.length, id==='D063' ? 1 : 0);
    const parts = s.read({scope:'package',limit:100}).word.items;
    assert.equal(parts.find(part=>part.path===body).contentType, expectedType);
    const macroParts = parts.filter(part=>part.contentType==='application/vnd.ms-office.vbaProject');
    assert.deepEqual(macroParts.map(part=>part.path), expectedMacros);
    const links = s.ast().container.relationshipSets.find(set=>set.sourcePart===body).relationships
      .filter(rel=>rel.type==='http://schemas.microsoft.com/office/2006/relationships/vbaProject');
    assert.deepEqual(links.map(rel=>[rel.id,rel.targetMode,rel.resolvedTarget]), expectedMacros.map(path=>['vbaProject','Internal',path]));
    if (id==='D055') {
      assert.equal(macroParts[0].representation, 'opaque-part');
      assert.equal(Object.hasOwn(view.resources,vba), false);
      assert.throws(()=>s.readPreviewResource(vba), /preview resource was not found/u);
      assert.equal(before[vba].length, 2560);
      assert.deepEqual(s.readPart(vba), Buffer.from(before[vba]));
    }
    if (text) {
      const block = view.word.blocks.find(item=>item.text===text);
      assert.ok(block, stage);
      assert.equal(s.read({scope:'paragraph',id:block.id}).word.text, text);
    }
    stages.push({stage,revision:state.revision,cursor:state.cursor,dirty:state.dirty,text});
  };

  const changes = id==='D055' || id==='D056';
  const unchanged = id==='D008' ? undefined : original;
  check(session, 'open', unchanged);
  assert.deepEqual(session.serialize(), bytes);
  if (id!=='D008') {
    const paragraph = root.word.blocks.find(block=>block.text===original);
    const startOffset = original.indexOf('42');
    const command = {kind:'word.editTextSelection',paragraphId:paragraph.id,startOffset,endOffset:startOffset+2,expectedText:'42',text:'43'};
    if (changes) {
      const result = session.apply(command);
      assert.deepEqual(result.changedParts,[body]);
      assert.equal(session.state().dirty,true);
      const updated = session.ast();
      assert.notStrictEqual(updated, root);
      check(session,'edit',edited);
      assert.equal(session.undo(), true);
      assert.strictEqual(session.ast(), root);
      assert.deepEqual(session.serialize(), bytes);
      check(session,'undo',original);
      assert.equal(session.redo(), true);
      assert.strictEqual(session.ast(), updated);
      check(session,'redo',edited);
      assert.deepEqual(readFileSync(copy),bytes,'AST edit has not written the file');
    } else {
      const [signature] = info.signatures;
      assert.equal(signature.status, 'integrity-valid');
      assert.deepEqual(signature.coverage.map(item=>[item.part,item.status]),[[body,'match'],[relations,'match']]);
      assert.equal(signature.certificates[0].validation, 'untrusted');
      const baseline = session.state();
      for (const [operation, attempt] of [
        ['plan',()=>session.plan(command)], ['apply',()=>session.apply(command)],
        ['applyDerived',()=>session.applyDerived(command)],
        ['batch',()=>session.apply({kind:'document.batch',commands:[command]})],
      ]) {
        expectRejection(operation,attempt,{code:'docx-signed',category:'read-only'});
        assert.strictEqual(session.ast(),root);
        assert.deepEqual(session.state(),baseline);
      }
      assert.equal(session.undo(),false);
      assert.equal(session.redo(),false);
      check(session,'rejected',original);
      // Direct compiler checks use separate, modified resource maps. No
      // damaged package is written and no signature is removed.
      for (const [part, token, replacement] of [[body,'measured depth 42','measured depth 43'],
        [relations,'Target="styles.xml"','Target="stylesWithEffects.xml"'],
        [signature.part,'2026-01-19T12:40:09+02:00','2026-01-19T12:40:10+02:00']]) {
        const entries = new Map(readOoxmlArchive(bytes));
        const xml = Buffer.from(entries.get(part)).toString();
        assert.ok(xml.includes(token));
        entries.set(part,Buffer.from(xml.replace(token,replacement)));
        expectRejection('compile '+part,()=>compileDocxArchive(root,entries), /digital signature coverage or integrity would change/u);
      }
    }
  }
  const result = session.save();
  assert.equal(session.state().dirty,false);
  if (changes) assert.deepEqual(events, [['command-start','word.editTextSelection'],['publish',1],['publish',2],['publish',3],['compile-archive','incremental']]);
  else assert.deepEqual(result,bytes);
  writeFileSync(copy,result);
  session.close();
  const disk = readFileSync(copy);
  const after = unzipSync(disk);
  assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
  const changedParts = Object.keys(before).filter(path=>!Buffer.from(before[path]).equals(after[path]));
  assert.deepEqual(changedParts,changes?[body]:[]);
  const cold = open(copy,disk);
  t.after(()=>cold.close());
  check(cold,'reopen',changes?edited:unchanged);
  assert.deepEqual(cold.save(),disk);
  assert.ok(events.every(([stage])=>stage!=='external-source-start'));
  const report = {
    id,name,identity,contentType:info.contentType,copy,treeSha256,sourceSha256:digest(bytes),savedSha256:digest(disk),
    rejected,relationshipSha256:digest(after[relations]),manifestSha256:digest(after['[Content_Types].xml']),
    macros:info.macros.map(path=>({path,bytes:after[path].length,sha256:digest(after[path])})),
    signatures:info.signatures.map(({part,status,coverage})=>({part,status,coverage:coverage.map(({part,status})=>({part,status}))})),
    partCount:Object.keys(after).length,changedParts,stages,events,node:process.version,permissions,
    stringCodeGenerationDisabled:process.execArgv.includes('--disallow-code-generation-from-strings'),
  };
  writeFileSync(join(output,id+'.json'),JSON.stringify(report,null,2)+'\n');
});
