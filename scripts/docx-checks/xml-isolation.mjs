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
import { buildId, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { channel } from 'node:diagnostics_channel';
import fs from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import { Socket } from 'node:net';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');

const name = 'docx-41-uri-ledger.docx';
const input = join(resolve(process.argv[2] ?? process.env.MOKREW_TEST1_DIR ), '__echoink_document_fixtures__', 'docx', name);
const output = resolve(process.argv[3] ?? 'dist/test-results/docx-xml-isolation');
fs.mkdirSync(output, { recursive:true });
const folder = fs.mkdtempSync(join(output,'D065-'));
const copy = join(folder,name);
fs.copyFileSync(input,copy);
const original = fs.readFileSync(copy);
const base = unzipSync(original);
const body = 'word/document.xml', rels = 'word/_rels/document.xml.rels', manifest = '[Content_Types].xml';
const image = 'word/media/image1.png', custom = 'customXml/item1.xml', title = 'Package Custody Register';
const xml = path => Buffer.from(base[path]).toString();
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const engine = channel('mokrew.docx.engine');
const observation = {
  treeSha256:buildId(),
  copy, sourceSha256:sha(original), node:process.version, networkPermission:process.permission?.has('net'),
  controls:[], accesses:[], stages:[], rejected:[], roundTrips:[],
};
const token = 'docx-isolation-sentinel';
const local = join(folder,token+'.xml');
const external = pathToFileURL(local).href;
const remote = 'https://example.invalid/'+token;
const linked = {
  absoluteLink:remote+'#chapter', spaceLink:remote+' raw', chineseLink:'../资料/正文.xml#脚注',
  fileLink:external, encodedLink:'../%E8%B5%84%E6%96%99.xml#note',
};
const hrefs = Object.entries(linked).map(([id,target]) => '<Relationship Id="'+id+'" '+
  'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '+
  'Target="'+target+'" TargetMode="External"/>').join('');
const neighbor = "  邻段 &<>\"'😀\rA\nB\nC  ";
const originalParagraph = 'Registry witness: measured depth 42 metres.';
const edited = originalParagraph.replace('42','43');

function encode(source, encoding) {
  if (encoding==='utf8') return Buffer.from(source);
  if (encoding==='utf8-bom') return Buffer.from('\ufeff'+source);
  if (encoding.endsWith('-no-bom')) {
    const be = encoding.startsWith('utf16be');
    const bytes = Buffer.from(source.replace(/utf-8/iu, be?'UTF-16BE':'UTF-16LE'),'utf16le');
    return be ? bytes.swap16() : bytes;
  }
  const bytes = Buffer.from('\ufeff'+source.replace(/utf-8/iu,'UTF-16'),'utf16le');
  return encoding==='utf16be' ? bytes.swap16() : bytes;
}

function isolate(t) {
  const {accesses,controls} = observation;
  const block = method => () => {
    accesses.push(method);
    throw new Error('blocked '+method);
  };
  t.mock.method(globalThis,'fetch',block('fetch'));
  t.mock.method(Socket.prototype,'connect',block('socket'));
  for (const [target, methods] of [[fs,['open','openSync','readFile','readFileSync','createReadStream']],
    [fs.promises,['open','readFile']]]) {
    for (const method of methods) {
      const original = target[method];
      t.mock.method(target,method,function(path,...args) {
        if (String(path).includes(token)) return block(method)();
        return Reflect.apply(original,this,[path,...args]);
      });
    }
  }
  syncBuiltinESMExports();
  const log = ({stage}) => {
    if (stage==='external-source-start') accesses.push(stage);
    if (['publish','compile-archive','read-query','read-resource'].includes(stage)) observation.stages.push(stage);
  };
  engine.subscribe(log);
  t.after(()=>{
    engine.unsubscribe(log);
    t.mock.restoreAll();
    syncBuiltinESMExports();
    assert.deepEqual(fs.readFileSync(input),original);
    assert.deepEqual(fs.readFileSync(copy),original);
    assert.deepEqual(accesses,[]);
  });
  // Positive controls invoke the replacements only. No DNS query or socket is opened.
  assert.throws(()=>fetch(remote),/blocked fetch/u);
  assert.throws(()=>Socket.prototype.connect(),/blocked socket/u);
  assert.throws(()=>fs.readFileSync(local),/blocked readFileSync/u);
  controls.push(...accesses.splice(0));
  assert.deepEqual(controls,['fetch','socket','readFileSync']);
}

function checkDtds() {
  const source = open(copy,original);
  try {
    assert.deepEqual(source.preview().wordPackage.invalidExternalUris,
      [{part:rels,id:'legacyExternal',target:'https://example.test/route%Q0'}]);
    assert.equal(source.read({scope:'paragraph',id:source.ast().word.blocks[0].id}).word.text,title);
    assert.deepEqual(source.save(),original);
    for (const [part,encoding,declaration,use] of [
      [body,'utf8','<!DOCTYPE w:document>'],
      [rels,'utf16le','<!DOCTYPE Relationships SYSTEM "'+remote+'">'],
      [manifest,'utf8-bom','<!DOCTYPE Types SYSTEM "'+external+'">'],
      [custom,'utf16be','<!DOCTYPE b:Sources [<!ENTITY marker "unused">]>'],
      [body,'utf16be','<!DOCTYPE w:document SYSTEM "'+external+'">'],
      [body,'utf8','<!DOCTYPE w:document [<!ENTITY local SYSTEM "'+external+'">]>','&local;'],
    ]) {
      const text = xml(part).replace(/^(<\?xml[^>]+\?>)/u,'$1'+declaration).replace(title,use??title);
      const entries = {...base,[part]:encode(text,encoding)};
      const bytes = Buffer.from(zipSync(entries));
      const expect = use ? /undefined entity/iu : {code:'docx-doctype',part};
      const published = observation.stages.filter(stage=>stage==='publish').length;
      for (const [operation,attempt] of [
        ['open',()=>open(copy,bytes)],
        ['compile',()=>compileDocxArchive(source.ast(),new Map(Object.entries(entries)))],
      ]) {
        assert.throws(()=>{
          try { attempt() }
          catch(error) {
            observation.rejected.push({operation,part,encoding,code:error.code,message:error.message});
            throw error;
          }
        },expect);
      }
      assert.equal(observation.stages.filter(stage=>stage==='publish').length,published);
      assert.deepEqual(source.serialize(),original);
      assert.equal(source.state().dirty,false);
    }
  } finally { source.close() }
}

function checkRoundTrip(encoding,target,externalImage) {
  const variant = join(folder,encoding+(externalImage?'-external':'-internal')+'.docx');
  const prefix = '<q:t xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xml:space="preserve">';
  const text = xml(body).replace('<w:t>'+title+'</w:t>',prefix+'  邻段 &amp;&lt;&gt;&quot;&apos;&#x1f600;&#13;A\r\nB\rC  </q:t>')
    .replace('<w:body>','<w:body>\n  <!-- 📘 <!DOCTYPE harmless> -->\n  ')
    .replace('r:embed="rId9"',externalImage?'r:link="rId9"':'r:embed="rId9"');
  const relations = xml(rels).replace('</Relationships>',hrefs+'</Relationships>')
    .replace('Target="media/image1.png"','Target="'+target+'"'+(externalImage?' TargetMode="External"':''));
  const before = {...base,[body]:encode(text,encoding),[rels]:encode(relations,encoding),
    [manifest]:encode(xml(manifest),encoding)};
  const bytes = Buffer.from(zipSync(before));
  fs.writeFileSync(variant,bytes);
  const evidence = {variant,encoding,target,externalImage,inputSha256:sha(bytes),steps:[]};
  const check = (session,stage,paragraph) => {
    const ast = session.ast();
    const preview = session.preview();
    assert.equal(preview.word.blocks[0].text,neighbor);
    assert.equal(session.read({scope:'paragraph',id:ast.word.blocks[0].id}).word.text,neighbor);
    const row = preview.word.blocks.find(item=>item.text===paragraph);
    assert.ok(row,stage);
    assert.equal(session.read({scope:'paragraph',id:row.id}).word.text,paragraph);
    const relationships = ast.container.relationshipSets.find(set=>set.sourcePart===body).relationships;
    const relation = id=>relationships.find(item=>item.id===id);
    for (const [id,uri] of Object.entries({...linked,relativeExternal:'../maps/custody%20registry.pdf#page=2',
      legacyExternal:'https://example.test/route%Q0'})) {
      assert.equal(relation(id).targetMode,'External');
      assert.equal(relation(id).target,uri);
      assert.equal(relation(id).resolvedTarget,uri);
      assert.equal(relation(id).fragment,uri.split('#')[1]);
    }
    const invalid = preview.wordPackage.invalidExternalUris.map(item=>item.id);
    // The DOCX package reader accepts internationalized paths and fragments.
    // Reject raw spaces and malformed escapes while preserving every target.
    assert.deepEqual(invalid,['legacyExternal','spaceLink']);
    assert.equal(relation('chineseLink').diagnostic, undefined);
    assert.equal(relation('encodedLink').diagnostic, undefined);
    assert.deepEqual(preview.wordPackage.missingTargets,[]);
    assert.equal(relation('rId9').target,target);
    assert.equal(relation('rId9').targetMode,externalImage?'External':'Internal');
    assert.equal(relation('rId9').resolvedTarget,externalImage?target:image+(target.includes('#')?'#top':''));
    const dependencies = session.read({scope:'package',dependencies:true,limit:100}).word.items;
    assert.equal(dependencies.length,8);
    for (const dependency of dependencies) {
      const isExternal = dependency.id!=='rId9'||externalImage;
      assert.equal(dependency.target,relation(dependency.id).target);
      assert.equal(dependency.external,isExternal);
      assert.equal(dependency.status,isExternal?'not-fetched':'embedded');
      assert.equal(dependency.path,isExternal?undefined:image);
      assert.equal(dependency.automaticRefresh,false);
    }
    if (stage==='reopen') evidence.dependencies = dependencies;
    const resources = externalImage?[]:[image];
    assert.deepEqual(Object.keys(preview.resources),resources);
    assert.deepEqual(session.read({scope:'resources'}).word.items.map(item=>item.path),resources);
    if (externalImage) assert.throws(()=>session.readPreviewResource(image),/preview resource was not found/u);
    else assert.deepEqual(session.readPreviewResource(image).bytes,Buffer.from(base[image]));
    assert.deepEqual(observation.accesses,[]);
    evidence.steps.push({stage,neighbor:preview.word.blocks[0].text,paragraph,resources,invalid});
    return row.id;
  };
  const session = open(variant,fs.readFileSync(variant));
  try {
    const paragraphId = check(session,'open',originalParagraph);
    assert.deepEqual(session.serialize(),bytes);
    const startOffset = originalParagraph.indexOf('42');
    const result = session.apply({kind:'word.editTextSelection',paragraphId,startOffset,endOffset:startOffset+2,expectedText:'42',text:'43'});
    assert.deepEqual(result.changedParts,[body]);
    check(session,'edit',edited);
    assert.equal(session.undo(),true);
    check(session,'undo',originalParagraph);
    assert.deepEqual(session.serialize(),bytes);
    assert.equal(session.redo(),true);
    check(session,'redo',edited);
    const saved = session.save();
    fs.writeFileSync(variant,saved);
    evidence.savedSha256 = sha(saved);
  } finally { session.close() }
  const disk = fs.readFileSync(variant);
  const after = unzipSync(disk);
  assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
  evidence.changedParts = Object.keys(before).filter(path=>!Buffer.from(before[path]).equals(after[path]));
  assert.deepEqual(evidence.changedParts,[body]);
  // Compare the whole edited part, including the source BOM, declaration,
  // namespace prefixes, entities, original line endings and relationship IDs.
  const expected = encode(text.replace(originalParagraph, edited), encoding);
  assert.deepEqual(Buffer.from(after[body]), expected, 'Unexpected lexical change in '+encoding);
  const cold = open(variant,disk);
  try {
    check(cold,'reopen',edited);
    assert.deepEqual(cold.save(),disk);
  } finally { cold.close() }
  observation.roundTrips.push(evidence);
}

test('DOCX SV-16 / PK-09 / PK-12: D065 XML isolation and exact URI retention',t=>{
  isolate(t);
  checkDtds();
  checkRoundTrip('utf8','media/image1.png',false);
  checkRoundTrip('utf8-bom','/word/media/image1.png#top',false);
  checkRoundTrip('utf16le',image,true);
  checkRoundTrip('utf16be',external,true);
  checkRoundTrip('utf16le-no-bom',image,true);
  checkRoundTrip('utf16be-no-bom',external,true);
  checkRoundTrip('utf8',remote,true);
  assert.deepEqual(observation.accesses,[]);
  fs.writeFileSync(join(output,'D065.json'),JSON.stringify(observation,null,2)+'\n');
});
