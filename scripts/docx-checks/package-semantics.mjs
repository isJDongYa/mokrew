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
const checkFiles = documentCheck('docx', 'package-semantics');
// PK-19. Compare both compilers against the same imported resource snapshot.
// This decoder is independent of the DOCX XML AST and its writer.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { SaxesParser } from 'saxes';
const { createDocxDocumentSession: open, inspectDocxContainer } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compileDocxArchive } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');

const root = checkFiles.root;
const input = join(root, '__echoink_document_fixtures__', 'docx');
const output = checkFiles.output;
mkdirSync(output, {recursive:true});
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const marker = 'Archive integrity PK-19.';
const command = { kind:'word.insertParagraph', text:marker };
const results = [], failures = [];
const tree = buildId();

function xmlDigest(bytes) {
  const encoding = bytes[0] === 0xfe || bytes[0] === 0 ? 'utf-16be'
    : bytes[0] === 0xff || bytes[1] === 0 ? 'utf-16le' : 'utf-8';
  const parser = new SaxesParser({xmlns:true});
  const digest = createHash('sha256');
  const record = (...fields) => digest.update(JSON.stringify(fields) + '\n');
  // Compare declarations in their scope, qualified and expanded names, and
  // exact attribute/text strings (including decimal precision). Do not trim
  // unknown markup or reorder siblings. Attribute order is insignificant.
  parser.on('opentag', node => record('+',node.name,node.uri,
    Object.values(node.attributes).map(a=>[a.name,a.uri,a.value]).sort(([a],[b])=>a<b?-1:a>b?1:0)));
  parser.on('closetag', node => record('-',node.name));
  for (const event of ['text','comment','cdata','processinginstruction','doctype']) parser.on(event,value=>record(event,value));
  parser.write(new TextDecoder(encoding,{fatal:true}).decode(bytes)).close();
  return digest.digest('hex');
}
function compare(name, original, ast, bytes, mode) {
  const archive = readOoxmlArchive(bytes), changed = [];
  const parts = new Map(ast.xmlParts.map(p=>[p.path,p]));
  assert.deepEqual([...archive.keys()].sort(),[...original.keys()].sort(),mode + ' inventory');
  const unchanged = createHash('sha256');
  for (const [path, before] of original) {
    if (path === ast.mainPart.path) continue;
    const after = archive.get(path);
    if (Buffer.from(before).equals(after)) {
      unchanged.update(JSON.stringify([path, hash(before)]));
      continue;
    }
    assert.equal(mode,'full',mode+' touched '+path);
    assert.ok(parts.has(path), 'Opaque resource changed: ' + path);
    const semantic = xmlDigest(before);
    assert.equal(xmlDigest(after),semantic,'Non-body XML semantics changed: ' + path);
    changed.push({path,before:hash(before),after:hash(after),semantic});
  }
  const cold = open(name,bytes);
  try {
    const projection = word => word.blocks.map(block=>[block.type,block.text]);
    assert.deepEqual(projection(cold.ast().word),projection(ast.word),mode + ' projection');
    assert.deepEqual(cold.ast().container.relationshipSets,ast.container.relationshipSets,mode + ' relationships');
    assert.ok(cold.ast().word.blocks.some(p=>p.text===marker));
  } finally { cold.close(); }
  return {bytes:bytes.length,hash:hash(bytes),same:archive.size-1-changed.length,unchangedDigest:unchanged.digest('hex'),changed};
}
for (const name of readdirSync(input).filter(n=>/\.do[tc][xm]$/iu.test(n) && !n.startsWith('~$')).sort()) {
  const bytes = readFileSync(join(input,name));
  const row = {name,source:hash(bytes)};
  results.push(row);
  if (process.env.MOKREW_DOCX_TRACE_FIXTURES) console.log('opening',name);
  let session;
  try {
    const kind = inspectDocxContainer(bytes).kind;
    if (kind !== 'ooxml') {
      assert.ok(['legacy-word','encrypted'].includes(kind));
      row.status = kind;
      continue;
    }
    if (['docx-103-truncated-package-directory.docx','docx-41-invalid-document-crc.docx'].includes(name)) {
      assert.throws(()=>open(name,bytes),/ZIP (central directory|checksum)/u);
      row.status='invalid-rejected';
      continue;
    }
    session = open(name,bytes);
    const before = session.ast();
    const metadata=before.container.propertyParts.core;
    if(metadata) {
      const issues=before.container.coreDiagnostics ?? [];
      row.core={path:metadata,digest:hash(session.readPart(metadata)),issues};
      if(name==='docx-36-north-weir-package-ledger.docx') assert.deepEqual(issues.map(v=>[v.code,v.name]),[['unknown-core-property','other:title']]);
    }
    if (before.container.signatureInspection.signatures.length || before.word.settings?.documentProtection?.enforcement
      || ['docx-65-protected-mail-merge.docx','docx-76-protected-inspection-form.docx','mokrew-docx-visual-protected-equation-20261211-01.docx'].includes(name)) {
      assert.throws(()=>session.apply(command), /signed|protect|受保护|保护|只读/iu);
      assert.ok(session.ast()===before);
      assert.ok(bytes.equals(session.serialize()));
      row.status='write-blocked';
      continue;
    }
    const original = readOoxmlArchive(bytes);
    assert.equal(session.apply(command).changed,true);
    const after = session.ast();
    assert.ok(session.undo());
    assert.ok(session.ast()===before);
    assert.ok(session.redo());
    assert.ok(session.ast()===after);
    const full = compileDocxArchive(after,original,'full');
    const incremental = session.save();
    session.close();
    session=undefined;
    row.main=after.mainPart.path;
    row.incremental=compare(name,original,after,incremental,'incremental');
    row.full=compare(name,original,after,full,'full');
    row.status=row.full.changed.length?'equivalent-xml':'unchanged-outside-main';
  } catch (error) {
    row.status='failed';
    row.error=error.message.slice(0,360);
    failures.push([name,row.error]);
  } finally {session?.close()}
}
const counts={};
for(const row of results) counts[row.status]=(counts[row.status]??0)+1;
writeFileSync(join(output,'non-body-semantics.json'),JSON.stringify({tree,command,counts,results},null,2));
console.log('PK-19',results.length,counts);
if(failures.length)console.error(failures.slice(0,10));
assert.ok(results.length && counts['equivalent-xml'] && !failures.length,'Non-body semantic comparison failed');
