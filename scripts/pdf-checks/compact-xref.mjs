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
import { engine, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const revisions=bytes=>read(parse(bytes),{scope:'overview'}).syntax.revisionCount;
test('PDF-K-222 K230 Delimiter belongs to the trailer dictionary',()=>{
  const name='pdf-36-lexical-objects-and-extensions.pdf';
  const base=sample(name);
  const fixture=sep=>Buffer.from(base.toString('latin1').replace(/trailer\s+<</,'trailer'+sep+'<<'),'latin1');
  const positive=['','%comment\n','\f','\x00'];
  for(const sep of positive)assert.equal(revisions(fixture(sep)),1);
  for(const suffix of ['0','BAD'])assert.throws(()=>parse(fixture(suffix)),/xref/);
  save('lexical',{name,sha:sha(base),positive,rejected:['trailer0','trailerBAD']});
});
test('PDF-K-222 K230 Linearization is one revision until the next commit',()=>{
  const name='pdf-38-linearized-first-window-and-hints.pdf',base=sample(name);
  assert.equal(revisions(base),1);
  const raw=base.toString('latin1');
  // A forward /Prev with no matching linearization dictionary cannot fold versions.
  const missing=Buffer.from(raw.replace('/Linearized','/Disclaimed'),'latin1');
  const stale=Buffer.from(raw.replace('/L '+base.length,'/L '+(base.length-7)),'latin1');
  for(const copy of [missing,stale])assert.equal(revisions(copy),2);
  const s=open(name,base);
  assert.ok(s.apply({operation:'setMetadata',values:{Title:'Linearized then edited'}}).changed);
  const changed=Buffer.from(s.serialize());
  assert.ok(changed.subarray(0,base.length).equals(base));
  s.undo();assert.ok(Buffer.from(s.serialize()).equals(base));
  s.redo();assert.ok(Buffer.from(s.serialize()).equals(changed));
  const file=join(out,'twice.pdf');
  writeFileSync(file,changed);
  const reopened=readFileSync(file);
  assert.equal(revisions(reopened),2);
  const independent=JSON.parse(execFileSync(verifier,['-c',[
    'import pikepdf,pymupdf,sys,json',
    'with pikepdf.open(sys.argv[1],attempt_recovery=False) as f,pymupdf.open(sys.argv[1]) as doc:',
    ' print(json.dumps([str(f.docinfo.Title),len(f.pages),doc.version_count]))',
  ].join('\n'),file]));
  assert.deepEqual(independent,['Linearized then edited',3,2]);
  save('linearized',{name,original:sha(base),modified:sha(changed),independent,undo:true,redo:true,stale:2,missing:2});
});
