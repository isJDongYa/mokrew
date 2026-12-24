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
import * as processes from 'node:child_process';
import * as files from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { installed } from '../document-check.mjs';
import { canvas } from './support/raster.mjs';
import { engine, fixtures, out, save, sha, verifier } from './support/runtime.mjs';
import {identity,recipientSource,checkRecipients} from './support/recipient-source.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { parsePdfDocumentModel: structure } = await engine('document/pdfDocumentModel');
const { loadCertificateProtectedPdf, loadProtectedPdfForReading } = await engine('document/pdfDocumentAccess');
const { inspectPdfSignatures } = await engine('document/pdfSignatureInspection');
const password = 'synthetic-v002-signed-mac-owner';
const title = 'Receiving log checked after certificate unlock';

for (const id of ['F190','F191']) for(const source of ['registered','generated']) test(source+' · '+id + ' checks integrity on opening and saving an authenticated PDF', async t => {
  const driver = create({context:async()=>canvas},files,processes);
  t.after(()=>driver.release());
  const attached = id==='F190';
  const load = bytes => attached ? loadProtectedPdfForReading(bytes,password) : loadCertificateProtectedPdf(bytes,identity('alina'));
  const credentials = attached ? {password} : {pdfRecipient:identity('alina')};
  const open = (key,bytes,options=credentials) => driver.open({id:key,name:id+'.pdf',bytes,...options,history:[],cursor:0,cleanCursor:0});
  const bytes = recipientSource(id,source);
  checkRecipients(structure(bytes),id);
  const original = await load(bytes);
  assert.equal(original.header.version,'2.0');
  assert.equal(original.security.integrity.status,'validated');
  assert.equal(original.security.integrity.location,attached?'AttachedToSig':'Standalone');
  const corrupt = Buffer.from(bytes);
  const comment = corrupt.indexOf(0x0a)+1;
  assert.ok(comment>8 && corrupt[comment]===0x25 && corrupt[comment+1]>=0x80);
  corrupt[comment+1]^=1;
  await assert.rejects(open('corrupt',corrupt),/integrity MAC/u);
  if(!attached)await assert.rejects(open('other',bytes,{pdfRecipient:identity('unrelated')}),{code:'pdf-certificate-required'});
  await open('original',bytes);
  const access = await driver.project('original',{view:'security'});
  async function render(key,data,expected='') {
    const prefix = join(out,source+'-'+id+'-'+key);
    const pdf = prefix+'.pdf', copy = prefix+'-reference.pdf';
    files.writeFileSync(pdf,data);
    const image = Buffer.from((await driver.render(key,1,new AbortController().signal)).bytes);
    files.writeFileSync(prefix+'.png',image);
    const helper = fileURLToPath(new URL('./support/recipient-copy.py',import.meta.url));
    processes.execFileSync(verifier,[helper,pdf,copy,join(fixtures,'certificate-85'),id,expected]);
    const reference = processes.execFileSync('pdftoppm',['-r','72','-singlefile','-png',copy]);
    assert.ok(reference.length>5000);
    files.writeFileSync(prefix+'-reference.png',reference);
    return {internal:sha(image),external:sha(reference)};
  }
  const images = await render('original',bytes);
  if(attached) {
    assert.ok(!access.writable);
    assert.throws(()=>driver.editable('original'),/仅可预览/u);
    const signatures = await inspectPdfSignatures(original,{trustAnchors:[]});
    assert.ok(signatures.entries.some(s=>s.integrity==='valid' && s.attachedToCurrentField));
    const [,begin,end] = original.resolve(original.trailer.entries.AuthCode.entries.SigObjRef).entries.ByteRange;
    assert.ok(end>begin);
  } else {
    assert.equal(access.writable,true);
    assert.equal(driver.apply('original',{operation:'setMetadata',values:{Title:title}}).changed,true);
    assert.equal(driver.undo('original'),true);
    assert.equal(driver.redo('original'),true);
  }
  const destination = join(out,source+'-'+id+'-saved.pdf');
  files.writeFileSync(destination,await driver.serialize('original',attached));
  const saved = files.readFileSync(destination);
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const model = await load(saved);
  checkRecipients(structure(saved),id);
  assert.equal(model.security.integrity.status,'validated');
  assert.equal(model.security.integrity.location,original.security.integrity.location);
  if(attached)assert.equal(saved.length,bytes.length);
  else {
    assert.ok(saved.length>bytes.length && !saved.includes(Buffer.from(title)));
    assert.deepEqual(structure(saved).trailer.entries.Encrypt,structure(bytes).trailer.entries.Encrypt);
    assert.notDeepEqual(model.security.integrity.byteRange,original.security.integrity.byteRange);
  }
  await open('reopened',saved);
  assert.deepEqual(await render('reopened',saved,attached?'':title),images);
  save(source+'-'+id,{source:sha(bytes),saved:sha(saved),images,location:model.security.integrity.location});
});
