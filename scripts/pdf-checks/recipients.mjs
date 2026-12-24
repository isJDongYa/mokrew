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
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { installed } from '../document-check.mjs';
import { canvas } from './support/raster.mjs';
import { engine, fixtures, out, save, sha, verifier } from './support/runtime.mjs';
import {identity,recipientSource,checkRecipients} from './support/recipient-source.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { parsePdfDocumentModel: structure } = await engine('document/pdfDocumentModel');
const { loadCertificateProtectedPdf: authorized } = await engine('document/pdfDocumentAccess');
const filename = 'signal-readings.csv';
const before = {csv:'station,reading\r\nNorth,42\r\nPier,17\r\n',description:filename};
const required = { code: 'pdf-certificate-required' };
const reference = fileURLToPath(new URL('./support/recipient-copy.py', import.meta.url));

async function document(t, id, source) {
  const original = recipientSource(id,source), raw = structure(original);
  checkRecipients(raw,id);
  const driver = create({ context: async () => canvas }, files, processes);
  t.after(() => driver.release());
  const start = (key, data, recipient) => driver.open({ id:key, name:id + '.pdf', bytes:data,
    pdfRecipient: recipient && identity(recipient), history:[], cursor:0, cleanCursor:0 });
  await assert.rejects(start('wrong', original, 'unrelated'), required);
  await start('original', original, 'alina');
  const encryption = raw.resolve(raw.trailer.entries.Encrypt);
  const view = async (key, bytes, pages, details=before) => {
    const prefix = join(out, source+'-'+id + '-' + key);
    const input = prefix + '.pdf', independent = prefix + '-reference.pdf';
    files.writeFileSync(input, bytes);
    const logged = processes.execFileSync(verifier, [reference, input, independent, join(fixtures,'certificate-85'),id]);
    assert.deepEqual(JSON.parse(logged), {status:'USER', ...details});
    const images = [];
    for (let n=1; n<=pages; n++) {
      const image = Buffer.from((await driver.render(key,n,new AbortController().signal)).bytes);
      const external = processes.execFileSync('pdftoppm', ['-r','72','-f',String(n),'-l',String(n),'-singlefile','-png',independent]);
      assert.ok(image.length > 1000 && external.length > (pages===1 ? 5000 : 500));
      files.writeFileSync(prefix + '-' + n + '.png', image);
      files.writeFileSync(prefix + '-' + n + '-reference.png', external);
      images.push({ internal:sha(image), external:sha(external) });
    }
    return images;
  };
  async function edit(command, check) {
    assert.equal(driver.apply('original',command).changed,true);
    await check?.(true);
    assert.equal(driver.undo('original'),true);
    await check?.(false);
    assert.equal(driver.redo('original'),true);
    await check?.(true);
    const bytes = Buffer.from(await driver.serialize('original',false));
    assert.deepEqual(bytes.subarray(0,original.length),original);
    const path = join(out,source+'-'+id + '-saved.pdf');
    files.writeFileSync(path,bytes);
    const saved = files.readFileSync(path);
    const changed = structure(saved);
    checkRecipients(changed,id);
    assert.deepEqual(changed.resolve(changed.trailer.entries.Encrypt), encryption);
    assert.equal(changed.xref.revisions.length,raw.xref.revisions.length + 1);
    await assert.rejects(start('rejected',saved,'unrelated'),required);
    await start('reopened',saved,'alina');
    const model = await authorized(saved,identity('alina'));
    assert.equal(model.header.version,'1.7');
    return {saved,changed,model};
  }
  return {original,driver,start,encryption,raw,view,edit};
}

for(const source of ['registered','generated']) test(source+' · Editing a recipient-only attachment leaves page pixels and encryption policy intact', async t => {
  const {original,driver,start,encryption,raw,view,edit} = await document(t,'F203',source);
  await assert.rejects(start('missing',original),required);
  const e = encryption.entries;
  assert.equal(raw.header.version,'1.7');
  assert.deepEqual([e.StmF.value,e.StrF.value,e.EFF.value,e.CF.entries.DefEmbeddedFile.entries.AuthEvent.value],
    ['Identity','Identity','DefEmbeddedFile','EFOpen']);
  const access = await driver.project('original',{view:'security'});
  assert.equal(access.writable,true);
  assert.equal(access.access.method,'AESV2');
  const after = {csv:'station,reading\r\nNorth,44\r\nPier,19\r\n',description:'Signal readings cross-checked with the receiving log'};
  async function read(key,expect) {
    const page = await driver.project(key,{page:1});
    const found = page.attachments.find(value=>value.filename===filename);
    assert.equal(found.description,expect.description);
    assert.equal(Buffer.from((await driver.asset(key,found.resourceId)).bytes).toString(),expect.csv);
    return found.id;
  }
  assert.ok(!original.includes(Buffer.from(before.csv)));
  const attachmentId = await read('original',before);
  const initial = await view('original',original,1);
  const {saved} = await edit({operation:'updateAttachment',attachmentId,description:after.description,
    dataBase64:Buffer.from(after.csv).toString('base64')}, changed=>read('original',changed?after:before));
  assert.ok(!saved.includes(Buffer.from(after.csv)));
  assert.ok(saved.includes(Buffer.from(after.description)));
  await read('reopened',after);
  const images = await view('reopened',saved,1,after);
  assert.deepEqual(images,initial);
  save(source+'-F203',{source:sha(original),saved:sha(saved),images});
});

for(const source of ['registered','generated']) test(source+' · A page reorder keeps both recipients, permissions, page references and file identity', async t => {
  const {original,driver,start,encryption,view,edit} = await document(t,'F204',source);
  await start('guest',original,'bruno');
  const guest = await driver.project('guest',{view:'security'});
  assert.deepEqual([guest.access.authenticatedAs,guest.access.copy,guest.access.modify,guest.writable],['user',false,false,undefined]);
  assert.throws(()=>driver.editable('guest'),/仅可预览/u);
  const owner = await driver.project('original',{view:'security'});
  assert.deepEqual([owner.access.authenticatedAs,owner.access.method,owner.access.keyLengthBits,owner.legacyPageReorderOnly],
    ['owner','RC4',128,true]);
  assert.throws(()=>driver.apply('original',{operation:'setMetadata',values:{Title:'Outside the permitted edits'}}),/只允许移动页面/u);
  assert.equal(encryption.entries.SubFilter.value,'adbe.pkcs7.s4');
  assert.equal(encryption.entries.Recipients.length,2);
  assert.equal(encryption.entries.CF,undefined);
  const initial = await authorized(original,identity('alina'));
  const images = await view('original',original,2);
  for(const renderer of ['internal','external'])assert.notEqual(images[0][renderer],images[1][renderer]);
  const {saved,changed,model} = await edit({operation:'movePage',pageNumber:2,position:1});
  assert.equal(changed.xref.sections[0].entries.size,2);
  assert.deepEqual(model.getPages().map(page=>page.pageRef),initial.getPages().map(page=>page.pageRef).reverse());
  assert.equal(changed.security.fileIds[0],initial.security.fileIds[0]);
  assert.equal((await authorized(saved,identity('bruno'))).security.decryption.authenticatedAs,'user');
  const reopened = await view('reopened',saved,2);
  assert.deepEqual(reopened,[...images].reverse());
  save(source+'-F204',{source:sha(original),saved:sha(saved),images,reopened});
});
