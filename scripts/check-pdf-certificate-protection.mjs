import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createDecipheriv, createHash } from 'node:crypto';
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const root = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf');
const output = resolve(process.argv[3] ?? 'dist/test-results/pdf-certificate-proof');
const runtime = resolve(process.env.MOKREW_PDF_RUNTIME ?? 'dist/tree/node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load = file => import(pathToFileURL(join(runtime,file)).href);
const name = 'pdf-59-canal-print-range-and-paper.pdf';
const passphrase = 'synthetic-only-85';
const sample = (person,ext) => join(root,'certificate-85',person+'.'+ext);
const identity = (person,password=passphrase) => ({ bundle:readFileSync(sample(person,'p12')), password });
const witness = 'Native certificate protection witness';

test('PDF-E245 native PubSec AES-256 preserves the saved AST and scopes it to two CMS recipients', async () => {
  const { createPdf2DocumentSession } = await load('editing/pdfDocumentSession.js');
  const { protectPdfCertificates } = await load('document/pdfPublicKeyProtection.js');
  const { loadCertificateProtectedPdf, loadProtectedPdfForReading, summarizePdfAccess } = await load('document/pdfDocumentAccess.js');
  const { parsePdfDocumentModel } = await load('document/pdfDocumentModel.js');
  const { readPdfDocumentModel } = await load('pdfEngine.js');
  const fixture = readFileSync(join(root,name));
  const editor = createPdf2DocumentSession(name,fixture);
  editor.apply({ kind:'pdf.appendText', pageNumber:1, x:25, y:25, fontSize:11, text:witness });
  mkdirSync(output, { recursive:true });
  const plan = { method:'certificate', certificates:['alina','bruno'].map(person=>readFileSync(sample(person,'crt'))),
    permissions:['print','copy'], encryptMetadata:false };
  const bytes = await protectPdfCertificates(editor.serialize(),plan);
  const saved = join(output,'pdf-85-two-recipients-native.pdf');
  writeFileSync(saved,bytes);
  assert.equal(bytes.includes(Buffer.from(witness)), false);
  assert.deepEqual(readFileSync(join(root,name)),fixture);
  assert.throws(()=>loadProtectedPdfForReading(bytes),{code:'pdf-certificate-required'});
  await assert.rejects(loadCertificateProtectedPdf(bytes,identity('unrelated')),{code:'pdf-certificate-required'});
  await assert.rejects(loadCertificateProtectedPdf(bytes,identity('alina','wrong-test-password')),{code:'pdf-certificate-required'});
  const locked = parsePdfDocumentModel(bytes);
  assert.deepEqual([locked.security.version,locked.security.filter,locked.security.subFilter],[5,'Adobe.PubSec','adbe.pkcs7.s5']);
  assert.equal(locked.security.publicKeyHandler.recipientEnvelopes[0].recipientCount,2);
  const envelope = Buffer.from(locked.resolve(locked.trailer.entries.Encrypt).entries.CF.entries.DefaultCryptFilter.entries.Recipients[0],'latin1');
  const cms = join(output,'cms-recipients.der');
  writeFileSync(cms,envelope);
  const encryptedPage = locked.getPages()[0];
  const contents = locked.resolve(encryptedPage.dict.entries.Contents);
  assert.ok(Array.isArray(contents));
  const c = locked.resolve(contents.at(-1)).data;
  for (const person of ['alina','bruno']) {
    const reopened = await loadCertificateProtectedPdf(readFileSync(saved),identity(person));
    const access = summarizePdfAccess(reopened);
    assert.deepEqual([access.authenticatedAs,access.method,access.permissions,access.encryptMetadata], ['user','AESV3',['print','copy'],false]);
    const visual = await readPdfDocumentModel(saved,reopened);
    assert.equal(visual.pages.length,3);
    assert.ok(visual.pages[0].textItems.some(item=>item.text===witness));
    const testKey = join(output,person+'-test.key');
    try {
      const secret = execFileSync('openssl',['pkcs12','-in',sample(person,'p12'),'-nocerts','-noenc','-passin','pass:'+passphrase]);
      writeFileSync(testKey,secret,{ mode:0o600 });
      secret.fill(0);
      const seed = execFileSync('openssl',['cms','-decrypt','-binary','-inform','DER','-in',cms,'-recip',sample(person,'crt'),'-inkey',testKey]);
      assert.equal(seed.length,24);
      assert.equal(seed.readInt32BE(20),-3372);
      const key = createHash('sha256').update(seed.subarray(0,20)).update(envelope).update(Buffer.alloc(4,0xff)).digest();
      const decipher = createDecipheriv('aes-256-cbc',key,c.subarray(0,16));
      const clear = Buffer.concat([decipher.update(c.subarray(16)),decipher.final()]);
      assert.ok(clear.includes(Buffer.from(witness)),'independently decrypted PDF drawing command retains the original text');
      seed.fill(0);
      key.fill(0);
    } finally { rmSync(testKey,{force:true}) }
  }
});
