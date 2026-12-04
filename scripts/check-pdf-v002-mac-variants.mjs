import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image } from '@napi-rs/canvas';

const [fixtures, output, certificates] = process.argv.slice(2).map(path => resolve(path));
assert.ok(fixtures && output && certificates, 'Provide fixtures, output, and the synthetic certificate directory.');
mkdirSync(output, { recursive: true });
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const pdf = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist');
const load = path => import(pathToFileURL(join(pdf, path)));
const { create } = await load('format.js');
const { parsePdfDocumentModel } = await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const { loadCertificateProtectedPdf, loadProtectedPdfForReading } = await load('engine/pdfRuntime/document/pdfDocumentAccess.js');
const { inspectPdfSignatures } = await load('engine/pdfRuntime/document/pdfSignatureInspection.js');
const driver = create({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, {});
const sha256 = buffer => createHash('sha256').update(buffer).digest('hex');
const certificate = name => ({ bundle: readFileSync(join(certificates, `${name}.p12`)), password: 'synthetic-only-85' });
const password = 'synthetic-v002-signed-mac-owner';
const revisedTitle = 'Receiving log checked after certificate unlock';
const independentReader = `
from pathlib import Path
import sys
from pyhanko.pdf_utils.crypt.pubkey import SimpleEnvelopeKeyDecrypter
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import copy_into_new_writer
from pyhanko.sign.general import load_cert_from_pemder
from pyhanko.sign.validation import validate_pdf_signature
from pyhanko_certvalidator import ValidationContext

pdf, output, credentials, profile, revised_title = sys.argv[1:]
certs = Path(credentials)
with open(pdf, 'rb') as stream:
    reader = PdfFileReader(stream)
    if profile == 'attached-mac':
        auth = reader.decrypt('synthetic-v002-signed-mac-owner')
        status = validate_pdf_signature(reader.embedded_signatures[0], signer_validation_context=ValidationContext(
            trust_roots=[load_cert_from_pemder(certs / 'alina.crt')]))
        assert status.intact and status.valid and status.trusted
    else:
        auth = reader.decrypt_pubkey(SimpleEnvelopeKeyDecrypter.load_pkcs12(certs / 'alina.p12', b'synthetic-only-85'))
    assert auth.mac_status.name == 'SUCCESSFUL', auth
    if revised_title:
        assert reader.trailer['/Info']['/Title'] == revised_title, reader.trailer['/Info']
    with open(output, 'wb') as target:
        copy_into_new_writer(reader, {'stream_xrefs': False}).write(target)
`;

function independentRaster(source, stem, profile, title = '') {
  const decrypted = join(output, `${stem}-independent.pdf`);
  execFileSync(process.env.MOKREW_PDF_PYTHON ?? 'python3', ['-c', independentReader, source, decrypted, certificates, profile, title]);
  const png = execFileSync(process.env.MOKREW_PDFTOPPM ?? 'pdftoppm', ['-r', '72', '-singlefile', '-png', decrypted]);
  assert.ok(png.length > 5000);
  writeFileSync(join(output, `${stem}-poppler.png`), png);
  return sha256(png);
}

function corruptCoveredBytes(buffer) {
  const altered = Buffer.from(buffer);
  const comment = altered.indexOf(0x0a) + 1;
  const offset = comment + 1;
  assert.ok(comment > 8 && altered[comment] === 0x25 && altered[offset] >= 0x80, 'Locate a covered header comment byte.');
  altered[offset] ^= 1;
  return altered;
}

const results = [];
try {
  for (const profile of ['certificate-mac', 'attached-mac']) {
    const attached = profile === 'attached-mac';
    const source = join(fixtures, `${profile}.pdf`);
    const bytes = readFileSync(source);
    const auth = () => attached ? { password } : { pdfRecipient: certificate('alina') };
    const loadAuthorized = input => attached ? loadProtectedPdfForReading(input, password)
      : loadCertificateProtectedPdf(input, certificate('alina'));
    const open = (id, bytes, auth) => driver.open({ id, name: `${profile}.pdf`, bytes, ...auth, history: [], cleanCursor: 0, cursor: 0 });
    const original = await loadAuthorized(bytes);
    assert.equal(original.header.version, '2.0');
    assert.equal(original.security.integrity.status, 'validated');
    assert.equal(original.security.integrity.location, attached ? 'AttachedToSig' : 'Standalone');
    await assert.rejects(open(`${profile}-tamper`, corruptCoveredBytes(bytes), auth()), /integrity MAC/u);
    if (!attached) await assert.rejects(open(`${profile}-wrong`, bytes, { pdfRecipient: certificate('unrelated') }), { code: 'pdf-certificate-required' });
    await open(profile, bytes, auth());
    const access = await driver.project(profile, { view:'security' });
    const originalPng = Buffer.from((await driver.render(profile, 1, new AbortController().signal)).bytes);
    writeFileSync(join(output, `${profile}-original-echo.png`), originalPng);
    if (attached) {
      assert.ok(!access.writable);
      assert.throws(() => driver.editable(profile), /仅可预览/u);
      const signatures = await inspectPdfSignatures(original, { trustAnchors: [] });
      assert.ok(signatures.entries.some(signature => signature.integrity === 'valid' && signature.attachedToCurrentField));
      const [, begin, end] = original.resolve(original.trailer.entries.AuthCode.entries.SigObjRef).entries.ByteRange;
      assert.ok(end > begin);
    } else {
      assert.equal(access.writable, true);
      driver.apply(profile, { kind:'pdf.setMetadata', values:{ Title:revisedTitle } });
    }
    const saved = Buffer.from(await driver.serialize(profile, attached));
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    if (attached) assert.equal(saved.length, bytes.length);
    else {
      assert.ok(saved.length > bytes.length);
      assert.ok(!saved.includes(Buffer.from(revisedTitle)));
    }
    const reopened = join(output, `${profile}-native-reopened.pdf`);
    writeFileSync(reopened, saved);
    const reloaded = await loadAuthorized(saved);
    assert.equal(reloaded.security.integrity.status, 'validated');
    assert.equal(reloaded.security.integrity.location, original.security.integrity.location);
    if (!attached) {
      assert.deepEqual(parsePdfDocumentModel(saved).trailer.entries.Encrypt, parsePdfDocumentModel(bytes).trailer.entries.Encrypt);
      assert.notDeepEqual(reloaded.security.integrity.byteRange, original.security.integrity.byteRange);
    }
    await open(`${profile}-reopened`, saved, auth());
    const reopenedPng = Buffer.from((await driver.render(`${profile}-reopened`, 1, new AbortController().signal)).bytes);
    assert.deepEqual(reopenedPng, originalPng);
    writeFileSync(join(output, `${profile}-reopened-echo.png`), reopenedPng);
    const poppler = independentRaster(source, `${profile}-original`, profile);
    assert.equal(independentRaster(reopened, `${profile}-reopened`, profile, attached ? '' : revisedTitle), poppler);
    results.push({ source, sourceSha256:sha256(bytes), reopened, reopenedSha256:sha256(saved), version:'2.0', pages:1, status:'verified',
      save:attached ? 'native read-only Save As' : 'protected incremental AST edit',
      key:attached ? 'AuthCode.SigObjRef' : 'EncryptionPublicKey.KDFSalt', rasters:{ echo:sha256(reopenedPng), poppler } });
  }
} finally { await driver.release(); }

const treeLock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({ summary:{ treeLock }, results }, null, 2) + '\n');
console.log('Verified certificate standalone MAC resealing and signature-attached MAC preservation after native reopening.');
