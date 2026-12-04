import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const [referenceArgument, certificateArgument] = process.argv.slice(2);
assert.ok(referenceArgument && certificateArgument);
const proof = resolve(referenceArgument);
const bundle = readFileSync(join(resolve(certificateArgument), 'alina.p12'));
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime');
const load = path => import(pathToFileURL(join(runtime, path)).href);
const { parsePdfDocumentModel } = await load('document/pdfDocumentModel.js');
const { loadProtectedPdfForReading, loadCertificateProtectedPdf } = await load('document/pdfDocumentAccess.js');
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
const results = [];
for (const record of JSON.parse(readFileSync(join(proof, 'independent.json'), 'utf8'))) {
    const raw = readFileSync(record.file);
    const filename = basename(record.file, '.pdf');
    const model = parsePdfDocumentModel(raw);
    assert.equal(sha256(raw), record.sha256);
    assert.equal(model.header.version, record.version);
    let nativeDisposition;
    if (filename === 'attached-mac') {
        assert.equal(model.security.integrity.location, 'AttachedToSig');
        const [objectNumber, generationNumber] = model.security.integrity.signatureRef.split(':').map(Number);
        assert.equal(model.resolve({ kind: 'ref', objectNumber, generationNumber }).entries.Type.value, 'Sig');
        assert.throws(() => loadProtectedPdfForReading(raw, 'synthetic-v002-signed-mac-owner'), /无法验证/u);
        nativeDisposition = 'unsupported: verification of ISO/TS 32004 MAC attached to a signature';
    } else {
        const dictionary = model.resolve(model.trailer.entries.Encrypt).entries;
        const profile = {
            'attachment-only': ['adbe.pkcs7.s5', 'DefEmbeddedFile', 'attachments-only public-key crypt filter'],
            'certificate-mac': ['adbe.pkcs7.s5', 'DefaultCryptFilter', 'public-key encryption with ISO/TS 32004 MAC'],
            'legacy-recipients': ['adbe.pkcs7.s4', 'Encrypt', 'legacy public-key security handler with top-level recipients'],
        }[filename];
        assert.ok(profile);
        const [subfilter, recipientLocation, reason] = profile;
        assert.equal(dictionary.SubFilter.value, subfilter);
        assert.ok(model.security.publicKeyHandler.recipientEnvelopes.some(envelope =>
            envelope.location === recipientLocation && envelope.format === 'CMS EnvelopedData'));
        if (filename === 'certificate-mac') assert.equal(model.security.integrity.kdfSaltBytes, 32);
        await assert.rejects(loadCertificateProtectedPdf(raw, { bundle, password: 'synthetic-only-85' }), /收件人/u);
        nativeDisposition = `unsupported: ${reason}`;
    }
    const raster = execFileSync('pdftoppm', ['-r', '72', '-singlefile', '-png', record.independentCopy]);
    assert.ok(raster.length > 5000);
    writeFileSync(join(proof, `${filename}-independent-layout-poppler.png`), raster);
    results.push({ ...record, nativeDisposition, independentRasterSha256: sha256(raster) });
}
bundle.fill(0);
const treeLock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
writeFileSync(join(proof, 'native-boundaries.json'), JSON.stringify({ treeLock, results }, null, 2) + '\n');
