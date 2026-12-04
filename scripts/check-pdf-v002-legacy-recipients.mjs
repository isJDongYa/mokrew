import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image } from '@napi-rs/canvas';

const [sourceArgument, outputArgument, certificateArgument] = process.argv.slice(2);
assert.ok(sourceArgument && outputArgument && certificateArgument);
const source = resolve(sourceArgument);
const output = resolve(outputArgument);
const certificates = resolve(certificateArgument);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pdf/dist');
const load = path => import(pathToFileURL(join(runtime, path)).href);
const { create } = await load('format.js');
const { parsePdfDocumentModel } = await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const { loadCertificateProtectedPdf } = await load('engine/pdfRuntime/document/pdfDocumentAccess.js');
const python = process.env.MOKREW_PDF_PYTHON ?? 'python3';
const passphrase = 'synthetic-only-85';
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
const bytesOriginal = readFileSync(source);
const filename = basename(source, '.pdf');
const identity = name => ({ bundle: readFileSync(join(certificates, `${name}.p12`)), password: passphrase });
const engine = create({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, {});
const open = (id, bytes, recipient) => engine.open({ id, name: `${id}.pdf`, bytes,
    pdfRecipient: recipient ? identity(recipient) : undefined, history: [], cursor: 0, cleanCursor: 0 });
mkdirSync(output, { recursive: true });

const clearReference = `
import json, sys
from pyhanko.pdf_utils.crypt.pubkey import SimpleEnvelopeKeyDecrypter
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import copy_into_new_writer

with open(sys.argv[1], 'rb') as source:
    reader = PdfFileReader(source)
    credential = SimpleEnvelopeKeyDecrypter.load_pkcs12(sys.argv[2], b'synthetic-only-85')
    authentication = reader.decrypt_pubkey(credential)
    if authentication.status.name != 'FAILED':
        with open(sys.argv[3], 'wb') as target:
            copy_into_new_writer(reader).write(target)
    print(json.dumps({'status': authentication.status.name, 'permissions': authentication.permission_flags.value}))
`;

async function render(id, path) {
    const independent = join(output, `${id}-independently-authenticated.pdf`);
    const independentAccess = JSON.parse(execFileSync(python, ['-c', clearReference, path, join(certificates, 'alina.p12'), independent]));
    assert.equal(independentAccess.status, 'USER');
    const rasters = [];
    for (const page of [1, 2]) {
        const echo = Buffer.from((await engine.render(id, page, new AbortController().signal)).bytes);
        const poppler = execFileSync('pdftoppm', ['-r', '72', '-f', String(page), '-l', String(page), '-singlefile', '-png', independent]);
        assert.ok(echo.length > 1000 && poppler.length > 500);
        writeFileSync(join(output, `${id}-${page}-echo.png`), echo);
        writeFileSync(join(output, `${id}-${page}-poppler.png`), poppler);
        rasters.push({ echo: sha256(echo), poppler: sha256(poppler) });
    }
    return rasters;
}

try {
    await assert.rejects(open('wrong', bytesOriginal, 'unrelated'), { code: 'pdf-certificate-required' });
    await open('guest', bytesOriginal, 'bruno');
    const guest = await engine.project('guest', { view: 'security' });
    assert.equal(guest.access.authenticatedAs, 'user');
    assert.equal(guest.access.copy, false);
    assert.equal(guest.access.modify, false);
    assert.equal(guest.writable, undefined);
    assert.throws(() => engine.editable('guest'), /仅可预览/u);
    await open('before', bytesOriginal, 'alina');
    const owner = await engine.project('before', { view: 'security' });
    assert.deepEqual([owner.access.authenticatedAs, owner.access.method, owner.access.keyLengthBits, owner.legacyPageReorderOnly],
        ['owner', 'RC4', 128, true]);
    assert.throws(() => engine.apply('before', { kind: 'pdf.setMetadata', values: { Title: 'Outside the permitted edits' } }), /只允许移动页面/u);
    const originalLocked = parsePdfDocumentModel(bytesOriginal);
    const original = await loadCertificateProtectedPdf(bytesOriginal, identity('alina'));
    const encryption = originalLocked.resolve(originalLocked.trailer.entries.Encrypt);
    assert.equal(encryption.entries.SubFilter.value, 'adbe.pkcs7.s4');
    assert.equal(encryption.entries.Recipients.length, 2);
    assert.equal(encryption.entries.CF, undefined);
    const before = await render('before', source);
    assert.notEqual(before[0].echo, before[1].echo);
    assert.notEqual(before[0].poppler, before[1].poppler);

    engine.apply('before', { kind: 'pdf.movePage', pageNumber: 2, position: 1 });
    assert.equal(engine.undo('before'), true);
    assert.equal(engine.redo('before'), true);
    const saved = Buffer.from(await engine.serialize('before', false));
    assert.deepEqual(saved.subarray(0, bytesOriginal.length), bytesOriginal);
    const reopened = join(output, `${filename}-native-reopened.pdf`);
    writeFileSync(reopened, saved);
    const raw = parsePdfDocumentModel(saved);
    assert.deepEqual(raw.resolve(raw.trailer.entries.Encrypt), encryption);
    assert.equal(raw.xref.revisions.length, originalLocked.xref.revisions.length + 1);
    assert.deepEqual(raw.xref.sections[0].entries.size, 2);
    const model = await loadCertificateProtectedPdf(saved, identity('alina'));
    assert.equal(model.header.version, '1.7');
    assert.deepEqual(model.getPages().map(page => page.pageRef), original.getPages().map(page => page.pageRef).reverse());
    assert.equal(raw.security.fileIds[0], original.security.fileIds[0]);
    const reorderedGuest = await loadCertificateProtectedPdf(saved, identity('bruno'));
    assert.equal(reorderedGuest.security.decryption.authenticatedAs, 'user');
    await assert.rejects(open('wrong-reopened', saved, 'unrelated'), { code: 'pdf-certificate-required' });
    await open('after', saved, 'alina');
    const after = await render('after', reopened);
    assert.deepEqual(after, [...before].reverse());
    const treeLock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
    const results = [{ source, sourceSha256: sha256(bytesOriginal), reopened, reopenedSha256: sha256(saved),
        status: 'verified', version: '1.7', pages: 2, keys: ['EncryptionPublicKey.Recipients'],
        saveBehavior: 'page-tree-reorder-only', render: after }];
    writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({ summary: { treeLock }, results }, null, 2) + '\n');
} finally {
    await engine.release();
}
