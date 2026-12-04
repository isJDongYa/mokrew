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
const expectedCsv = 'station,reading\r\nNorth,42\r\nPier,17\r\n';
const editedCsv = 'station,reading\r\nNorth,44\r\nPier,19\r\n';
const revisedDescription = 'Signal readings cross-checked with the receiving log';
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
const credentials = name => ({ bundle: readFileSync(join(certificates, name + '.p12')), password: passphrase });
const signal = new AbortController().signal;
const filename = basename(source, '.pdf');
assert.ok(filename);
mkdirSync(output, { recursive: true });

const independentSource = `
import json, sys
from pyhanko.pdf_utils.crypt.pubkey import SimpleEnvelopeKeyDecrypter
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import copy_into_new_writer

path, credential, visual_copy = sys.argv[1:]
with open(path, 'rb') as stream:
    model = PdfFileReader(stream)
    authentication = model.decrypt_pubkey(SimpleEnvelopeKeyDecrypter.load_pkcs12(credential, b'synthetic-only-85'))
    names = model.root['/Names']['/EmbeddedFiles']['/Names']
    spec = next(names[i + 1].get_object() for i in range(0, len(names), 2) if names[i] == 'signal-readings.csv')
    output = {'status': authentication.status.name, 'csv': spec['/EF']['/UF'].data.decode('utf-8'), 'description': spec['/Desc']}
    with open(visual_copy, 'wb') as target:
        copy_into_new_writer(model).write(target)
    print(json.dumps(output))
`;

function inspect(path, phase, csv, description) {
    const clear = join(output, `${phase}-independently-authenticated.pdf`);
    const evidence = JSON.parse(execFileSync(python, ['-c', independentSource, path, join(certificates, 'alina.p12'), clear]));
    assert.deepEqual(evidence, { status: 'USER', csv, description });
    const image = execFileSync('pdftoppm', ['-r', '72', '-singlefile', '-png', clear]);
    assert.ok(image.length > 5000);
    writeFileSync(join(output, `${phase}-poppler.png`), image);
    return sha256(image);
}

const driver = create({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, {});
const open = (id, bytes, recipient) => driver.open({ id, name: filename + '.pdf', bytes, pdfRecipient: recipient,
    history: [], cursor: 0, cleanCursor: 0 });
const original = readFileSync(source);
try {
    await assert.rejects(open('missing', original), { code: 'pdf-certificate-required' });
    await assert.rejects(open('wrong', original, credentials('unrelated')), { code: 'pdf-certificate-required' });
    const locked = parsePdfDocumentModel(original);
    assert.equal(locked.header.version, '1.7');
    const encryption = locked.resolve(locked.trailer.entries.Encrypt);
    const filters = encryption.entries.CF.entries;
    assert.deepEqual([encryption.entries.StmF.value, encryption.entries.StrF.value, encryption.entries.EFF.value,
        filters.DefEmbeddedFile.entries.AuthEvent.value], ['Identity', 'Identity', 'DefEmbeddedFile', 'EFOpen']);
    assert.ok(!original.includes(Buffer.from(expectedCsv)));
    await open('recipient', original, credentials('alina'));
    const access = await driver.project('recipient', { view: 'security' });
    assert.equal(access.writable, true);
    assert.equal(access.access.method, 'AESV2');
    const page = await driver.project('recipient', { page: 1 });
    const attachment = page.attachments.find(value => value.filename === 'signal-readings.csv');
    assert.equal(Buffer.from((await driver.asset('recipient', attachment.resourceId)).bytes).toString(), expectedCsv);
    const originalEcho = Buffer.from((await driver.render('recipient', 1, signal)).bytes);
    writeFileSync(join(output, 'original-echo.png'), originalEcho);
    const originalPoppler = inspect(source, 'original', expectedCsv, 'signal-readings.csv');

    driver.apply('recipient', { kind: 'pdf.updateAttachment', attachmentId: attachment.id, description: revisedDescription,
        dataBase64: Buffer.from(editedCsv).toString('base64') });
    const saved = Buffer.from(await driver.serialize('recipient', false));
    assert.deepEqual(saved.subarray(0, original.length), original);
    assert.ok(!saved.includes(Buffer.from(editedCsv)));
    assert.ok(saved.includes(Buffer.from(revisedDescription)));
    const reopened = join(output, filename + '-native-reopened.pdf');
    writeFileSync(reopened, saved);
    const after = await loadCertificateProtectedPdf(saved, credentials('alina'));
    assert.equal(after.header.version, '1.7');
    assert.deepEqual(after.resolve(after.trailer.entries.Encrypt), encryption);
    assert.equal(after.xref.revisions.length, locked.xref.revisions.length + 1);
    await assert.rejects(open('wrong-reopened', saved, credentials('unrelated')), { code: 'pdf-certificate-required' });
    await open('reopened', saved, credentials('alina'));
    const reopenedPage = await driver.project('reopened', { page: 1 });
    const updated = reopenedPage.attachments.find(value => value.filename === 'signal-readings.csv');
    assert.equal(updated.description, revisedDescription);
    assert.equal(Buffer.from((await driver.asset('reopened', updated.resourceId)).bytes).toString(), editedCsv);
    const reopenedEcho = Buffer.from((await driver.render('reopened', 1, signal)).bytes);
    writeFileSync(join(output, 'reopened-echo.png'), reopenedEcho);
    assert.deepEqual(reopenedEcho, originalEcho);
    const reopenedPoppler = inspect(reopened, 'reopened', editedCsv, revisedDescription);
    assert.equal(reopenedPoppler, originalPoppler);
    const treeLock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
    const results = [{ source, sourceSha256: sha256(original), reopened, reopenedSha256: sha256(saved),
        status: 'verified', version: '1.7', pages: 1, keys: ['CryptFilterPublicKeyMap.DefEmbeddedFile'],
        render: { echo: sha256(reopenedEcho), poppler: reopenedPoppler } }];
    writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({ summary: { treeLock }, results }, null, 2) + '\n');
} finally {
    await driver.release();
}
