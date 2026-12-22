import { fixtureFiles } from './document-service-fixture.mjs';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync,
    unlinkSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { deflateSync, inflateSync } from 'node:zlib';
import { createCanvas, DOMMatrix, Image } from '@napi-rs/canvas';

const [outputArgument, fixtureArgument] = process.argv.slice(2);
assert.ok(outputArgument, 'Provide an output directory for the historical xref compatibility evidence.');
const output = resolve(outputArgument);
const fixtureRoot = fixtureArgument ? resolve(fixtureArgument) : output;
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packages = join(tree, 'node_modules/@mokrew');
const runtime = join(packages, 'growth.document.pdf/dist');
const load = file => import(pathToFileURL(join(runtime, file)).href);
const { create } = await load('format.js');
const { parsePdfDocumentModel } = await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const { PdfExternalXrefRequired } = await load('engine/pdfRuntime/document/pdfXref.js');
const { parsePdfIndirectObjectAt } = await load('engine/pdfRuntime/syntax/objectParser/pdfObjectParser.js');
const installed = (pkg, file) => import(pathToFileURL(join(packages, pkg, 'dist', file)).href);
const { Documents } = await installed('growth.documents', 'documents.js');
const { Store } = await installed('storage', 'index.js');
const { files } = await installed('sand.file', 'files.js');
const qpdf = process.env.MOKREW_QPDF ?? join(packages, 'sand.process/qpdf/bin/qpdf');
const columns = 7;
const hash = bytes => createHash('sha256').update(bytes).digest('hex');

function fixtures(version, { file = '(offset-table.bin)', filter = '/FlateDecode', catalogVersion = '', inline = '' } = {}) {
    const prefix = [`%PDF-${version}\n%\xE2\xE3\xCF\xD3\n`];
    const content = 'q .12 .29 .46 rg 0 0 220 100 re f .86 .93 .95 rg 22 41 176 16 re f Q';
    const objects = [
        `<< /Type /Catalog /Pages 2 0 R ${catalogVersion} >>`,
        '<< /Type /Pages /Count 1 /Kids [3 0 R] >>',
        '<< /Type /Page /Parent 2 0 R /Contents 4 0 R /MediaBox [0 0 220 100] /Resources <<>> >>',
        `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
    ];
    const offsets = [0];
    let offset = prefix[0].length;
    for (const [index, value] of objects.entries()) {
        const object = `${index + 1} 0 obj\n${value}\nendobj\n`;
        offsets.push(offset);
        prefix.push(object);
        offset += object.length;
    }
    offsets.push(offset);
    const rows = offsets.map((position, index) => {
        const row = Buffer.alloc(columns);
        row[0] = index === 0 ? 0 : 1;
        row.writeUInt32BE(position, 1);
        row.writeUInt16BE(index === 0 ? 65535 : 0, 5);
        return row;
    });
    const filtered = deflateSync(Buffer.concat(rows.map((row, index) =>
        Buffer.from([2, ...Array.from(row, (value, column) => (value - (rows[index - 1]?.[column] ?? 0)) & 255)]))));
    const dictionary = `${objects.length + 1} 0 obj\n<< /Type /XRef /Size ${offsets.length} /Root 1 0 R /W [1 4 2]`;
    const params = `<< /Predictor 12 /Columns ${columns} >>`;
    const end = `\nendstream\nendobj\nstartxref\n${offset}\n%%EOF\n`;
    const bytes = Buffer.from(prefix.join(''), 'latin1');
    const external = Buffer.concat([bytes, Buffer.from(`${dictionary} /Length ${inline.length} /F ${file} ` +
        `/FFilter ${filter} /FDecodeParms ${params} >>\nstream\n${inline}${end}`, 'latin1')]);
    const normalized = supplied => Buffer.concat([bytes, Buffer.from(`${dictionary} /Length ${supplied.length} ` +
        `/Filter /FlateDecode /DecodeParms ${params} >>\nstream\n`, 'latin1'), supplied, Buffer.from(end, 'latin1')]);
    return { external, filtered, normalized, offset, offsets };
}

function inspectArchive({ external, offset, offsets }, supplied) {
    const object = parsePdfIndirectObjectAt(external, offset).value;
    const { F, FFilter, FDecodeParms } = object.dict.entries;
    assert.equal(object.data.length, 0);
    assert.equal(F, 'offset-table.bin');
    assert.equal(FFilter.value, 'FlateDecode');
    assert.deepEqual(FDecodeParms.entries, { Predictor: 12, Columns: columns });
    // The verifier is passed the one member explicitly. It does not open filenames in PDF objects.
    const predicted = inflateSync(supplied, { maxOutputLength: offsets.length * (columns + 1) });
    const prior = Buffer.alloc(columns);
    for (const [index, expectedOffset] of offsets.entries()) {
        const row = predicted.subarray(index * (columns + 1), (index + 1) * (columns + 1));
        assert.equal(row[0], 2);
        for (let column = 0; column < columns; column++) prior[column] += row[column + 1];
        assert.equal(prior[0], index ? 1 : 0);
        assert.equal(prior.readUInt32BE(1), expectedOffset);
        assert.equal(prior.readUInt16BE(5), index ? 0 : 65535);
    }
}

async function checkBackend(grant) {
    const workspace = realpathSync(mkdtempSync(join(output, '.xref-session-')));
    const source = join(workspace, 'historical.pdf');
    const sidecar = join(workspace, grant.externalXrefFiles[0].name);
    const backup = readFileSync(grant.externalXrefFiles[0].path);
    copyFileSync(grant.source, source);
    writeFileSync(sidecar, backup);
    const reads = [];
    const filesystem = { ...files, readFileSync(path, ...args) {
        reads.push(path);
        return readFileSync(path, ...args);
    } };
    const context = { session: { id: 'workbench' }, signal: new AbortController().signal };
    const toolkit = { path: (_context, path) => realpathSync(path), register() {} };
    const start = () => {
        const store = new Store(join(workspace, 'store'));
        const driver = create({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, files, {});
        const documents = new Documents(store, {}, toolkit, fixtureFiles(filesystem), {}, () => driver, () => context);
        documents.recover();
        return { store, driver, documents };
    };
    async function stop(app) {
        await app.documents.close();
        await app.driver.release();
        app.store.close();
    }
    let app = start();
    try {
        await assert.rejects(app.documents.open({ path: source }, context), PdfExternalXrefRequired);
        assert.ok(!reads.includes(sidecar), 'Adjacent companion must remain unread until explicitly authorized');
        const entry = await app.documents.open({ path: source, pdfExternalXrefPaths: [sidecar] }, context);
        assert.ok(!('pdfXrefCompanions' in entry), 'Persisted filesystem details must stay internal');
        await app.documents.mode(entry.id, true);
        await app.documents.command(entry.id, { command: { kind: 'pdf.setMetadata', values: { Title: 'Recovered companion' } } });
        const before = await app.driver.render(entry.id, 1, context.signal);
        await app.documents.save(entry.id);
        mkdirSync(join(workspace, 'other'));
        await assert.rejects(app.documents.save(entry.id, join(workspace, 'other', 'outside.pdf')), /交叉引用/u);
        await assert.rejects(app.documents.download(entry.id), /交叉引用/u);
        await stop(app);
        app = undefined;
        unlinkSync(sidecar);
        app = start();
        reads.length = 0;
        assert.equal((await app.documents.open({ path: source }, context)).id, entry.id);
        assert.deepEqual((await app.driver.render(entry.id, 1, context.signal)).bytes, before.bytes);
        assert.ok(!reads.includes(sidecar), 'Restart must recover the pinned snapshot');
        await assert.rejects(app.documents.save(entry.id), /交叉引用/u);
        writeFileSync(sidecar, Buffer.alloc(backup.length));
        await assert.rejects(app.documents.save(entry.id), /交叉引用/u);
        writeFileSync(sidecar, backup);
        await app.documents.save(entry.id, join(workspace, 'adjacent-copy.pdf'));
        await app.documents.discard(entry.id);
        assert.ok(!readdirSync(app.store.paths.documents).some(name => name.startsWith('xref-')));
    } finally {
        if (app) await stop(app);
        rmSync(workspace, { recursive: true, force: true });
    }
}

mkdirSync(output, { recursive: true });
const engine = create({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, {});
const open = (id, bytes, pdfExternalXrefFiles) => engine.open({
    id, name: `${id}.pdf`, bytes, history: [], cursor: 0, cleanCursor: 0, pdfExternalXrefFiles,
});
const results = [];
const roundtrips = [];
const grants = [];
try {
    for (const version of ['1.5', '1.6', '1.7']) {
        const folder = join(output, `pdf-${version}`);
        mkdirSync(folder, { recursive: true });
        const sample = fixtures(version);
        const originalFolder = join(fixtureRoot, `pdf-${version}`);
        const source = join(originalFolder, 'reference-external.pdf');
        const archiveMember = join(originalFolder, 'offset-table.bin');
        const normalized = join(folder, 'normalized.pdf');
        const reopened = join(folder, 'normalized-native-reopened.pdf');
        const externalReopened = join(folder, 'reference-external-native-reopened.pdf');
        if (fixtureArgument) {
            assert.deepEqual(readFileSync(source), sample.external);
            assert.deepEqual(readFileSync(archiveMember), sample.filtered);
        } else {
            writeFileSync(source, sample.external);
            writeFileSync(archiveMember, sample.filtered);
        }
        const supplied = readFileSync(archiveMember);
        inspectArchive(sample, supplied);
        assert.throws(() => parsePdfDocumentModel(sample.external), PdfExternalXrefRequired);
        await assert.rejects(open(`external-${version}`, sample.external), PdfExternalXrefRequired);
        assert.throws(() => parsePdfDocumentModel(sample.external, {
            externalXrefFiles: new Map([['Offset-Table.bin', supplied]]),
        }), PdfExternalXrefRequired);
        const grant = { externalXrefFiles: new Map([['offset-table.bin', supplied]]) };
        const noLookup = { externalXrefFiles: { get: () => assert.fail('The companion lookup must not run') } };
        for (const file of ['(../offset-table.bin)', '(/offset-table.bin)', '(file:offset-table.bin)',
            '(https://example.invalid/offset-table.bin)', '<< /FS /URL /F (offset-table.bin) >>', '4 0 R']) {
            assert.throws(() => parsePdfDocumentModel(fixtures(version, { file }).external, noLookup), /direct relative file name/u);
        }
        assert.throws(() => parsePdfDocumentModel(fixtures(version, { filter: '/Crypt' }).external, noLookup), /lossless file filters/u);
        assert.throws(() => parsePdfDocumentModel(fixtures('2.0').external, noLookup), /require a PDF 1\.5 to 1\.7 header/u);
        const upgraded = fixtures(version, { catalogVersion: '/Version /2.0' });
        assert.throws(() => parsePdfDocumentModel(upgraded.external, {
            externalXrefFiles: new Map([['offset-table.bin', upgraded.filtered]]),
        }), /require an effective PDF version/u);
        assert.throws(() => parsePdfDocumentModel(sample.external, { externalXrefFiles: new Map([
            ['offset-table.bin', deflateSync(Buffer.concat([inflateSync(supplied), Buffer.alloc(columns + 1)]))],
        ]) }), /wrong decoded length/u);
        const ignoredInline = fixtures(version, { inline: 'Ignored inline bytes' });
        assert.equal(parsePdfDocumentModel(ignoredInline.external, grant).getPages().length, 1);

        const externalId = `external-${version}`;
        await open(externalId, sample.external, grant.externalXrefFiles);
        assert.equal(parsePdfDocumentModel(sample.external, grant).xref.sections[0].externalFile, 'offset-table.bin');
        const render = id => engine.render(id, 1, new AbortController().signal);
        const initial = Buffer.from((await render(externalId)).bytes);
        engine.apply(externalId, { kind: 'pdf.setMetadata', values: { Title: 'Historical offset table verified' } });
        const externalSaved = Buffer.from(await engine.serialize(externalId, false));
        assert.deepEqual(externalSaved.subarray(0, sample.external.length), sample.external);
        assert.throws(() => parsePdfDocumentModel(externalSaved), PdfExternalXrefRequired);
        writeFileSync(externalReopened, externalSaved);
        await open(`${externalId}-saved`, externalSaved, grant.externalXrefFiles);
        const reopenedModel = parsePdfDocumentModel(externalSaved, grant);
        const externalSection = reopenedModel.xref.sections.find(section => section.externalFile);
        assert.equal(externalSection.source.kind, 'previous');
        assert.equal(externalSection.trailer.entries.F, 'offset-table.bin');
        assert.equal(externalSection.trailer.entries.FFilter.value, 'FlateDecode');
        assert.deepEqual(externalSection.trailer.entries.FDecodeParms.entries, { Predictor: 12, Columns: columns });
        assert.equal(reopenedModel.resolve(reopenedModel.trailer.entries.Info).entries.Title, 'Historical offset table verified');
        assert.deepEqual(Buffer.from((await render(`${externalId}-saved`)).bytes), initial);
        writeFileSync(join(folder, 'external-reopened-echo.png'), initial);

        const internalized = sample.normalized(supplied);
        writeFileSync(normalized, internalized);
        const id = `internal-${version}`;
        await open(id, internalized);
        const before = await engine.render(id, 1, new AbortController().signal);
        assert.deepEqual(Buffer.from(before.bytes), initial);
        engine.apply(id, { kind: 'pdf.setMetadata', values: { Title: 'Historical offset table verified' } });
        const saved = Buffer.from(await engine.serialize(id, false));
        writeFileSync(reopened, saved);
        execFileSync(qpdf, ['--check', normalized]);
        execFileSync(qpdf, ['--check', reopened]);
        assert.equal(parsePdfDocumentModel(saved).header.version, version);
        await open(`${id}-saved`, saved);
        const after = await engine.render(`${id}-saved`, 1, new AbortController().signal);
        assert.deepEqual(after.bytes, before.bytes);
        const poppler = path => execFileSync('pdftoppm', ['-r', '72', '-singlefile', '-png', path]);
        const independent = poppler(reopened);
        assert.deepEqual(independent, poppler(normalized));
        writeFileSync(join(folder, 'normalized-reopened-echo.png'), after.bytes);
        writeFileSync(join(folder, 'normalized-reopened-poppler.png'), independent);
        results.push({ version, source, sourceSha256: hash(sample.external), archiveMember, memberSha256: hash(supplied),
            normalized, reopened, reopenedSha256: hash(saved), keys: ['XRefStream.F', 'XRefStream.FFilter', 'XRefStream.FDecodeParms'],
            externalReopened, externalReopenedSha256: hash(readFileSync(externalReopened)), engineCore: 'verified-with-explicit-byte-snapshot',
            status: 'verified', reason: 'The opted-in native engine preserved the external xref in its previous revision after save.' });
        const externalXrefFiles = [{ name: 'offset-table.bin', path: archiveMember, sha256: hash(supplied) }];
        grants.push({ source, sourceSha256: hash(sample.external), externalXrefFiles });
        roundtrips.push({ source, sourceSha256: hash(sample.external), reopened: externalReopened,
            reopenedSha256: hash(externalSaved), version, pages: 1, status: 'verified', edit: 'pdf.setMetadata',
            renders: { echo: hash(initial), popplerNormalized: hash(independent) }, externalXrefFiles });
    }
    await checkBackend(grants.at(-1));
    const treeLock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
    writeFileSync(join(output, 'historical-xref.json'), JSON.stringify({ treeLock, results,
        applicationBackend: 'Verified explicit open, save, restart, snapshot recovery, and adjacent Save As',
    }, null, 2) + '\n');
    writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({
        summary: { treeLock, files: roundtrips.length, verified: roundtrips.length, unverified: 0 }, results: roundtrips,
    }, null, 2) + '\n');
    writeFileSync(join(output, 'grant-manifest.json'), JSON.stringify({ results: grants }, null, 2) + '\n');
} finally {
    await engine.release();
}
