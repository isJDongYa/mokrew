import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [mode, fixtureArgument, outputArgument] = process.argv.slice(2);
assert.ok(['generate', 'verify'].includes(mode) && fixtureArgument && outputArgument,
    'Provide generate or verify, the fixture directory, and the proof directory.');
const fixtures = resolve(fixtureArgument);
const output = resolve(outputArgument);
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packages = join(tree, 'node_modules/@mokrew');
const format = join(packages, 'growth.document.pdf/dist');
const qpdf = process.env.MOKREW_QPDF ?? join(packages, 'sand.process/qpdf/bin/qpdf');
const load = file => import(pathToFileURL(join(format, file)).href);
const { create } = await load('format.js');
const { createPdfFile, createPdfIncrementalUpdate } = await load('engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const { loadProtectedPdfForReading } = await load('engine/pdfRuntime/document/pdfDocumentAccess.js');
const { extractPdfMetadata } = await load('engine/pdfRuntime/document/pdfMetadataStructure.js');
const { decodePdfStreamData } = await load('engine/pdfRuntime/filters/pdfFilters.js');
const { inspectPdfLinearization } = await load('engine/pdfRuntime/document/pdfLinearization.js');

const name = value => ({ kind: 'name', value });
const dict = entries => ({ kind: 'dict', entries });
const ref = objectNumber => ({ kind: 'ref', objectNumber, generationNumber: 0 });
const stream = (data, entries = {}) => ({ kind: 'stream', dict: dict(entries), data: Buffer.from(data) });
const sha256 = data => createHash('sha256').update(data).digest('hex');
const signal = new AbortController().signal;
const lzwName = 'pdf17-lzw-tiff-signal-flags.pdf';
const linearName = 'pdf17-linearized-second-view.pdf';
const officeName = 'pdf17-libreoffice-hybrid-dispatch.pdf';
const aliasName = 'pdfa3-archived-dispatch-platform-aliases.pdf';
const owner = 'synthetic-storage-atlas-owner';
const reader = 'synthetic-storage-atlas-reader';
const python = process.env.MOKREW_PDF_PYTHON ?? 'python3';

mkdirSync(fixtures, { recursive: true });
mkdirSync(output, { recursive: true });

function fileWithPages(version, pages) {
    const objects = [];
    const add = value => {
        const id = ref(objects.length + 1);
        objects.push({ ref: id, value });
        return id;
    };
    const root = add(null);
    const pageTree = add(null);
    const kids = pages(add, pageTree);
    const opener = kids.length === 2 ? { OpenAction: [kids[0], name('Fit')] } : {};
    objects[0].value = dict({ Type: name('Catalog'), Pages: pageTree, ...opener });
    objects[1].value = dict({ Type: name('Pages'), Kids: kids, Count: kids.length });
    return createPdfFile(objects, root, undefined, version);
}

const width = 18;
const height = 4;
const stripeColors = [[2, 9, 14], [13, 5, 4], [8, 12, 3]];
const pack = (samples, bits) => {
    const bytes = Buffer.alloc(Math.ceil(samples.length * bits / 8));
    samples.forEach((sample, index) => {
        for (let bit = 0; bit < bits; bit++) {
            const target = index * bits + bit;
            bytes[target >>> 3] |= ((sample >>> (bits - 1 - bit)) & 1) << (7 - (target & 7));
        }
    });
    return bytes;
};
const row = Array.from({ length: width }, (_, column) => stripeColors[Math.floor(column / 6)]).flat();
const difference = row.map((sample, index) => (sample - (row[index - 3] ?? 0)) & 15);
// Explicit clear codes keep the LZW dictionary and code width small for this four-row image.
const lzw = pack([...Array.from({ length: height }, () => [256, ...pack(difference, 4)]).flat(), 257], 9);
const unpacked = Buffer.concat(Array.from({ length: height }, () => pack(row, 4)));

function generateLzw() {
    const bytes = fileWithPages('1.7', (add, parent) => {
        const flags = add(stream(lzw, {
            Type: name('XObject'), Subtype: name('Image'), Width: width, Height: height,
            BitsPerComponent: 4, ColorSpace: name('DeviceRGB'), Filter: name('LZWDecode'),
            DecodeParms: dict({ Predictor: 2, Colors: 3, BitsPerComponent: 4, Columns: width }),
        }));
        const contents = add(stream('q .12 .21 .28 rg 0 0 360 144 re f 300 0 0 84 30 30 cm /Flags Do Q'));
        return [add(dict({ Type: name('Page'), Parent: parent, MediaBox: [0, 0, 360, 144], Contents: contents,
            Resources: dict({ XObject: dict({ Flags: flags }) }) }))];
    });
    const path = join(fixtures, lzwName);
    writeFileSync(path, bytes);
    return path;
}

function generateLinearized() {
    const draft = join(output, 'linearization-input.pdf');
    const layout = join(output, 'linearization-qpdf.pdf');
    const bytes = fileWithPages('1.7', (add, parent) => ['.09 .45 .64', '.62 .21 .17'].map(color => {
        const contents = add(stream(`${color} rg 0 0 300 120 re f .9 .94 .97 rg 24 29 251 11 re f`));
        return add(dict({ Type: name('Page'), Parent: parent, MediaBox: [0, 0, 300, 120], Contents: contents,
            Resources: dict({}) }));
    }));
    writeFileSync(draft, bytes);
    execFileSync(qpdf, ['--linearize', '--deterministic-id', draft, layout]);
    const generated = readFileSync(layout);
    let text = generated.toString('latin1');
    // The two pages keep their physical positions and hint ranges. The page tree order
    // changes so that the catalog destination is the second logical page (Annex F.3.7).
    const kids = /\/Kids \[ (\d+ 0 R) (\d+ 0 R) \]/u;
    assert.match(text, kids);
    text = text.replace(kids, '/Kids [ $2 $1 ]');
    const padding = /(\/Linearized 1[^\r\n]+?)( >>\r?\nendobj\r?\n)( {5,})/u;
    assert.match(text, padding);
    text = text.replace(padding, (_, parameters, close, spaces) => parameters + ' /P 1' + close + spaces.slice(5));
    assert.equal(text.length, generated.length);
    const path = join(fixtures, linearName);
    writeFileSync(path, Buffer.from(text, 'latin1'));
    return path;
}

function generateArchivedAliases() {
    const base = process.env.MOKREW_PDF_A3_BASE;
    assert.ok(base, 'Provide the LibreOffice Writer PDF/A-3b hybrid base PDF.');
    const model = parsePdfDocumentModel(readFileSync(base));
    const associated = model.catalog.entries.AF[0];
    const filespec = model.resolve(associated);
    const embedded = filespec.entries.EF.entries.F;
    const original = model.resolve(embedded);
    const modDate = 'D:20261203120000Z';
    const params = model.resolve(original.dict.entries.Params);
    const resourceText = Buffer.from('Harbor dispatch cover, classic Macintosh TEXT resource.', 'ascii');
    const dataOffset = 256;
    const dataLength = 4 + resourceText.length;
    const mapOffset = dataOffset + dataLength;
    const mapLength = 50;
    const fork = Buffer.alloc(mapOffset + mapLength);
    [dataOffset, mapOffset, dataLength, mapLength].forEach((value, index) => fork.writeUInt32BE(value, index * 4));
    fork.writeUInt32BE(resourceText.length, dataOffset);
    resourceText.copy(fork, dataOffset + 4);
    fork.copy(fork, mapOffset, 0, 16);
    const typeOffset = mapOffset + 28;
    fork.writeUInt16BE(28, mapOffset + 24);
    fork.writeUInt16BE(mapLength, mapOffset + 26);
    fork.write('TEXT', typeOffset + 2, 'ascii');
    fork.writeUInt16BE(10, typeOffset + 8);
    fork.writeInt16BE(128, typeOffset + 10);
    fork.writeInt16BE(-1, typeOffset + 12);
    const macResource = ref(model.trailer.entries.Size);
    const fourCC = value => Buffer.from(value, 'ascii').readUInt32BE(0);
    const mac = dict({ Subtype: fourCC('TEXT'), Creator: fourCC('ttxt'), ResFork: macResource });
    const path = join(fixtures, aliasName);
    writeFileSync(path, createPdfIncrementalUpdate(model, { objects: [
        { ref: macResource, value: stream(fork) },
        { ref: embedded, value: { ...original, dict: dict({ ...original.dict.entries,
            Length: original.data.length, Params: dict({ ...params.entries, ModDate: modDate, Mac: mac }) }) } },
        { ref: associated, value: dict({ ...filespec.entries, F: 'Original.odt', DOS: 'ORIGINAL.ODT', Mac: 'Original.odt',
            Unix: 'original.odt', V: false }) },
    ] }));
    return path;
}

function attachmentFromPage(projection) {
    return projection.attachments.find(item => item.filename === 'Original.odt');
}

function checkOpenOfficeSection(section, bytes) {
    const { AdditionalStreams, DocChecksum } = section.trailer.entries;
    assert.equal(DocChecksum.kind, 'name');
    assert.equal(AdditionalStreams.length, 2);
    assert.equal(AdditionalStreams[0].value, 'application/vnd.oasis.opendocument.text');
    const trailerStart = bytes.indexOf(Buffer.from('\ntrailer\n'), section.startOffset) + 1;
    assert.ok(trailerStart > section.startOffset);
    assert.equal(createHash('md5').update(bytes.subarray(0, trailerStart)).digest('hex'), DocChecksum.value.toLowerCase());
    return AdditionalStreams[1];
}

async function verifyLibreOffice(driver) {
    const source = join(fixtures, officeName);
    if (mode === 'generate') {
        assert.ok(process.env.MOKREW_PDF_LO_HYBRID, 'Provide the LibreOffice Writer PDF 1.7 hybrid export.');
        writeFileSync(source, readFileSync(process.env.MOKREW_PDF_LO_HYBRID));
    }
    const original = readFileSync(source);
    const model = parsePdfDocumentModel(original);
    const section = model.xref.sections[0];
    const additional = checkOpenOfficeSection(section, original);
    const data = model.resolve(additional).data;
    assert.deepEqual(data, execFileSync(qpdf, ['--show-attachment=Original.odt', source]));
    const officeBody = execFileSync('funzip', { input: data, stdio: ['pipe', 'pipe', 'ignore'] });
    assert.equal(officeBody.toString(), 'application/vnd.oasis.opendocument.text');
    await open(driver, 'office', source, original);
    const first = await render(driver, 'office', source, 'office-before');
    const attachment = attachmentFromPage(await driver.project('office', { page: 1 }));
    assert.deepEqual(Buffer.from((await driver.asset('office', attachment.resourceId)).bytes), data);
    const { destination, bytes } = await save(driver, 'office', source, { Title: 'Hybrid dispatch checked' });
    assert.deepEqual(bytes.subarray(0, original.length), original);
    const after = parsePdfDocumentModel(bytes);
    assert.equal(model.header.version, '1.7');
    assert.equal(after.header.version, '1.7');
    assert.equal(after.trailer.entries.Prev, section.startOffset);
    assert.deepEqual(checkOpenOfficeSection(after.xref.sections[1], bytes), additional);
    assert.deepEqual(after.resolve(additional).data, data);
    await open(driver, 'office-reopened', destination, bytes);
    const second = await render(driver, 'office-reopened', destination, 'office-after');
    const reopened = attachmentFromPage(await driver.project('office-reopened', { page: 1 }));
    assert.deepEqual(Buffer.from((await driver.asset('office-reopened', reopened.resourceId)).bytes), data);
    assert.deepEqual(second, first);
    return { source, sourceSha256: sha256(original), reopened: destination, reopenedSha256: sha256(bytes),
        status: 'verified', version: '1.7', pages: 1, keys: ['FileTrailer.AdditionalStreams', 'FileTrailer.DocChecksum'],
        saveBehavior: 'kept-original-checksum-valid-trailer-and-embedded-editable-odf',
        attachmentSha256: sha256(data), render: { echo: sha256(second.native), poppler: sha256(second.independent) } };
}

async function verifyArchivedAliases(driver) {
    const source = mode === 'generate' ? generateArchivedAliases() : join(fixtures, aliasName);
    const original = readFileSync(source);
    const check = bytes => {
        const model = parsePdfDocumentModel(bytes);
        assert.equal(model.header.version, '1.7');
        assert.ok(extractPdfMetadata(model).declarations.some(item => /^PDF\/A-3b$/iu.test(item.label)));
        const filespec = model.resolve(model.catalog.entries.AF[0]);
        assert.deepEqual([filespec.entries.DOS, filespec.entries.Mac, filespec.entries.Unix, filespec.entries.V],
            ['ORIGINAL.ODT', 'Original.odt', 'original.odt', false]);
        const file = model.resolve(filespec.entries.EF.entries.F);
        const mac = file.dict.entries.Params.entries.Mac;
        assert.deepEqual([mac.entries.Subtype, mac.entries.Creator], [1413830740, 1953790068]);
        const fork = model.resolve(mac.entries.ResFork).data;
        assert.match(fork.toString('ascii'), /Harbor dispatch cover, classic Macintosh TEXT resource\./u);
        return { data: file.data, fork };
    };
    const resources = check(original);
    await open(driver, 'aliases', source, original);
    const first = await render(driver, 'aliases', source, 'aliases-before');
    const checkResources = async id => {
        const attachment = attachmentFromPage(await driver.project(id, { page: 1 }));
        assert.equal(attachment.association, 'Source');
        assert.deepEqual(Buffer.from((await driver.asset(id, attachment.resourceId)).bytes), resources.data);
        assert.deepEqual(Buffer.from((await driver.asset(id, attachment.macintosh.resourceForkId)).bytes), resources.fork);
        return attachment;
    };
    const attachment = await checkResources('aliases');
    driver.apply('aliases', { kind: 'pdf.updateAttachment', attachmentId: attachment.id, description: 'Platform aliases retained' });
    const destination = join(output, aliasName.replace('.pdf', '-native-reopened.pdf'));
    const bytes = Buffer.from(await driver.serialize('aliases', false));
    writeFileSync(destination, bytes);
    execFileSync(qpdf, ['--check', destination]);
    assert.deepEqual(check(bytes), resources);
    await open(driver, 'aliases-reopened', destination, bytes);
    const second = await render(driver, 'aliases-reopened', destination, 'aliases-after');
    assert.equal((await checkResources('aliases-reopened')).description, 'Platform aliases retained');
    assert.deepEqual(second, first);
    return { source, sourceSha256: sha256(original), reopened: destination, reopenedSha256: sha256(bytes),
        status: 'verified', version: '1.7', pages: 1, keys: ['AFEmbeddedFileParameter.Mac', 'AFFileSpecification.DOS',
            'AFFileSpecification.Mac', 'AFFileSpecification.Unix', 'AFFileSpecification.V'],
        attachmentSha256: sha256(resources.data), forkSha256: sha256(resources.fork),
        render: { echo: sha256(second.native), poppler: sha256(second.independent) } };
}

const externalName = 'pdf20-externally-associated-csv-media-type.pdf';
const referenceUrl = 'https://www.iana.org/assignments/media-types/text/csv';
function generateExternalAssociation() {
    const base = createPdfFile([
        { ref: ref(1), value: dict({ Type: name('Catalog'), Pages: ref(2), AF: [ref(5)] }) },
        { ref: ref(2), value: dict({ Type: name('Pages'), Kids: [ref(3)], Count: 1 }) },
        { ref: ref(3), value: dict({ Type: name('Page'), Parent: ref(2), MediaBox: [0, 0, 310, 120], Contents: ref(4), Resources: dict({}) }) },
        { ref: ref(4), value: stream('q .91 .95 .97 rg 0 0 310 120 re f .13 .34 .48 rg 15 80 280 25 re f .35 .59 .65 rg 20 35 220 10 re f Q') },
        { ref: ref(5), value: dict({ Type: name('Filespec'), FS: name('URL'), F: referenceUrl, UF: referenceUrl,
            AFRelationship: name('Supplement'), Desc: 'IANA media type registration for the CSV archive export', V: true }) },
        { ref: ref(6), value: dict({ Title: 'IANA CSV reference for archive export' }) },
    ], ref(1), ref(6), '2.0');
    const path = join(fixtures, externalName);
    writeFileSync(path, base);
    return path;
}

async function verifyExternalAssociation(driver) {
    const source = mode === 'generate' ? generateExternalAssociation() : join(fixtures, externalName);
    const original = readFileSync(source);
    const external = bytes => {
        const model = parsePdfDocumentModel(bytes);
        assert.equal(model.header.version, '2.0');
        const value = model.resolve(model.catalog.entries.AF[0]);
        assert.deepEqual([value.entries.FS, value.entries.F, value.entries.UF, value.entries.AFRelationship, value.entries.V],
            [name('URL'), referenceUrl, referenceUrl, name('Supplement'), true]);
        assert.equal(value.entries.EF, undefined);
        return value;
    };
    const associated = external(original);
    await open(driver, 'external-association', source, original);
    const first = await render(driver, 'external-association', source, 'external-association-before');
    const { destination, bytes } = await save(driver, 'external-association', source, { Title: 'CSV media type reference recorded' });
    assert.deepEqual(external(bytes), associated);
    await open(driver, 'external-association-reopened', destination, bytes);
    const { attachments } = await driver.project('external-association-reopened', { page: 1 });
    assert.equal(attachments[0].filename, referenceUrl);
    assert.equal(attachments[0].association, 'Supplement');
    const second = await render(driver, 'external-association-reopened', destination, 'external-association-after');
    assert.deepEqual(second, first);
    return { source, sourceSha256: sha256(original), reopened: destination, reopenedSha256: sha256(bytes),
        status: 'verified', version: '2.0', pages: 1, keys: ['AFFileSpecification.FS', 'AFFileSpecification.V'],
        clause: 'ISO 32000-2 §7.11.5 and §14.13.2 permit an external associated file via F and UF without EF',
        render: { echo: sha256(second.native), poppler: sha256(second.independent) } };
}

function referenceRaster(path, page, password) {
    const credentials = password ? ['-opw', password] : [];
    return execFileSync('pdftoppm', [...credentials, '-r', '72', '-f', String(page), '-l', String(page), '-singlefile', '-png', path]);
}

async function rgba(png, relativeX, relativeY) {
    const image = await loadImage(png);
    const canvas = createCanvas(image.width, image.height);
    const context = canvas.getContext('2d');
    context.drawImage(image, 0, 0);
    return [...context.getImageData(Math.round(relativeX * image.width), Math.round(relativeY * image.height), 1, 1).data];
}

function open(driver, id, path, bytes, password) {
    return driver.open({ id, name: path.split('/').at(-1), bytes, history: [], cursor: 0, cleanCursor: 0, password });
}

async function render(driver, id, path, label, page = 1, password) {
    const native = Buffer.from((await driver.render(id, page, signal)).bytes);
    const independent = referenceRaster(path, page, password);
    writeFileSync(join(output, `${label}-echo.png`), native);
    writeFileSync(join(output, `${label}-poppler.png`), independent);
    return { native, independent };
}

function verifyLzwStructure(bytes) {
    const model = parsePdfDocumentModel(bytes);
    assert.equal(model.header.version, '1.7');
    const image = model.resolve(model.getPages()[0].dict.entries.Resources.entries.XObject.entries.Flags);
    assert.equal(image.dict.entries.Filter.value, 'LZWDecode');
    assert.deepEqual(image.dict.entries.DecodeParms.entries, { Predictor: 2, Colors: 3, BitsPerComponent: 4, Columns: width });
    assert.deepEqual(Buffer.from(decodePdfStreamData(image.data, image.dict)), unpacked);
    return image;
}

function save(driver, id, originalPath, values, { password, check = true } = {}) {
    driver.apply(id, { kind: 'pdf.setMetadata', values });
    const destination = join(output, originalPath.split('/').at(-1).replace(/\.pdf$/u, '-native-reopened.pdf'));
    return Promise.resolve(driver.serialize(id, false)).then(bytes => {
        writeFileSync(destination, bytes);
        const credentials = password ? [`--password=${password}`] : [];
        if (check) execFileSync(qpdf, [...credentials, '--check', destination]);
        return { destination, bytes: Buffer.from(bytes) };
    });
}

const generateProtection = `
import sys
from pyhanko.pdf_utils.generic import DictionaryObject, pdf_name
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.pdf_utils.writer import copy_into_new_writer

source, output, owner, reader, profile = sys.argv[1:]
with open(source, 'rb') as source_pdf:
    with_mac = profile == 'xref-mac'
    writer = copy_into_new_writer(PdfFileReader(source_pdf), {'stream_xrefs': with_mac})
    writer.output_version = (2, 0)
    writer.encrypt(owner, reader, pdf_mac=with_mac)
    if not with_mac:
        filters = writer._encrypt.get_object()['/CF']
        filters['/Identity'] = DictionaryObject({pdf_name('/Type'): pdf_name('/CryptFilter'), pdf_name('/CFM'): pdf_name('/None')})
        page = writer.find_page_for_modification(0)[0].get_object()
        page['/Contents'].add_crypt_filter(pdf_name('/Identity'), handler=writer.security_handler)
    with open(output, 'wb') as target:
        writer.write(target)
`;
const authenticateProtection = `
import json, sys
from pyhanko.pdf_utils.reader import PdfFileReader
with open(sys.argv[1], 'rb') as source:
    result = PdfFileReader(source).decrypt(sys.argv[2])
    print(json.dumps({'status': result.status.name, 'mac': result.mac_status.name}))
`;

async function verifyProtection(driver, profile) {
    const source = join(fixtures, `pdf20-storage-${profile}.pdf`);
    const withMac = profile === 'xref-mac';
    if (mode === 'generate') {
        execFileSync(python, ['-c', generateProtection, join(fixtures, lzwName), source, owner, reader, profile]);
    }
    const original = readFileSync(source);
    const plainTextOperators = Buffer.from('q .12 .21 .28 rg');
    const initial = loadProtectedPdfForReading(original, owner);
    const currentSection = initial.xref.sections[0];
    assert.equal(initial.header.version, '2.0');
    assert.equal(initial.security.decryption.authenticatedAs, 'owner');
    assert.equal(original.includes(plainTextOperators), !withMac);
    const encryption = initial.resolve(initial.trailer.entries.Encrypt);
    if (withMac) {
        assert.equal(currentSection.trailer.entries.Type.value, 'XRef');
        assert.equal(currentSection.trailer.entries.AuthCode.entries.MACLocation.value, 'Standalone');
        assert.equal(initial.security.integrity.status, 'validated');
    } else {
        assert.deepEqual(encryption.entries.CF.entries.Identity, dict({ Type: name('CryptFilter'), CFM: name('None') }));
        const model = parsePdfDocumentModel(original);
        const content = model.resolve(model.getPages()[0].dict.entries.Contents);
        const parameters = content.dict.entries.DecodeParms;
        const cryptFilter = Array.isArray(parameters) ? parameters[0] : parameters;
        assert.equal(cryptFilter.entries.Name.value, 'Identity');
    }
    const independent = path => {
        if (withMac) return JSON.parse(execFileSync(python, ['-c', authenticateProtection, path, owner]));
        const report = execFileSync(qpdf, [`--password=${owner}`, '--show-encryption', path], { encoding: 'utf8' });
        assert.match(report, /Supplied password is owner password/u);
        return { status: 'OWNER', mac: 'NOT_APPLICABLE' };
    };
    assert.deepEqual(independent(source), { status: 'OWNER', mac: withMac ? 'SUCCESSFUL' : 'NOT_APPLICABLE' });

    await open(driver, profile, source, original, owner);
    const first = await render(driver, profile, source, `${profile}-before`, 1, owner);
    const title = 'Signal flag protection checked';
    // The bundled qpdf applies default stream decryption to explicitly named Identity
    // entries. Poppler and the native engine both decode the stream in this profile.
    const { destination, bytes } = await save(driver, profile, source, { Title: title }, { password: owner, check: withMac });
    const reopened = loadProtectedPdfForReading(bytes, owner);
    assert.deepEqual(bytes.subarray(0, original.length), original);
    assert.ok(!bytes.includes(Buffer.from(title)));
    assert.deepEqual(reopened.resolve(reopened.trailer.entries.Encrypt), encryption);
    assert.deepEqual(independent(destination), independent(source));
    assert.equal(reopened.header.version, '2.0');
    if (withMac) {
        assert.equal(reopened.security.integrity.status, 'validated');
        assert.deepEqual(reopened.xref.sections[1].trailer, currentSection.trailer);
        assert.equal(reopened.trailer.entries.Prev, currentSection.startOffset);
        assert.notEqual(reopened.trailer.entries.AuthCode.entries.MAC, currentSection.trailer.entries.AuthCode.entries.MAC);
    }
    await open(driver, `${profile}-reopened`, destination, bytes, owner);
    assert.equal((await driver.project(`${profile}-reopened`, { page: 1 })).documentInfo.Title, title);
    const second = await render(driver, `${profile}-reopened`, destination, `${profile}-after`, 1, owner);
    assert.deepEqual(second, first);
    for (const png of Object.values(second)) {
        assert.deepEqual(await rgba(png, 0.5, 0.5), [221, 85, 68, 255]);
    }
    return { source, sourceSha256: sha256(original), reopened: destination, reopenedSha256: sha256(bytes),
        status: 'verified', version: '2.0', pages: 1, keys: [withMac ? 'XRefStream.AuthCode' : 'CryptFilterMap.Identity'],
        ...(withMac ? { saveBehavior: 'retained-original-xref-and-renewed-latest-mac' }
            : { independentCheck: 'Poppler rendering and qpdf owner authentication' }),
        render: { echo: sha256(second.native), poppler: sha256(second.independent) } };
}

async function verifyLzw(driver) {
    const source = mode === 'generate' ? generateLzw() : join(fixtures, lzwName);
    const original = readFileSync(source);
    const image = verifyLzwStructure(original);
    await open(driver, 'lzw', source, original);
    const first = await render(driver, 'lzw', source, 'lzw-before');
    const { destination, bytes } = await save(driver, 'lzw', source, { Title: 'Signal flag swatches checked' });
    assert.deepEqual(verifyLzwStructure(bytes), image);
    await open(driver, 'lzw-reopened', destination, bytes);
    const second = await render(driver, 'lzw-reopened', destination, 'lzw-after');
    assert.deepEqual(second, first);
    for (const png of Object.values(second)) {
        for (let i = 0; i < stripeColors.length; i++) {
            assert.deepEqual(await rgba(png, (80 + i * 100) / 360, 0.5), [...stripeColors[i].map(sample => sample * 17), 255]);
        }
    }
    return { source, sourceSha256: sha256(original), reopened: destination, reopenedSha256: sha256(bytes),
        status: 'verified', version: '1.7', pages: 1, keys: ['FilterLZWDecode.BitsPerComponent', 'FilterLZWDecode.Colors'],
        render: { echo: sha256(second.native), poppler: sha256(second.independent) } };
}

async function verifyLinearized(driver) {
    const source = mode === 'generate' ? generateLinearized() : join(fixtures, linearName);
    const original = readFileSync(source);
    const model = parsePdfDocumentModel(original);
    assert.equal(model.header.version, '1.7');
    const linearization = inspectPdfLinearization(model);
    assert.equal(linearization.status, 'valid', JSON.stringify(linearization));
    assert.equal(linearization.firstPage.index, 1);
    assert.deepEqual(model.catalog.entries.OpenAction[0], model.getPages()[1].pageRef);
    assert.equal(model.resolve(ref(Number(linearization.parameterRef.split(':')[0]))).entries.P, 1);

    await open(driver, 'linear', source, original);
    const first = await render(driver, 'linear', source, 'linear-before', 2);
    const pageOne = await render(driver, 'linear', source, 'linear-before-first', 1);
    for (const [kind, png] of Object.entries(first)) {
        assert.deepEqual(await rgba(png, 0.5, 0.3), [23, 115, 163, 255]);
        assert.deepEqual(await rgba(pageOne[kind], 0.5, 0.3), [158, 54, 43, 255]);
    }
    const { destination, bytes } = await save(driver, 'linear', source, { Title: 'Signal station order checked' });
    assert.deepEqual(bytes.subarray(0, original.length), original);
    const reopened = parsePdfDocumentModel(bytes);
    assert.equal(reopened.header.version, '1.7');
    assert.equal(inspectPdfLinearization(reopened), undefined);
    assert.deepEqual(reopened.catalog.entries.OpenAction[0], reopened.getPages()[1].pageRef);
    await open(driver, 'linear-reopened', destination, bytes);
    const second = await render(driver, 'linear-reopened', destination, 'linear-after', 2);
    assert.deepEqual(second, first);
    return { source, sourceSha256: sha256(original), reopened: destination, reopenedSha256: sha256(bytes),
        status: 'verified', version: '1.7', pages: 2, keys: ['LinearizationParameterDict.P'],
        saveBehavior: 'retired-linearization-and-preserved-catalog-destination',
        render: { echo: sha256(second.native), poppler: sha256(second.independent) } };
}

const driver = create({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, {});
const records = [];
try {
    records.push(await verifyLzw(driver));
    records.push(await verifyLinearized(driver));
    records.push(await verifyProtection(driver, 'identity'));
    records.push(await verifyProtection(driver, 'xref-mac'));
    records.push(await verifyLibreOffice(driver));
    records.push(await verifyArchivedAliases(driver));
    records.push(await verifyExternalAssociation(driver));
    if (mode === 'generate') {
        const protectedFiles = new Set(['pdf20-storage-identity.pdf', 'pdf20-storage-xref-mac.pdf']);
        const credentials = Object.fromEntries(records.filter(record => protectedFiles.has(record.source.split('/').at(-1)))
            .map(record => [record.sourceSha256, owner]));
        writeFileSync(join(fixtures, 'fixture-credentials.json'), JSON.stringify(credentials, null, 2) + '\n');
    }
    const lock = readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();
    writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({ summary: { treeLock: lock }, results: records }, null, 2) + '\n');
} finally {
    await driver.release();
}
