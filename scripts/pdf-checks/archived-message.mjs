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
import * as files from 'node:fs';
import * as processes from 'node:child_process';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import test from 'node:test';
import { installed, packageFile } from '../document-check.mjs';
import { canvas } from './support/raster.mjs';
import { engine, out as output, save } from './support/runtime.mjs';
import { witness } from './support/standard-sources.mjs';
import { ref, dict, name } from './support/standard-session.mjs';

const { execFileSync } = processes;
const { writeFileSync, readFileSync } = files;
const { create } = await installed('growth.document.pdf/dist/format.js');
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { decodePdfStreamData } = await engine('filters/pdfFilters');
const { writePdfWithFullCrossReference } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const qpdf = packageFile('sand.process/qpdf/bin/qpdf');
const veraPDF = process.env.MOKREW_VERAPDF ?? 'verapdf';
const stream = (bytes, entries) => ({ kind: 'stream', dict: dict(entries), data: Buffer.from(bytes) });
const hash = (bytes, kind = 'sha256') => createHash(kind).update(bytes).digest('hex');
const csvType = 'text/csv';
const parameters = 'charset=utf-8; header=present';
const csvContentType = `${csvType};${parameters}`;
const csvName = 'signal-readings.csv';
const emlName = 'signal-dispatch.eml';
const boundary = 'harbor-signal-042';
const date = '2026-12-03T13:30:00Z';
const messageId = 'dispatch-042@example.test';
const guid = 'urn:uuid:49d6f32a-482e-4dfd-b8bf-67720d5fcfb9';
const subject = 'Signal readings from the North Station';
const csv = Buffer.from('station,reading\r\nNorth,42\r\nPier,17\r\n');
const eml = Buffer.from([
    'From: Signal Operator <signals@example.test>', 'To: Archive Desk <archive@example.test>',
    'Date: Thu, 3 Dec 2026 13:30:00 +0000', `Subject: ${subject}`, `Message-ID: <${messageId}>`,
    'MIME-Version: 1.0', `Content-Type: multipart/mixed; boundary="${boundary}"`, '',
    `--${boundary}`, 'Content-Type: text/plain; charset=utf-8', '', "Please file the Station 42 export with today's dispatch.", '',
    `--${boundary}`, `Content-Type: ${csvContentType}`, `Content-Disposition: attachment; filename="${csvName}"`,
    'Content-Transfer-Encoding: base64', '', csv.toString('base64'), `--${boundary}--`, '',
].join('\r\n'));

function xmp(producer) {
    const agent = (tag, address, label) => `<pdfmailmeta:${tag}><rdf:Seq><rdf:li><foaf:Agent>` +
        `<foaf:mbox rdf:resource="mailto:${address}"/><foaf:name>${label}</foaf:name></foaf:Agent></rdf:li></rdf:Seq></pdfmailmeta:${tag}>`;
    const bag = (tag, row) => `<pdfmailmeta:${tag}><rdf:Bag><rdf:li rdf:parseType="Resource">${row}</rdf:li></rdf:Bag></pdfmailmeta:${tag}>`;
    const prop = (tag, value) => `<pdfmailmeta:${tag}>${value}</pdfmailmeta:${tag}>`;
    const list = fields => Object.entries(fields).map(([key, value]) => prop(key, value)).join('');
    return `<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/" xmlns:pdf="http://ns.adobe.com/pdf/1.3/"
 xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmlns:dc="http://purl.org/dc/elements/1.1/">
 <pdfaid:part>4</pdfaid:part><pdfaid:rev>2020</pdfaid:rev><pdfaid:conformance>F</pdfaid:conformance>
 <pdf:Producer>${producer}</pdf:Producer><pdf:Keywords>EA-PDF, harbor signal dispatch</pdf:Keywords>
 <xmp:CreateDate>${date}</xmp:CreateDate><xmp:ModifyDate>${date}</xmp:ModifyDate>
 <dc:creator><rdf:Seq><rdf:li>Harbor Signal Archive</rdf:li></rdf:Seq></dc:creator>
 <dc:title><rdf:Alt><rdf:li xml:lang="x-default">${subject}</rdf:li></rdf:Alt></dc:title>
</rdf:Description>
<rdf:Description rdf:about="" xmlns:pdfmail="http://www.pdfa.org/eapdf/" xmlns:pdfmailid="http://www.pdfa.org/eapdf/ns/id/"
 xmlns:pdfmailmeta="http://www.pdfa.org/eapdf/ns/meta/" xmlns:foaf="http://xmlns.com/foaf/0.1/">
 <pdfmailid:version>1</pdfmailid:version><pdfmailid:rev>2024</pdfmailid:rev><pdfmailid:conformance>s</pdfmailid:conformance>
 ${bag('assets', list({ Filename: emlName, SizeInBytes: eml.length, ContentType: 'message/rfc822', NumberMessages: 1, Checksum: hash(eml, 'md5') }))}
 ${bag('emails', agent('From', 'signals@example.test', 'Signal Operator') + agent('To', 'archive@example.test', 'Archive Desk') +
    list({ Sent: date, Subject: subject, 'Message-ID': messageId, Mail_GUID: guid, SizeInBytes: eml.length, NumberAttachments: 1 }))}
 ${bag('attachments', list({ Filename: csvName, SizeInBytes: csv.length, 'Message-ID': messageId, Mail_GUID: guid,
    'Content-Type': csvContentType, CheckSum: hash(csv, 'md5') }))}
</rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;
}

// Keep only the underlying page artwork, fonts and document resources.
function author(bytes) {
    const model = parsePdfDocumentModel(bytes);
    const root = model.trailer.entries.Root;
    const page = model.getPages()[0].pageRef;
    let next = model.resolve(model.catalog.entries.AF[0]).entries.EF.entries.F.objectNumber;
    const objects = new Map([...model.objects].filter(([, record]) => record.objectNumber < next));
    const put = (reference, value) => objects.set(`${reference.objectNumber} ${reference.generationNumber}`, { ...reference, value });
    const add = value => {
        const added = ref(next++);
        put(added, value);
        return added;
    };
    function embed(file, data, type, relationship, mimeParameters) {
        const stored = add(stream(data, { Type: name('EmbeddedFile'), Subtype: name(type),
            Params: dict({ Size: data.length, ModDate: 'D:20261203133000Z' }),
            ...(mimeParameters ? { Mail_MediaTypeParameters: mimeParameters } : {}) }));
        return add(dict({ Type: name('Filespec'), F: file, UF: file, Desc: file,
            AFRelationship: name(relationship), EF: dict({ F: stored, UF: stored }) }));
    }
    const email = embed(emlName, eml, 'message/rfc822', 'Source');
    const data = embed(csvName, csv, csvType, 'Supplement', parameters);
    const prior = model.resolve(model.catalog.entries.Metadata);
    const xml = Buffer.from(decodePdfStreamData(prior.data,prior.dict)).toString();
    const [,producer] = /<pdf:Producer>([^<>]+)<\/pdf:Producer>/u.exec(xml);
    const metadata = add(stream(xmp(producer), { Type: name('Metadata'), Subtype: name('XML') }));
    const appearance = add(stream('q .9 .93 .95 rg 0 0 22 22 re f .19 .29 .4 RG 1.3 w 5 7 m 12 16 l 16 14 l 9 5 l 7 7 l 13 14 l S Q',
        { Type: name('XObject'), Subtype: name('Form'), BBox: [0, 0, 22, 22], Resources: dict({}) }));
    const annotation = add(dict({ Type: name('Annot'), Subtype: name('FileAttachment'), Rect: [315, 502, 337, 524],
        P: page, FS: data, Name: name('Paperclip'), Contents: csvName, F: 4, AP: dict({ N: appearance }) }));
    const outlines = add(null);
    const outline = add(dict({ Parent: outlines, Title: subject, Dest: [page, name('Fit')] }));
    put(outlines, dict({ Type: name('Outlines'), First: outline, Last: outline, Count: 1 }));
    const dpartRoot = add(null);
    const dpartNode = add(null);
    const message = add(null);
    const body = add(dict({ Type: name('DPart'), Parent: message, Start: page, End: page, AF: [data],
        DPM: dict({ Mail_ContentSetType: name('BodyRendering'), Mail_Subtype: name('text/plain'), Mail_Desc: 'Plain text dispatch' }) }));
    put(dpartRoot, dict({ Type: name('DPartRoot'), DPartRootNode: dpartNode }));
    put(dpartNode, dict({ Type: name('DPart'), Parent: dpartRoot, DParts: [[message]] }));
    put(message, dict({ Type: name('DPart'), Parent: dpartNode, DParts: [[body]], DPM: dict({ Mail_MessageID: messageId, Mail_GUID: guid }) }));
    const { DPart:_part, Annots:_annotations, ...pageEntries } = model.resolve(page).entries;
    put(page, dict({ ...pageEntries, DPart: body, Annots: [annotation] }));
    const { AF:_files, Metadata:_xml, Outlines:_bookmarks, DPartRoot:_root, PageMode:_mode, ViewerPreferences:_view, Names:_names, ...catalog } = model.catalog.entries;
    put(root, dict({ ...catalog, Metadata: metadata, AF: [email], Outlines: outlines, DPartRoot: dpartRoot, PageMode: name('UseAttachments'),
        ViewerPreferences: dict({ NonFullScreenPageMode: name('UseAttachments'), DisplayDocTitle: true }),
        Names: dict({ EmbeddedFiles: dict({ Names: [emlName, email, csvName, data] }) }) }));
    return writePdfWithFullCrossReference([...objects.values()].map(({ objectNumber, generationNumber, value }) =>
        ({ ref: { kind: 'ref', objectNumber, generationNumber }, value })), { Root: root, ID: model.trailer.entries.ID }, '2.0');
}

function checkBytes(bytes) {
    const model = parsePdfDocumentModel(bytes);
    assert.equal(model.header.version, '2.0');
    const get = value => model.resolve(value).entries;
    const page = model.getPages()[0].dict.entries;
    const annot = get(page.Annots[0]);
    const dpart = get(page.DPart);
    assert.deepEqual(annot.FS, dpart.AF[0]);
    assert.equal(get(dpart.Parent).DPM.entries.Mail_GUID, guid);
    const file = model.resolve(get(annot.FS).EF.entries.UF);
    assert.equal(file.dict.entries.Subtype.value, csvType);
    assert.equal(file.dict.entries.Mail_MediaTypeParameters, parameters);
    assert.equal(file.dict.entries.Params.entries.Size, csv.length);
    assert.deepEqual(file.data, csv);
    const sourceFile = model.resolve(get(model.catalog.entries.AF[0]).EF.entries.F);
    assert.equal(sourceFile.dict.entries.Subtype.value, 'message/rfc822');
    assert.deepEqual(sourceFile.data, eml);
    assert.ok(sourceFile.data.includes(Buffer.from(`Content-Type: ${csvContentType}`)));
    assert.deepEqual(Buffer.from(sourceFile.data.toString().split('\r\n').at(-3), 'base64'), csv);
    const meta = model.resolve(model.catalog.entries.Metadata);
    const xml = Buffer.from(decodePdfStreamData(meta.data, meta.dict)).toString();
    assert.ok(xml.includes(`<pdfmailmeta:Content-Type>${csvContentType}</pdfmailmeta:Content-Type>`));
    assert.ok(xml.includes('<pdfmailid:conformance>s</pdfmailid:conformance>'));
    assert.ok(xml.includes('<pdfmailmeta:NumberAttachments>1</pdfmailmeta:NumberAttachments>'));
    return { file, sourceFile, annotation: annot };
}

test('Editing an archived email attachment preserves its media parameters, file associations and PDF/A-4f conformance', async t => {
    const source = join(output,'source.pdf'), destination = join(output,'saved.pdf');
    const original = witness('F208');
    const generated = author(original);
    const initial = checkBytes(original);
    assert.deepEqual(checkBytes(generated),initial);
    writeFileSync(source,generated);
    assert.equal(hash(generated),hash(original));
    const driver = create({context:async()=>canvas},files,processes);
    t.after(()=>driver.release());
    const open = (id, bytes) => driver.open({ id, name: 'signal-dispatch.pdf', bytes, history: [], cursor: 0, cleanCursor: 0 });
    async function verifyRendering(id, path) {
        const { bytes } = await driver.render(id, 1, new AbortController().signal);
        const poppler = execFileSync('pdftoppm', ['-r', '72', '-singlefile', '-png', path]);
        assert.ok(bytes.length > 8000 && poppler.length > 5000);
        writeFileSync(join(output, id + '-native.png'), bytes);
        writeFileSync(join(output, id + '-poppler.png'), poppler);
        const projection = await driver.project(id, { page: 1 });
        assert.ok(projection.pages[0].textItems.some(item => item.text.includes(subject)));
        const attachment = projection.attachments.find(value => value.filename === csvName);
        assert.deepEqual(Buffer.from((await driver.asset(id, attachment.resourceId)).bytes), csv);
        return { attachment, rasters: { native: hash(bytes), poppler: hash(poppler) } };
    }

    await open('mail-original', original);
    const before = await verifyRendering('mail-original', source);
    driver.apply('mail-original', { operation: 'updateAttachment', attachmentId: before.attachment.id,
        description: 'North Station readings from the source email' });
    assert.equal(driver.undo('mail-original'),true);
    assert.equal(driver.redo('mail-original'),true);
    const saved = Buffer.from(await driver.serialize('mail-original', false));
    writeFileSync(destination, saved);
    const after = checkBytes(saved);
    assert.deepEqual(after.file, initial.file);
    assert.deepEqual(after.sourceFile, initial.sourceFile);
    assert.deepEqual(after.annotation, initial.annotation);
    await open('mail-reopened',readFileSync(destination));
    const reopened = await verifyRendering('mail-reopened', destination);
    assert.deepEqual(reopened.rasters, before.rasters);
    assert.equal(reopened.attachment.description, 'North Station readings from the source email');
    execFileSync(qpdf, ['--check', destination]);
    const reference = execFileSync(veraPDF, ['-f', '4f', '--format', 'json', source, destination]);
    writeFileSync(join(output, 'independent-verapdf.json'), reference);
    const validations = JSON.parse(reference).report.jobs.map(job => job.validationResult[0]);
    assert.equal(validations.length, 2);
    assert.ok(validations.every(value => value.compliant), JSON.stringify(validations));
    save('F208',{input:hash(original),saved:hash(saved),attachment:hash(csv),renders:reopened.rasters});
});
