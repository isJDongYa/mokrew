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
import { execFileSync } from 'node:child_process';
import { createHash, X509Certificate } from 'node:crypto';
import { once } from 'node:events';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:https';
import { type as operatingSystem } from 'node:os';
import { join } from 'node:path';
import { canvas as surfaceKit, environmentBonds } from './support/raster.mjs';
import { ContentInfo, SignedData, TimeStampReq, TimeStampResp } from 'pkijs';
import { installed, packageFile, buildId } from '../document-check.mjs';
import { engine, out, sha as digest } from './support/runtime.mjs';
import { archive } from './support/arlington-fixtures.mjs';
import { openssl } from './support/identity.mjs';
import { withTimestampFixture } from './support/timestamp-fixture.mjs';

const { createCanvas, DOMMatrix, Image, loadImage } = surfaceKit;
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { writePdfWithFullCrossReference, createPdfIncrementalUpdate } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { inspectPdfSignatures } = await engine('document/pdfSignatureInspection');
const { pdfSignatureCoverage } = await engine('document/pdfSignatureCoverage');
const { derContents, detachedPdfSignatureContents } = await engine('document/pdfSignatureAsn1');
const { pdfSigningTargets, signPdf } = await engine('editing/pdfSigning');
const { appendPdfDocumentTimestamp } = await engine('editing/pdfDocumentTimestamp');
const { maxPdfObjectNumber, pdfDict: d, pdfRef: ref, pdfName: n, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const s = (bytes, entries) => pdfStream(Buffer.from(bytes), entries);
const { createPdfPreviewDocumentSource } = await engine('pdfEngine');
const { renderPdfPageToCanvas } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const hash = digest;
const pdfDate = stamp => 'D:' + stamp.toISOString().slice(0, 19).replace(/[^0-9]/gu, '') + 'Z';
const run = (program, args) => execFileSync(program, args, { stdio: ['ignore', 'pipe', 'pipe'], timeout: 15000 });
const browserRuntime = { window: { DOMException, DOMMatrix, Image }, document: { createElement: () => createCanvas(1, 1) } };
const buildProvenance = { file: 'pdf20-docmdp-archive-build-provenance.pdf', version: '2.0', certification: true, provenance: true };
const documents = [
  { file: 'pdf17-pades-dss-vri-validated-time.pdf', version: '1.7', evidence: 'TU' },
  { file: 'pdf20-dss-vri-trusted-time.pdf', version: '2.0', evidence: 'TS' },
  { file: 'pdf20-docmdp-archive-timestamp.pdf', version: '2.0', certification: true },
];

const {version:packageVersion}=JSON.parse(readFileSync(packageFile('growth.document.pdf/package.json')));
const official='pdf17-irs-f1040-2026-reader-rights.pdf';

// OpenSSL generates both status records from this run's test certificate database.
function revocationEvidence({directory, signer, run}) {
  const leaf=new X509Certificate(readFileSync(signer.pem));
  const expires=new Date(leaf.validTo).toISOString().slice(2,19).replace(/[^0-9]/gu,'')+'Z';
  writeFileSync(join(directory,'index.txt'),['V',expires,'',leaf.serialNumber,'unknown','/CN=Mokrew Test Signer'].join('\t')+'\n');
  writeFileSync(join(directory,'ca.cnf'),[
    '[ca]', 'default_ca = local', '[local]', 'database = index.txt', 'certificate = root.pem',
    'private_key = root.key', 'default_md = sha256', 'default_crl_days = 1', '',
  ].join('\n'));
  run('ca','-batch','-config','ca.cnf','-gencrl','-out','list.pem');
  run('crl','-in','list.pem','-verify','-CAfile','root.pem','-noout');
  run('crl','-in','list.pem','-outform','DER','-out','list.der');
  run('ocsp','-index','index.txt','-CA','root.pem','-rsigner','root.pem','-rkey','root.key',
    '-issuer','root.pem','-cert','signer.pem','-no_nonce','-ndays','1','-respout','status.der');
  const status=run('ocsp','-respin','status.der','-issuer','root.pem','-cert','signer.pem','-no_nonce','-CAfile','root.pem');
  assert.match(status.toString(),/signer\.pem: good/u);
}

await withTimestampFixture(async environment => {
  const serverKeys=environment.issue('server','/CN=localhost',
    'keyUsage=critical,digitalSignature,keyEncipherment\nextendedKeyUsage=serverAuth\nsubjectAltName=IP:127.0.0.1');
  for (const generated of [false,true]) {
    if (generated) revocationEvidence(environment);
    await check(environment,serverKeys,'arlington-archive-timestamps',documents,generated);
    await check(environment,serverKeys,'arlington-timestamp-provenance',[buildProvenance],generated);
  }
});

async function check({directory:stage,root,signer,tsa,reply},serverKeys,group,fixturesMeta,generated) {
  const output=join(out,generated?'generated-check':'registered-check',group);
  const government=fixturesMeta===documents && !generated;
  const fixtures=generated?join(out,'generated',group):archive(group,'fixture-archive-root.pem',
    ...fixturesMeta.map(item=>item.file),...(government?['official-sources.json',official]:[]));
  const archiveRoot=join(fixtures,'fixture-archive-root.pem');
  const options={trustAnchors:generated?[readFileSync(root,'utf8')]:[readFileSync(archiveRoot,'utf8'),readFileSync(root,'utf8')]};

  function pageSource({ version }) {
    const resources = d({ Font: d({ F: ref(5) }) });
    const extensions = version === '1.7' ? { Extensions: d({ ESIC: d({ BaseVersion: n('1.7'), ExtensionLevel: 2 }) }) } : {};
    const values = [
      d({ Type: n('Catalog'), Pages: ref(2), AcroForm: ref(9), Lang: 'en', ...extensions }),
      d({ Type: n('Pages'), Count: 1, Kids: [ref(3)] }),
      d({ Type: n('Page'), Parent: ref(2), MediaBox: [0, 0, 420, 300], Resources: resources, Contents: ref(4), Annots: [ref(6)] }),
      s('q 1 g 0 0 420 300 re f .17 .30 .44 rg 22 205 376 66 re f 1 g BT /F 24 Tf 37 230 Td (Marina quality record) Tj ET ' +
        '.14 .23 .36 rg BT /F 13 Tf 37 171 Td (Inspection of archived mooring records) Tj 0 -20 Td (Revision attestation: berth 15) Tj ET Q'),
      d({ Type: n('Font'), Subtype: n('Type1'), BaseFont: n('Courier'), Encoding: n('WinAnsiEncoding'),
        FirstChar: 32, LastChar: 126, Widths: Array(95).fill(600), FontDescriptor: ref(10) }),
      d({ Type: n('Annot'), Subtype: n('Widget'), FT: n('Sig'), T: 'Archive approval', F: 4, P: ref(3), Rect: [37, 49, 264, 105],
        AP: d({ N: ref(7) }) }),
      s('q .10 .45 .39 rg 0 0 227 56 re f 1 g BT /F 12 Tf 14 32 Td (ARCHIVAL INSPECTION) Tj 0 -18 Td (Mooring file accepted) Tj ET Q',
        { Type: n('XObject'), Subtype: n('Form'), BBox: [0, 0, 227, 56], Resources: resources }),
      d({ Title: 'Marina quality record', Creator: 'mokrew PDF test fixture' }),
      d({ Fields: [ref(6)], SigFlags: 3 }),
      d({ Type:n('FontDescriptor'), FontName:n('Courier'), Flags:33, FontBBox:[-23,-250,715,805],
        ItalicAngle:0, Ascent:629, Descent:-157, CapHeight:562, StemV:51 }),
    ];
    const id = { kind: 'hex-bytes', data: Buffer.from(hash('archival' + version).slice(0, 32), 'hex') };
    return writePdfWithFullCrossReference(values.map((value, i) => ({ ref: ref(i + 1), value })), { Root: ref(1), Info: ref(8), ID: [id, id] }, version);
  }

  function signatureRow(model, row) {
    const coverage = pdfSignatureCoverage(model, row.reference, row.byteRange);
    assert.ok(coverage);
    const encoded = row.kind === 'usage-rights' ? detachedPdfSignatureContents(coverage.contents) : derContents(coverage.contents);
    return { contents: coverage.contents, der: Buffer.from(encoded),
      covered: Buffer.concat([model.originalBytes.subarray(0, row.byteRange[1]),
        model.originalBytes.subarray(row.byteRange[2], coverage.end)]) };
  }

  async function makeDss(source, entry, reply) {
    const model = parsePdfDocumentModel(source);
    const signatures = (await inspectPdfSignatures(model, options)).entries;
    assert.equal(signatures[0].integrity, 'valid');
    const content = signatureRow(model, signatures[0]);
    const name = createHash('sha1').update(content.contents).digest('hex').toUpperCase();
    const validation = new Date();
    let next = maxPdfObjectNumber(model) + 1;
    const objects = [];
    function add(value) {
      const reference = ref(next++);
      objects.push({ ref: reference, value });
      return reference;
    }
    const certificateData = [root, signer.pem, tsa.pem].map(path => new X509Certificate(readFileSync(path)).raw);
    const Cert = certificateData.map(bytes => add(s(bytes)));
    const CRL = [add(s(readFileSync(join(stage,'list.der'))))];
    const OCSP = [add(s(readFileSync(join(stage,'status.der'))))];
    const values = { Type: n('VRI'), Cert, CRL, OCSP };
    if (entry === 'TU') values.TU = pdfDate(validation);
    else {
      const cms = new SignedData({ schema: ContentInfo.fromBER(content.der).content });
      const signature = cms.signerInfos[0].signature.getValue();
      const token = TimeStampResp.fromBER(reply(encodeTimestampQuery(Buffer.from(signature)))).timeStampToken;
      values.TS = add(s(Buffer.from(token.toSchema().toBER(false))));
    }
    const indexed = add(d(values));
    const vri = add(d({ [name]: indexed }));
    const dss = add(d({ Type: n('DSS'), Certs: Cert, CRLs: CRL, OCSPs: OCSP, VRI: vri }));
    objects.push({ ref: model.trailer.entries.Root, value: d({ ...model.catalog.entries, DSS: dss }) });
    return createPdfIncrementalUpdate(model, { objects });
  }

  let sequence = 0;
  function encodeTimestampQuery(payload) {
    const input = join(stage, 'stamp-payload-' + ++sequence);
    writeFileSync(input, payload);
    return run(openssl, ['ts', '-query', '-data', input, '-sha256', '-cert']);
  }
  const requests = [];
  const server = createServer({ cert: readFileSync(serverKeys.pem),
    key: readFileSync(serverKeys.key) }, async (req, res) => {
    try {
      assert.equal(req.method, 'POST');
      assert.equal(req.headers['content-type'], 'application/timestamp-query');
      const parts = [];
      for await (const chunk of req) parts.push(chunk);
      const query = Buffer.concat(parts);
      assert.ok(query.length < 150, 'The endpoint receives only an RFC 3161 digest request');
      const timestamp = TimeStampReq.fromBER(query);
      assert.ok(timestamp.nonce && timestamp.certReq);
      requests.push(Buffer.from(timestamp.messageImprint.hashedMessage.getValue()).toString('hex'));
      const response = reply(query);
      res.writeHead(200, { 'content-type': 'application/timestamp-reply', 'content-length': response.length });
      res.end(response);
    } catch (error) {
      console.error(error);
      res.writeHead(400).end();
    }
  });

  async function raster(path, bytes, phase, pageOffset = 0, government = false) {
    const nativeDocument = createPdfPreviewDocumentSource(path, bytes, { environmentBonds });
    const { pages, renderResources } = await nativeDocument.createPreviewSnapshot(id => id, { pageOffset, pageLimit: 1 });
    assert.equal(pages.length, 1);
    const sharedImageCache = new Map();
    for (const asset of pages[0].images) if (!sharedImageCache.has(asset.resourceId)) {
      const { buffer } = await nativeDocument.readImageResourceBuffer(asset.resourceId);
      sharedImageCache.set(asset.resourceId, await loadImage(buffer));
    }
    const canvas = createCanvas(1, 1);
    await renderPdfPageToCanvas({ canvas, page: pages[0], renderResources, scale: 1, browserRuntime, sharedImageCache });
    const context = canvas.getContext('2d');
    context.save();
    context.setTransform(1, 0, 0, 1, 0, 0);
    context.globalCompositeOperation = 'destination-over';
    context.fillStyle = '#ffffff';
    context.fillRect(0, 0, canvas.width, canvas.height);
    context.restore();
    const actual = canvas.toBuffer('image/png');
    const pageNumber = String(pageOffset + 1);
    const reference = run(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm', ['-r', '72', '-png', '-f', pageNumber, '-l', pageNumber, '-singlefile', path]);
    writeFileSync(join(output, phase + '-echo.png'), actual);
    writeFileSync(join(output, phase + '-poppler.png'), reference);
    for (const [reader, image] of [['echo', await loadImage(actual)], ['poppler', await loadImage(reference)]]) {
      const sample = createCanvas(image.width, image.height);
      const ctx = sample.getContext('2d');
      ctx.drawImage(image, 0, 0);
      const pixel = (x, y) => [...ctx.getImageData(x, y, 1, 1).data].slice(0, 3);
      if (government) {
        let ink = 0;
        const pixels = ctx.getImageData(0, 0, sample.width, sample.height).data;
        for (let i = 0; i < pixels.length; i += 4) if (pixels[i] < 96 && pixels[i + 3] > 250) ink++;
        assert.ok(ink > 4500, phase + ': ' + reader + ' rendered federal form text and field outlines (' + ink + ')');
      } else {
        assert.ok(pixel(370, 50)[2] > pixel(370, 50)[0] + 55, 'Blue header renders');
        assert.ok(pixel(225, 221)[1] > pixel(225, 221)[0] + 60, 'Green review block renders');
      }
    }
    return { echo: hash(actual), poppler: hash(reference) };
  }

  function checkIndependent(model, row, label, trustRoot=archiveRoot) {
    const signed = signatureRow(model, row);
    const der = join(output, label + '.der');
    const input = join(output, label + '.covered');
    writeFileSync(der, signed.der);
    writeFileSync(input, signed.covered);
    if (row.kind === 'timestamp') {
      run(openssl, ['ts', '-verify', '-token_in', '-in', der, '-data', input, '-CAfile', trustRoot]);
    } else {
      const trust = row.kind === 'usage-rights' ? ['-noverify'] : ['-CAfile', trustRoot, '-purpose', 'any'];
      run(openssl, ['cms', '-verify', '-binary', '-inform', 'DER', '-in', der, '-content', input, ...trust]);
    }
    return hash(signed.covered);
  }

  function assertTimestampProvenance(model,row,archived) {
    const timestamp = model.objects.get(row.reference).value.entries;
    assert.deepEqual(Object.keys(timestamp).sort(),['ByteRange','Contents','Filter','Prop_Build','SubFilter','Type','V']);
    const app=timestamp.Prop_Build.entries.App.entries;
    const name=app.Name.value;
    if (archived) {
      assert.equal(hash(name),'26491657a29d541bddc7ab47f0b77d7039872e7ccf4e74e98ef758b440cc5c60');
      assert.equal(app.REx,'0.5.0');
    } else assert.equal(name,'Mokrew.PDF');
    assert.deepEqual(timestamp.Prop_Build,d({ App:d({ Name:n(name), REx:archived?'0.5.0':packageVersion, OS:[operatingSystem()] }) }));
    const marker=Buffer.from('/Prop_Build << /App << /Name /'+name+' ');
    assert.ok(signatureRow(model,row).covered.includes(marker));
    return marker;
  }

  async function verifyEntry(item, endpoint) {
    const input = join(fixtures, item.file);
    const bytes = readFileSync(input);
    const before = parsePdfDocumentModel(bytes);
    const source = await inspectPdfSignatures(before, options);
    const rows = source.entries.filter(row => row.reference);
    assert.equal(before.header.version, item.version);
    assert.equal(rows.length, 2);
    assert.ok(rows.every(row => row.integrity === 'valid' && row.attachedToCurrentField));
    assert.equal(rows[1].timestamp.status, 'trusted');
    if (item.provenance) {
      const marker=assertTimestampProvenance(before,rows[1],!generated);
      const tampered=Buffer.from(bytes);
      const markerStart=tampered.indexOf(marker,before.objectSources.get(rows[1].reference).offset);
      assert.ok(markerStart>=0 && markerStart + marker.length < rows[1].byteRange[1]);
      tampered[markerStart + marker.indexOf('/Name /') + 7]=0x46;
      const report=await inspectPdfSignatures(parsePdfDocumentModel(tampered),options);
      assert.equal(report.entries.find(row=>row.kind==='timestamp').integrity,'invalid');
    }
    if (item.certification) {
      assert.equal(rows[0].permission, 1);
      assert.equal(rows[0].changeScope.status, 'unchanged');
    } else {
      assert.deepEqual(source.validationStore.counts, { certificates: 3, crls: 1, ocsp: 1 });
      assert.equal(source.validationStore.malformed, 0);
      assert.equal(source.validationStore.vri.length, 1);
      assert.equal((await inspectPdfSignatures(before, { ...options, evidenceNow: new Date(rows[1].timestamp.date) }))
        .entries[0].validationEvidence.status, 'applicable');
      if (item.evidence === 'TS') {
        assert.equal(rows[0].validationIndexTimestamp?.status, 'trusted');
        assert.equal(rows[0].validationEvidence.timeSource, 'validation-index');
        const store = before.resolve(before.catalog.entries.DSS).entries;
        const [indexRef] = Object.values(before.resolve(store.VRI).entries);
        const index = before.resolve(indexRef).entries;
        const conflict = parsePdfDocumentModel(createPdfIncrementalUpdate(before, { objects: [
          { ref: indexRef, value: d({ ...index, TU: 'D:20261203000000Z' }) },
        ] }));
        const report = await inspectPdfSignatures(conflict, options);
        assert.equal(report.entries[0].validationIndexTimestamp?.status, 'invalid');
        assert.notEqual(report.entries[0].validationEvidence.timeSource, 'validation-index');
      } else {
        assert.match(source.validationStore.vri[0].updated, /^D:\d{14}Z$/u);
        assert.equal(rows[0].validationIndexTimestamp, undefined);
      }
    }
    assert.equal((await pdfSigningTargets(bytes)).canTimestamp, true);
    const previous = rows.map((row, i) => checkIndependent(before, row, item.version + '-' + (item.evidence ?? 'cert') + '-source-' + i));
    const nativeSaved = Buffer.from(await appendPdfDocumentTimestamp(bytes, endpoint, fetch, packageVersion));
    const after = parsePdfDocumentModel(nativeSaved);
    const reopenedRows = (await inspectPdfSignatures(after, options)).entries.filter(row => row.reference);
    assert.equal(reopenedRows.length, 3);
    assert.ok(nativeSaved.subarray(0, bytes.length).equals(bytes));
    assert.equal(after.header.version, before.header.version);
    assert.equal(reopenedRows[2].timestamp.status, 'trusted');
    if (item.provenance) {
      assertTimestampProvenance(after,reopenedRows[1],!generated);
      assertTimestampProvenance(after,reopenedRows[2],false);
    }
    assert.equal(reopenedRows[2].name, 'Document timestamp 2');
    if (item.certification) assert.equal(reopenedRows[0].changeScope.status, 'unchanged');
    assert.ok(reopenedRows.every(row => row.integrity === 'valid'));
    const reopened = join(output, item.file.replace('.pdf', '-native-reopened.pdf'));
    writeFileSync(reopened, nativeSaved);
    const roundtrip = reopenedRows.map((row, i) => checkIndependent(after, row, item.version + '-' + (item.evidence ?? 'cert') + '-reopened-' + i,i===rows.length?root:archiveRoot));
    assert.deepEqual(roundtrip.slice(0, previous.length), previous);
    const expectedDigest = signatureRow(after, reopenedRows[2]);
    assert.equal(requests.at(-1), hash(expectedDigest.covered));
    const [sourceRaster, reopenedRaster] = await Promise.all([
      raster(input, bytes, item.file + '-source'), raster(reopened, nativeSaved, item.file + '-reopened'),
    ]);
    assert.deepEqual(reopenedRaster, sourceRaster);
    return { source: input, sourceSha256: hash(bytes), reopened, reopenedSha256: hash(nativeSaved), status: 'verified',
      pages: 1, version: item.version, sourceRender: sourceRaster, reopenedRender: reopenedRaster, timestampCount: 2 };
  }

  async function verifyReaderRights(file, digest, endpoint) {
    const input = join(fixtures, file);
    const bytes = readFileSync(input);
    assert.equal(hash(bytes), digest);
    const before = parsePdfDocumentModel(bytes);
    const originalReport = await inspectPdfSignatures(before, options);
    const rights = originalReport.entries.find(row => row.kind === 'usage-rights');
    assert.equal(rights?.integrity, 'valid');
    assert.equal(rights.trust, 'untrusted', 'Public compatibility does not grant Adobe rights');
    assert.equal(rights.usageRights.version, '2.2');
    assert.deepEqual(Object.keys(rights.usageRights.permissions).sort(), ['Annots', 'Document', 'EF', 'Form', 'Signature']);
    assert.match(rights.certificate.subject, /ARE Production V8\.1/u);
    const originalScope = checkIndependent(before, rights, file + '-source-rights');
    const targets = await pdfSigningTargets(bytes);
    assert.equal(targets.canTimestamp, true);
    assert.equal(targets.fields.length, 0, 'Native edit does not derive permissions from Adobe rights');
    const changed = Buffer.from(bytes);
    const signedText = changed.indexOf('ARE Production');
    assert.ok(signedText > 0 && signedText < rights.byteRange[1]);
    changed[signedText] ^= 1;
    const requestCount = requests.length;
    await assert.rejects(appendPdfDocumentTimestamp(changed, endpoint, fetch, packageVersion), /无法验证 PDF 现有 Reader 扩展签名/u);
    assert.equal(requests.length, requestCount);
    const nativeSaved = Buffer.from(await appendPdfDocumentTimestamp(bytes, endpoint, fetch, packageVersion));
    assert.deepEqual(nativeSaved.subarray(0, bytes.length), bytes);
    const after = parsePdfDocumentModel(nativeSaved);
    const reopened = join(output, file.replace('.pdf', '-native-reopened.pdf'));
    writeFileSync(reopened, nativeSaved);
    const reopenedReport = await inspectPdfSignatures(after, options);
    const oldRight = reopenedReport.entries.find(row => row.reference === rights.reference);
    const stamp = reopenedReport.entries.find(row => row.kind === 'timestamp');
    assert.deepEqual(oldRight.usageRights, rights.usageRights);
    assert.equal(oldRight.integrity, 'valid');
    assert.equal(oldRight.trust, rights.trust);
    assert.equal(stamp.timestamp.status, 'trusted');
    assert.equal(checkIndependent(after, oldRight, file + '-reopened-rights'), originalScope);
    checkIndependent(after, stamp, file + '-reopened-timestamp',root);
    const { Fields: oldFields, ...oldForm } = before.resolve(before.catalog.entries.AcroForm).entries;
    const { Fields: newFields, ...newForm } = after.resolve(after.catalog.entries.AcroForm).entries;
    assert.deepEqual(before.resolve(oldForm.XFA), after.resolve(newForm.XFA));
    assert.deepEqual(newForm, {...oldForm, SigFlags: oldForm.SigFlags | 3});
    assert.deepEqual(newFields.slice(0, -1), before.resolve(oldFields));
    assert.deepEqual(after.resolve(after.catalog.entries.Perms), before.resolve(before.catalog.entries.Perms));
    assert.deepEqual(after.resolve(after.catalog.entries.Extensions).entries.ADBE, before.resolve(before.catalog.entries.Extensions).entries.ADBE);
    const pages = before.getPages().length;
    assert.equal(after.getPages().length, pages);
    const render = [];
    for (let page = 0; page < pages; page++) {
      const [sourceRaster, reopenedRaster] = await Promise.all([
        raster(input, bytes, file + '-source-' + page, page, true), raster(reopened, nativeSaved, file + '-reopened-' + page, page, true),
      ]);
      assert.deepEqual(reopenedRaster, sourceRaster);
      render.push(sourceRaster);
    }
    return { source: input, sourceSha256: hash(bytes), reopened, reopenedSha256: hash(nativeSaved), status: 'verified',
      pages, version: '1.7', render, usageRights: rights.usageRights };
  }

  try {
    mkdirSync(fixtures, { recursive: true });
    mkdirSync(output, { recursive: true });
    server.listen(0, '127.0.0.1');
    await once(server, 'listening');
    const endpoint = 'https://127.0.0.1:' + server.address().port + '/timestamp';
    if (generated) {
      const pfxFile = join(stage, 'only-for-fixture.p12');
      const password = 'synthetic-only-test-archive';
      run(openssl, ['pkcs12', '-export', '-in', signer.pem, '-inkey', signer.key,
        '-certfile', root, '-out', pfxFile, '-passout', 'pass:' + password]);
      const identity = new X509Certificate(readFileSync(signer.pem)).fingerprint256;
      const pfx = readFileSync(pfxFile);
      for (const entry of fixturesMeta) {
        const original = pageSource(entry);
        const targets = await pdfSigningTargets(original);
        assert.equal(targets.canTimestamp, true);
        const signed = await signPdf(original, pfx, password, { fieldId: targets.fields[0].id, fingerprint: identity,
          kind: entry.certification ? 'certification' : 'approval', ...(entry.certification ? { permission: 1 } : {}) });
        const ready = entry.evidence ? await makeDss(signed, entry.evidence, reply) : signed;
        const archive = await appendPdfDocumentTimestamp(ready, endpoint, fetch, packageVersion);
        writeFileSync(join(fixtures, entry.file), archive);
      }
      pfx.fill(0);
      writeFileSync(join(fixtures, 'fixture-archive-root.pem'), readFileSync(root));
    }
    {
      const results = [];
      for (const entry of fixturesMeta) results.push(await verifyEntry(entry, endpoint));
      if (government) {
        const [record]=JSON.parse(readFileSync(join(fixtures,'official-sources.json'),'utf8'));
        assert.equal(record.file,official);
        results.push(await verifyReaderRights(official,record.sha256,endpoint));
      }
      const treeLock=buildId();
      writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({
        summary: { treeLock, files: results.length, verified: results.length, unverified: 0 }, results,
      }, null, 2) + '\n');
      console.log('Verified signed native revisions and independent CMS, RFC 3161 and page rendering for ' + results.length + ' documents.');
    }
  } finally {
    await new Promise(resolve => server.close(resolve));
  }
}
