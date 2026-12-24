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
import { execFileSync, spawn } from 'node:child_process';
import { createHash, X509Certificate } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { canvas as surfaceKit, environmentBonds } from './support/raster.mjs';
import { fromBER, OctetString } from 'asn1js';
import { installed, buildId } from '../document-check.mjs';
import { engine, out } from './support/runtime.mjs';
import { archive } from './support/arlington-fixtures.mjs';
import { openssl, withSigningFixture } from './support/identity.mjs';

const { createCanvas, DOMMatrix, Image } = surfaceKit;
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { effectivePdfVersion } = await installed('document/dist/pdf/document/pdfVersion.js');
const { pdfSignatureCoverage } = await engine('document/pdfSignatureCoverage');
const { derContents } = await engine('document/pdfSignatureAsn1');
const { inspectPdfSignatures, openPdfSignedRevision } = await engine('document/pdfSignatureInspection');
const { preparePdfSigningDraft, signingByteRangePlaceholders } = await engine('editing/pdfSigningDraft');
const { pdfSigningTargets, signPdf } = await engine('editing/pdfSigning');
const { pdfDict: dict, pdfName: name, pdfRef: ref, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { createPdfPreviewDocumentSource } = await engine('pdfEngine');
const {pdfHelveticaWinAnsiWidths}=await engine('font/pdfFontMetrics');
const {pdfPredefinedEncodingNames}=await engine('font/pdfStandardEncodingTables');
const { renderPdfPageToCanvas } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const { create: createPdfFormat } = await installed('growth.document.pdf/dist/format.js');

const groups = [
  ['arlington-legacy-signatures', 'approval'],
  ['arlington-signature-field-flags', 'standalone-field'],
  ['arlington-v002-legacy-build', 'legacy-build'],
  ['arlington-v002-signature-requirements', 'signature-requirements'],
];
await withSigningFixture(async work => {
  for (const [group,kind] of groups) {
    await check(work,group,kind,false);
    await check(work,group,kind,true);
  }
});

async function check(work,group,fixtureGroup,generated) {
  const output=join(out,generated?'generated-check':'registered-check',group);
  const root = join(work, 'root.pem');
  const privateKey = join(work, 'signer.key');
  const signer = join(work, 'signer.pem');
  const identity = new X509Certificate(readFileSync(signer));
  const toPdfBytes = data => ({ kind: 'hex-bytes', data });
  const digest = (bytes, algorithm = 'sha256') => createHash(algorithm).update(bytes).digest();
  const hex = bytes => digest(bytes).toString('hex');
  // The public historical test CA need not own the new approval key.
  const doRun = (command, args) => execFileSync(command, args, { stdio: ['ignore', 'pipe', 'pipe'], timeout: 15000 });
  const ssl = args => doRun(openssl, args);
  const browserRuntime = { window: { DOMException, DOMMatrix, Image }, document: { createElement: () => createCanvas(1, 1) } };

  const legacyBuild=fixtureGroup==='legacy-build';
  const signatureRequirements=fixtureGroup==='signature-requirements';
  const editions = legacyBuild ? [
    {file:'pdf14-harbor-approval-legacy-build.pdf',digest:'sha1',rsa:true,singleCert:true,version:'1.4'},
  ] : signatureRequirements ? [
    {file:'pdf20-harbor-certified-requirements.pdf',digest:'sha256',rsa:false,version:'2.0'},
  ] : fixtureGroup === 'standalone-field' ? [
    { file: 'pdf17-separate-signature-fields.pdf', digest: 'sha256', rsa: true, standalone: true },
  ] : [
    { file: 'pdf17-rsa-cert-single-sha1.pdf', digest: 'sha1', rsa: true, singleCert: true },
    { file: 'pdf17-rsa-cert-array-sha256.pdf', digest: 'sha256', rsa: true, singleCert: false },
    { file: 'pdf17-pkcs7-encapsulated-sha1.pdf', digest: 'sha256', rsa: false },
  ];

  const fixtures=generated ? join(out,'generated',group) :
    archive(group,'fixture-legacy-root.pem',...editions.map(edition=>edition.file));
  const archiveRoot=join(fixtures,'fixture-legacy-root.pem');
  const options = { trustAnchors: generated ? [readFileSync(root,'utf8')] :
    [readFileSync(archiveRoot,'utf8'),readFileSync(root,'utf8')] };

  function unsignedTemplate(edition, chain, capacity) {
    const resources = dict({ Font: dict({ F1: ref(5) }) });
    const stream = (operators, fields) => pdfStream(Buffer.from(operators), fields);
    const content = 'q 1 g 0 0 440 284 re f .16 .29 .45 rg 23 194 394 61 re f ' +
      '1 g BT /F1 24 Tf 39 217 Td (Harbor contract archive) Tj ET ' +
      '.14 .25 .35 rg BT /F1 12 Tf 39 151 Td (Revision 7: Lower wharf scope and inspection plan) Tj ET Q';
    const review = 'q .10 .45 .39 rg 0 0 199 57 re f 1 g BT /F1 12 Tf 14 24 Td (Original approval) Tj ET Q';
    const next = 'q .94 .96 .98 rg 0 0 148 57 re f .18 .28 .44 rg 0 0 148 57 re S ' +
      'BT /F1 11 Tf 13 24 Td (Archive review) Tj ET Q';
    const field = (label, bounds, appearance, signature = {}) => dict({
      Type: name('Annot'), Subtype: name('Widget'), FT: name('Sig'), T: label, P: ref(3), Rect: bounds,
      F: 4, AP: dict({ N: ref(appearance) }), ...signature,
    });
    const separateField = (label, widget, flags, signature = {}) => dict({ FT: name('Sig'), T: label, Ff: flags,
      Kids: [ref(widget)], ...signature });
    const separateWidget = (parent, bounds, appearance) => dict({ Type: name('Annot'), Subtype: name('Widget'), Parent: ref(parent),
      P: ref(3), Rect: bounds, F: 4, AP: dict({ N: ref(appearance) }) });
    const annotationRefs = edition.standalone ? [ref(13), ref(14)] : [ref(6), ref(7)];
    const appearance = (drawing, width) => stream(drawing, {
      Type: name('XObject'), Subtype: name('Form'), FormType: 1, BBox: [0, 0, width, 57], Resources: resources,
    });
    const subfilter = signatureRequirements ? 'adbe.pkcs7.detached' : edition.rsa ? 'adbe.x509.rsa_sha1' : 'adbe.pkcs7.sha1';
    const requirements=['DigSig','DigSigMDP','DigSigValidation'].map(S=>dict({
      Type:name('Requirement'),S:name(S),V:name('2.0'),DigSig:ref(11),Penalty:15,
    }));
    const scripts=dict({Type:name('Requirement'),S:name('EnableJavaScripts'),V:name('2.0'),Penalty:10,
      RH:dict({Type:name('ReqHandler'),S:name('JS'),Script:'CompatibilityInformation'})});
    const baseFont={Type:name('Font'),Subtype:name('Type1'),BaseFont:name('Helvetica'),Encoding:name('WinAnsiEncoding')};
    return createPdfFile([
      dict({
        Type: name('Catalog'), Pages: ref(2), AcroForm: ref(10),
        ...(signatureRequirements ? {Perms:dict({DocMDP:ref(11)}),Requirements:[...requirements,scripts],
          Names:dict({JavaScript:dict({Names:['CompatibilityInformation',ref(14)]})})} :
          legacyBuild ? {} : {Extensions:dict({ESIC:dict({BaseVersion:name('1.7'),ExtensionLevel:2})})}),
      }),
      dict({ Type: name('Pages'), Count: 1, Kids: [ref(3)] }),
      dict({ Type: name('Page'), Parent: ref(2), MediaBox: [0, 0, 440, 284], Resources: resources, Contents: ref(4), Annots: annotationRefs }),
      stream(content, {}),
      dict({...baseFont,...(signatureRequirements ? {FirstChar:32,LastChar:255,FontDescriptor:ref(13),
        Widths:pdfHelveticaWinAnsiWidths(pdfPredefinedEncodingNames.WinAnsiEncoding)} : {})}),
      edition.standalone ? separateField('Original approval', 13, 1, { V: ref(11) }) : field('Original approval', [39, 48, 238, 105], 8, { V: ref(11) }),
      edition.standalone ? separateField('Archive review', 14, 0) : field('Archive review', [256, 48, 404, 105], 9),
      appearance(review, 199),
      appearance(next, 148),
      dict({ Fields: [ref(6), ref(7)], SigFlags: 3 }),
      dict({
        Type: name('Sig'), Filter: name('Adobe.PPKLite'), SubFilter: name(subfilter),
        ...(legacyBuild ? {R:4,ADBE_Build:'Synthetic archive test build 4.0'} : {V:0}),
        Name: 'Synthetic PDF test signer', Location: 'Harbor archive workroom',
        Reason: 'Verifies the original lower-wharf inspection approval',
        ContactInfo: 'Archive team extension 204',
        M: 'D:' + new Date().toISOString().slice(0, 19).replace(/\D/gu, '') + 'Z',
        ...(edition.rsa ? { Cert: edition.singleCert ? chain[0] : chain } : {}),
        ...(signatureRequirements ? {Reference:[dict({Type:name('SigRef'),TransformMethod:name('DocMDP'),
          TransformParams:dict({Type:name('TransformParams'),P:2,V:name('1.2')})})]} : {}),
        Contents: toPdfBytes(Buffer.alloc(capacity)), ByteRange: signingByteRangePlaceholders,
      }),
      dict({ Title: 'Harbor contract archive', Creator: 'mokrew PDF test fixture' }),
      ...(edition.standalone ? [separateWidget(6, [39, 48, 238, 105], 8), separateWidget(7, [256, 48, 404, 105], 9)] : []),
      ...(signatureRequirements ? [dict({Type:name('FontDescriptor'),FontName:name('Helvetica'),Flags:32,
        FontBBox:[-166,-225,1000,931],ItalicAngle:0,Ascent:718,Descent:-207,CapHeight:718,StemV:88}),
        dict({Type:name('Action'),S:name('JavaScript'),JS:'void 0;'})] : []),
    ].map((value, index) => ({ ref: ref(index + 1), value })), ref(1), ref(12), edition.version ?? '1.7');
  }

  function generate(edition, work) {
    const chain = [identity, new X509Certificate(readFileSync(root))].map(certificate => toPdfBytes(certificate.raw));
    const capacity = edition.rsa ? 512 : 8192;
    const bytes = unsignedTemplate(edition, chain, capacity);
    const draft = preparePdfSigningDraft(parsePdfDocumentModel(bytes), '11 0', capacity);
    const input = join(work, 'sign-input');
    const covered = Buffer.concat(draft.parts);
    writeFileSync(input, edition.rsa || signatureRequirements ? covered : digest(covered, 'sha1'));
    const signature = edition.rsa
      ? new OctetString({ valueHex: Uint8Array.from(ssl(['dgst', '-' + edition.digest, '-sign', privateKey, input])) }).toBER(false)
      : ssl(['cms', '-sign', '-binary', ...(signatureRequirements?[]:['-nodetach']), '-md', edition.digest, '-in', input, '-signer', signer,
        '-inkey', privateKey, '-certfile', root, '-outform', 'DER']);
    draft.write(Buffer.from(signature));
    writeFileSync(join(fixtures, edition.file), bytes);
  }

  function checkIndependent(model, signature, edition, work) {
    const range = pdfSignatureCoverage(model, signature.reference, signature.byteRange);
    assert.ok(range);
    const covered = Buffer.concat([model.originalBytes.subarray(0, range.byteRange[1]),
      model.originalBytes.subarray(range.byteRange[2], range.end)]);
    const encoded = derContents(range.contents, edition.rsa ? 0x04 : 0x30);
    assert.ok(encoded);
    const bytesFile = join(work, 'covered-bytes');
    const signatureFile = join(work, 'signature-data');
    writeFileSync(bytesFile, covered);
    if (edition.rsa) {
      const publicKey = join(work, 'signer-pub.pem');
      const wrapped = fromBER(encoded).result;
      assert.ok(wrapped instanceof OctetString);
      writeFileSync(signatureFile, Buffer.from(wrapped.getValue()));
      const cert=model.resolve(model.objects.get(signature.reference).value.entries.Cert);
      const leaf=new X509Certificate(Buffer.from(Array.isArray(cert)?cert[0]:cert,'latin1'));
      assert.ok(leaf.verify(new X509Certificate(readFileSync(archiveRoot)).publicKey));
      writeFileSync(publicKey,leaf.publicKey.export({type:'spki',format:'pem'}));
      assert.match(ssl(['dgst', '-' + edition.digest, '-verify', publicKey, '-signature', signatureFile, bytesFile]).toString(), /Verified OK/u);
    } else {
      writeFileSync(signatureFile, encoded);
      assert.deepEqual(ssl(['cms', '-verify', '-binary', '-inform', 'DER', '-in', signatureFile, '-CAfile', archiveRoot, '-purpose', 'any',
        ...(signatureRequirements?['-content',bytesFile]:[])]),signatureRequirements ? covered : digest(covered,'sha1'));
    }
    return hex(covered);
  }

  async function render(path, bytes, prefix) {
    const document = createPdfPreviewDocumentSource(path, bytes, { environmentBonds });
    const { pages, renderResources } = await document.createPreviewSnapshot(id => id, { pageOffset: 0, pageLimit: 1 });
    assert.equal(pages.length, 1);
    const canvas = createCanvas(1, 1);
    await renderPdfPageToCanvas({ canvas, page: pages[0], renderResources, scale: 1, browserRuntime, sharedImageCache: new Map() });
    const images = {
      echo: canvas.toBuffer('image/png'),
      poppler: doRun(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm', ['-r', '72', '-png', '-f', '1', '-l', '1', '-singlefile', path]),
    };
    for (const [renderer, raster] of Object.entries(images)) {
      const image = new Image();
      image.src = raster;
      const surface = createCanvas(image.width, image.height);
      const ctx = surface.getContext('2d');
      ctx.drawImage(image, 0, 0);
      const pixel = (x, y) => ctx.getImageData(x, y, 1, 1).data;
      assert.ok(pixel(310, 42)[2] > pixel(310, 42)[0] + 48, renderer + ' page heading');
      assert.ok(pixel(48, 194)[1] > pixel(48, 194)[0] + 60, renderer + ' original signature appearance');
      writeFileSync(join(output, prefix + '-' + renderer + '.png'), raster);
    }
    return Object.fromEntries(Object.entries(images).map(([renderer, raster]) => [renderer, hex(raster)]));
  }

  async function verify(edition, pfx, password, work) {
    const source = join(fixtures, edition.file);
    const bytes = readFileSync(source);
    const model = parsePdfDocumentModel(bytes);
    const report = await inspectPdfSignatures(model, options);
    const original = report.entries.find(row => row.integrity !== 'unsigned');
    assert.deepEqual([effectivePdfVersion(model), original.scheme, original.integrity, original.trust, original.digest],
      [edition.version ?? '1.7', signatureRequirements ? 'cms-detached' : 'legacy', 'valid', 'trusted', edition.digest]);
    assert.equal((await inspectPdfSignatures(model, { trustAnchors: [] })).entries[0].trust, 'untrusted');
    const oldBytes = checkIndependent(model, original, edition, work);
    const changed = Buffer.from(bytes);
    const i = changed.indexOf('Lower wharf');
    assert.ok(i > 0 && i < original.byteRange[1]);
    changed[i] ^= 1;
    const invalid = (await inspectPdfSignatures(parsePdfDocumentModel(changed), options)).entries[0];
    assert.equal(invalid.integrity, 'invalid');
    assert.equal((await pdfSigningTargets(changed)).fields.length, 0);
    if (legacyBuild || signatureRequirements) {
      const engine=createPdfFormat({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
      const open=(id,bytes)=>engine.open({id,name:edition.file,bytes,history:[],cursor:0,cleanCursor:0});
      try {
        await open('archived',bytes);
        assert.throws(()=>engine.editable('archived'),/仅可预览/u);
        const saved=Buffer.from(await engine.serialize('archived',true));
        assert.deepEqual(saved,bytes);
        const reopened=join(output,edition.file.replace('.pdf','-native-reopened.pdf'));
        writeFileSync(reopened,saved);
        const modelAfter=parsePdfDocumentModel(saved);
        const after=(await inspectPdfSignatures(modelAfter,options)).entries[0];
        assert.equal(after.integrity,'valid');
        const signature=modelAfter.objects.get(after.reference).value.entries;
        if (legacyBuild) assert.deepEqual([signature.R,signature.ADBE_Build],[4,'Synthetic archive test build 4.0']);
        assert.equal(checkIndependent(modelAfter,after,edition,work),oldBytes);
        await open('reopened',saved);
        const before=await engine.project('archived',{page:1}), next=await engine.project('reopened',{page:1});
        assert.deepEqual(next.catalogResources.requirements,before.catalogResources.requirements);
        if (signatureRequirements) {
          const declarations=next.catalogResources.requirements;
          assert.deepEqual(declarations.slice(0,3).map(entry=>[entry.type,entry.version,entry.signature.subFilter]),[
            ['DigSig','2.0','adbe.pkcs7.detached'],['DigSigMDP','2.0','adbe.pkcs7.detached'],
            ['DigSigValidation','2.0','adbe.pkcs7.detached'],
          ]);
          assert.deepEqual([declarations[3].type,declarations[3].version,declarations[3].penalty,declarations[3].handlers[0].script],
            ['EnableJavaScripts','2.0',10,'CompatibilityInformation']);
          assert.equal(modelAfter.resolve(modelAfter.resolve(modelAfter.catalog.entries.Perms).entries.DocMDP).entries.Reference[0].entries.TransformParams.entries.P,2);
        }
        const rasters=await render(source,bytes,'historical-source');
        assert.deepEqual(await render(reopened,saved,'historical-reopened'),rasters);
        return {source,sourceSha256:hex(bytes),reopened,reopenedSha256:hex(saved),version:edition.version,pages:1,status:'verified',
          save:'native read-only Save As',rasters,signatureIntegrity:after.integrity,
          ...(legacyBuild ? {legacyBuild:{R:signature.R,ADBE_Build:signature.ADBE_Build}} : {requirements:next.catalogResources.requirements})};
      } finally { await engine.release(); }
    }

    const targets = await pdfSigningTargets(bytes);
    const field = targets.fields.find(item => item.label === 'Archive review');
    assert.ok(field);
    const saved = Buffer.from(await signPdf(bytes, pfx, password, { fieldId: field.id, kind: 'approval', fingerprint: identity.fingerprint256 }));
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    const reopened = join(output, edition.file.replace('.pdf', '-native-reopened.pdf'));
    writeFileSync(reopened, saved);
    const revised = parsePdfDocumentModel(readFileSync(reopened));
    const revisedReport = await inspectPdfSignatures(revised, options);
    assert.deepEqual(revisedReport.entries.map(row => [row.name, row.scheme, row.integrity, row.trust, row.laterRevisions]), [
      ['Original approval', 'legacy', 'valid', 'trusted', 1],
      ['Archive review', 'cades', 'valid', 'trusted', 0],
    ]);
    const [old, modern] = revisedReport.entries;
    const newRange = pdfSignatureCoverage(revised, modern.reference, modern.byteRange);
    const newContents = join(work, 'new-signature.der');
    const newSignedBytes = join(work, 'new-covered-bytes');
    writeFileSync(newContents, derContents(newRange.contents));
    writeFileSync(newSignedBytes, Buffer.concat([saved.subarray(0, modern.byteRange[1]), saved.subarray(modern.byteRange[2], newRange.end)]));
    ssl(['cms', '-verify', '-binary', '-inform', 'DER', '-in', newContents, '-content', newSignedBytes, '-CAfile', root, '-purpose', 'any']);
    assert.equal(checkIndependent(revised, old, edition, work), oldBytes);
    assert.deepEqual(revised.objects.get(old.reference).value, model.objects.get(original.reference).value);
    if (edition.standalone) {
      assert.equal(revised.resolve(ref(6)).entries.Ff, 1);
      assert.equal(revised.resolve(ref(7)).entries.Ff, 0);
      for (const id of [13, 14]) assert.deepEqual(revised.resolve(ref(id)), model.resolve(ref(id)));
    }
    const earlier = await openPdfSignedRevision(revised, old.reference, old.revision);
    assert.deepEqual(earlier.model.originalBytes, bytes);
    const suffix = edition.file.replace('.pdf', '');
    const beforeRaster = await render(source, bytes, suffix + '-source');
    assert.deepEqual(await render(reopened, saved, suffix + '-reopened'), beforeRaster);
    return { source, sourceSha256: hex(bytes), reopened, reopenedSha256: hex(saved), version: '1.7', pages: 1, status: 'verified',
      subFilter: original.subFilter, signatureDigest: edition.digest, originalCoveredSha256: oldBytes, rasters: beforeRaster,
      nextSignature: modern.subFilter, changedSignedBytesRejected: true };
  }

  mkdirSync(output,{recursive:true});
  if (generated) {
    mkdirSync(fixtures,{recursive:true});
    for (const edition of editions) generate(edition, work);
    writeFileSync(join(fixtures,'fixture-legacy-root.pem'),readFileSync(root));
  }
  const password = 'synthetic-only-legacy-signatures';
  const pfx = ssl(['pkcs12', '-export', '-in', signer, '-inkey', privateKey, '-certfile', root, '-passout', 'pass:' + password]);
  const results = [];
  try {
    for (const edition of editions) results.push(await verify(edition, pfx, password, work));
  } finally {
    pfx.fill(0);
  }
  const treeLock = buildId();
  writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({
    summary: { treeLock, files: results.length, verified: results.length, unverified: 0 }, results,
  }, null, 2) + '\n');
  console.log('Verified legacy PDF signatures, independent OpenSSL verification, same-frame rendering, and native approval save/reopen.');
}
