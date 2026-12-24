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
import { X509Certificate } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { canvas as surfaceKit, environmentBonds } from './support/raster.mjs';
import { installed, buildId } from '../document-check.mjs';
import { engine, out, sha as digest } from './support/runtime.mjs';
import { archive } from './support/arlington-fixtures.mjs';
import { openssl, withSigningFixture } from './support/identity.mjs';

const { createCanvas, DOMMatrix, Image, loadImage } = surfaceKit;
const { writePdfWithFullCrossReference } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { inspectPdfSignatures } = await engine('document/pdfSignatureInspection');
const { derContents } = await engine('document/pdfSignatureAsn1');
const { pdfSignatureCoverage } = await engine('document/pdfSignatureCoverage');
const { preparePdfSigningDraft, signingByteRangePlaceholders } = await engine('editing/pdfSigningDraft');
const { openPdf2CertifiedAnnotationSession, createPdf2DocumentSession } = await engine('editing/pdfDocumentSession');
const { createPdfPreviewDocumentSource, readPdfDocumentBuffer } = await engine('pdfEngine');
const { renderPdfPageToCanvas } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const run = (bin, args) => execFileSync(bin, args, { stdio: ['ignore', 'pipe', 'pipe'], timeout: 18000 });
const sha = digest;
const name = value => ({ kind: 'name', value });
const dict = entries => ({ kind: 'dict', entries });
const stream = (data, entries = {}) => ({ kind: 'stream', data: Buffer.from(data), dict: dict(entries) });
const ref = objectNumber => ({ kind: 'ref', objectNumber, generationNumber: 0 });
const sourceName = 'pdf20-certified-release-inspection.pdf';
const rootName = 'fixture-signing-root.pem';
const appearance = [24, 44, 264, 94];
const inkArea = [302, 109, 445, 210];
const zeros = [
  'JavaScriptActions', 'LaunchActions', 'URIActions', 'MovieActions', 'SoundActions', 'HideAnnotationActions',
  'GoToRemoteActions', 'AlternateImages', 'ExternalStreams', 'TrueTypeFonts', 'ExternalRefXobjects', 'ExternalOPIdicts',
  'DevDepGS_OP', 'DevDepGS_HT', 'DevDepGS_TR', 'DevDepGS_UCR', 'DevDepGS_BG', 'DevDepGS_FL',
];

function author(scratch, fixtures) {
  const rootCert = join(scratch, 'root.pem');
  const leafCert = join(scratch,'signer.pem');
  const leafKey = join(scratch,'signer.key');
  const subject = new X509Certificate(readFileSync(leafCert)).subject.replace(/^CN=/u,'');
  const signatureDate = 'D:' + new Date().toISOString().slice(0,19).replace(/\D/gu,'') + 'Z';
  const rootDer = new X509Certificate(readFileSync(rootCert)).raw;
  const leafDer = new X509Certificate(readFileSync(leafCert)).raw;
  const certification = ref(9);
  const requirement = (subtype, penalty) => dict({ Type: name('Requirement'), S: name(subtype),
    RH: [dict({ Type: name('ReqHandler'), S: name('NoOp') })], Penalty: penalty, DigSig: certification });
  const values = [
    dict({ Type: name('Catalog'), Pages: ref(2), Lang: 'en', AcroForm: dict({ Fields: [ref(6)], SigFlags: 3 }),
      Perms: dict({ DocMDP: certification }), Legal: ref(10), Requirements: ref(11), DSS: ref(14) }),
    dict({ Type: name('Pages'), Count: 1, Kids: [ref(3)] }),
    dict({ Type: name('Page'), Parent: ref(2), MediaBox: [0, 0, 480, 320], Resources: dict({ Font: dict({ F: ref(5) }) }),
      Contents: ref(4), Annots: [ref(6)] }),
    stream('q 1 g 0 0 480 320 re f .10 .20 .32 rg 0 236 480 84 re f 1 g BT /F 23 Tf 24 270 Td (Release inspection record) Tj ET ' +
      '.10 .20 .32 rg BT /F 13 Tf 24 205 Td (Gate C: establish a signed review baseline.) Tj 0 -24 Td (The field below records the inspection certificate.) Tj ET ' +
      '.82 .87 .9 RG 1 w 24 153 m 456 153 l S 24 108 m 456 108 l S Q'),
    dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Courier'), Encoding: name('WinAnsiEncoding'),
      FirstChar: 32, LastChar: 126, Widths: Array(95).fill(600), FontDescriptor: ref(15) }),
    dict({ Type: name('Annot'), Subtype: name('Widget'), FT: name('Sig'), T: 'Inspection certification',
      TU: 'Synthetic release inspection certificate', F: 4, P: ref(3), Rect: appearance, V: certification, AP: dict({ N: ref(7) }) }),
    stream('q .08 .32 .58 rg 0 0 240 50 re f 1 g BT /F 12 Tf 12 29 Td (SIGNED INSPECTION BASELINE) Tj 0 -16 Td (Comments permitted) Tj ET Q',
      { Type: name('XObject'), Subtype: name('Form'), BBox: [0, 0, 240, 50], Resources: dict({ Font: dict({ F: ref(5) }) }) }),
    dict({ Title: 'Release inspection record', Author: subject, CreationDate: signatureDate }),
    dict({ Type: name('Sig'), Filter: name('Adobe.PPKLite'), SubFilter: name('adbe.pkcs7.detached'),
      Name: subject, Location: 'Synthetic reference laboratory', ContactInfo: 'fixture@example.invalid',
      M: signatureDate, Reason: 'Certification and controlled annotation round-trip',
      Reference: [dict({ Type: name('SigRef'), TransformMethod: name('DocMDP'),
        TransformParams: dict({ Type: name('TransformParams'), P: 3, V: name('1.2') }) })],
      Prop_Build: dict({ App: dict({ Name: name('MokrewFixture'), OS: [process.platform], PreRelease: true, TrustedMode: false,
        REx: '1.0' }) }), ByteRange: signingByteRangePlaceholders, Contents: { kind: 'hex-bytes', data: Buffer.alloc(12000) } }),
    dict({ ...Object.fromEntries(zeros.map(key => [key, 0])), NonEmbeddedFonts: 1, Annotations: 1, OptionalContent: false,
      Attestation: 'One standard font and one signature widget occur in the signed original. The certificate is for local acceptance testing.' }),
    [requirement('DigSigMDP', 90), requirement('DigSigValidation', 100)],
    stream(rootDer), stream(leafDer), dict({ Type: name('DSS'), Certs: [ref(12), ref(13)] }),
    dict({ Type: name('FontDescriptor'), FontName: name('Courier'), Flags: 33, FontBBox: [-23, -250, 715, 805],
      ItalicAngle: 0, Ascent: 629, Descent: -157, CapHeight: 562, StemV: 51 }),
  ];
  const id = { kind: 'hex-bytes', data: Buffer.from(sha(rootDer).slice(0, 32), 'hex') };
  const bytes = writePdfWithFullCrossReference(values.map((value, index) => ({ ref: ref(index + 1), value })),
    { Root: ref(1), Info: ref(8), ID: [id, id] }, '2.0');
  const signed = parsePdfDocumentModel(bytes);
  const draft = preparePdfSigningDraft(signed, '9 0', 12000);
  const payload = join(scratch, 'covered.bin');
  const mime = join(scratch, 'covered.der');
  writeFileSync(payload, Buffer.concat(draft.parts));
  run(openssl, ['cms', '-sign', '-binary', '-in', payload, '-signer', leafCert, '-inkey', leafKey, '-certfile', rootCert,
    '-md', 'sha256', '-outform', 'DER', '-out', mime]);
  draft.write(readFileSync(mime));
  mkdirSync(fixtures, { recursive: true });
  writeFileSync(join(fixtures, sourceName), signed.originalBytes);
  writeFileSync(join(fixtures, rootName), readFileSync(rootCert));
  writeFileSync(join(fixtures, 'manifest.json'), JSON.stringify({ file: sourceName, sha256: sha(signed.originalBytes), version: '2.0',
    root: rootName, signedWith: run(openssl, ['version']).toString().trim(), source: 'Synthetic local certificate and fixture content' }, null, 2) + '\n');
}

const browserRuntime = { window: { Image, DOMException, DOMMatrix }, document: { createElement: () => createCanvas(1, 1) } };
const options = { environmentBonds };

async function raster(output,file, bytes, label) {
  const document = createPdfPreviewDocumentSource(file, bytes, options);
  const view = await document.createPreviewSnapshot(key => key, { pageOffset: 0, pageLimit: 1 });
  const canvas = createCanvas(1, 1);
  await renderPdfPageToCanvas({ canvas, page: view.pages[0], scale: 1, renderResources: view.renderResources, browserRuntime });
  writeFileSync(join(output, label + '-mokrew.png'), canvas.toBuffer('image/png'));
  const rasterBytes = run(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm', ['-r', '72', '-f', '1', '-l', '1', '-singlefile', '-png', file]);
  const picture = await loadImage(rasterBytes);
  const independent = createCanvas(picture.width, picture.height);
  independent.getContext('2d').drawImage(picture, 0, 0);
  writeFileSync(join(output, label + '-poppler.png'), rasterBytes);
  return { mokrew: canvas, poppler: independent };
}

function coloured(canvas, rect, predicate) {
  const [x, y, right, top] = rect;
  const pixels = canvas.getContext('2d').getImageData(x, canvas.height - top, right - x, top - y).data;
  let selected = 0;
  for (let index = 0; index < pixels.length; index += 4) {
    if (predicate(pixels[index], pixels[index + 1], pixels[index + 2])) selected++;
  }
  return selected;
}

function verifyCms(fixtures,output,file, model, row, type) {
  const covered = pdfSignatureCoverage(model, row.reference, row.byteRange);
  assert.ok(covered, file);
  const bytes = model.originalBytes;
  const payload = Buffer.concat([bytes.subarray(0, covered.byteRange[1]), bytes.subarray(covered.byteRange[2], covered.end)]);
  const disk = join(output, type + '-byte-range.bin');
  const cms = join(output, type + '-cms.der');
  const verified = join(output, type + '-verified.bin');
  writeFileSync(disk, payload);
  writeFileSync(cms, derContents(covered.contents));
  run(openssl, ['cms', '-verify', '-binary', '-inform', 'DER', '-in', cms, '-content', disk, '-CAfile',
    join(fixtures, rootName), '-purpose', 'any', '-out', verified]);
  assert.deepEqual(readFileSync(verified), payload);
  return sha(payload);
}

async function verify(fixtures,output) {
  mkdirSync(output, { recursive: true });
  const source = join(fixtures, sourceName);
  const original = readFileSync(source);
  const manifest = JSON.parse(readFileSync(join(fixtures, 'manifest.json'), 'utf8'));
  const roots = [readFileSync(join(fixtures, rootName), 'utf8')];
  const trust = { trustAnchors: roots, includeValidationEvidence: false };
  assert.equal(sha(original), manifest.sha256);
  const model = parsePdfDocumentModel(original);
  const { entries: [row] } = await inspectPdfSignatures(model, trust);
  assert.deepEqual([row.kind, row.integrity, row.trust, row.permission], ['certification', 'valid', 'trusted', 3]);
  const byteRangeSha256 = verifyCms(fixtures,output,source, model, row, 'source');
  const before = await raster(output,source, original, 'source');
  assert.throws(() => createPdf2DocumentSession(source, original), /Signed PDF editing is blocked/u);
  assert.equal(await openPdf2CertifiedAnnotationSession(source, original, { ...options, trustAnchors: [] }), undefined);
  const tainted = Buffer.concat([original, Buffer.from('\n% independent unsigned suffix\n')]);
  assert.equal(await openPdf2CertifiedAnnotationSession(source, tainted, { ...options, ...trust }), undefined);
  const session = await openPdf2CertifiedAnnotationSession(source, original, { ...options, ...trust });
  assert.ok(session?.certifiedAnnotationsOnly);
  let revised;
  const ink = { kind: 'pdf.addInkAnnotation', pageNumber: 1, inkList: [[308, 121, 329, 159, 347, 144, 386, 198, 431, 149]],
    width: 6, color: [.86, .095, .16], text: 'Reviewer follow-up on gate clearance' };
  try {
    assert.throws(() => session.apply({ kind: 'pdf.setMetadata', values: { Title: 'Unapproved content change' } }), /认证签名/u);
    assert.equal(session.apply(ink).changed, true);
    assert.equal(session.undo(), true);
    assert.deepEqual(Buffer.from(session.serialize()), original);
    assert.equal(session.redo(), true);
    revised = Buffer.from(session.save());
  } finally { session.close(); }
  const reopened = join(output, 'pdf20-certified-release-inspection-reopened.pdf');
  writeFileSync(reopened, revised);
  const parsed = parsePdfDocumentModel(revised);
  assert.deepEqual(revised.subarray(0, original.length), original);
  assert.equal(parsed.header.version, '2.0');
  for (const field of ['Perms', 'Legal', 'Requirements', 'DSS']) {
    assert.deepEqual(parsed.resolve(parsed.catalog.entries[field]), model.resolve(model.catalog.entries[field]), field);
  }
  const evidence = await inspectPdfSignatures(parsed, trust);
  const [latest] = evidence.entries;
  assert.deepEqual([latest.kind, latest.integrity, latest.trust, latest.permission, latest.laterRevisions, latest.changeScope?.status],
    ['certification', 'valid', 'trusted', 3, 1, 'permitted-annotations']);
  assert.equal(verifyCms(fixtures,output,reopened, parsed, latest, 'reopened'), byteRangeSha256);
  const snapshot = await readPdfDocumentBuffer(reopened, revised, options);
  assert.equal(snapshot.pages.length, 1);
  const annotations = snapshot.pages[0].annotations;
  assert.equal(annotations.find(annotation => annotation.subtype === 'Ink')?.contents, ink.text);
  const editingAgain = await openPdf2CertifiedAnnotationSession(reopened, revised, { ...options, ...trust });
  assert.ok(editingAgain?.certifiedAnnotationsOnly);
  editingAgain.close();
  const after = await raster(output,reopened, revised, 'reopened');
  const red = (r, g, b) => r > b + 35 && r > g + 40;
  const blue = (r, g, b) => b > r + 50 && b > g + 30;
  for (const engine of Object.keys(before)) {
    assert.equal(coloured(before[engine], inkArea, red), 0, engine);
    assert.ok(coloured(after[engine], inkArea, red) > 350, engine);
    assert.ok(coloured(before[engine], appearance, blue) > 5000, engine);
    assert.equal(coloured(after[engine], appearance, blue), coloured(before[engine], appearance, blue), engine);
  }
  const results = [{ source, sourceSha256: sha(original), status: 'verified', reopened, reopenedSha256: sha(revised), pages: 1,
    version: '2.0', renderers: Object.keys(after), trust: latest.trust, changeScope: latest.changeScope.status, byteRangeSha256 }];
    const treeLock=buildId();
  writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({ summary: { treeLock, files: 1, verified: 1, unverified: 0 }, results }, null, 2) + '\n');
  console.log('Verified a trusted PDF 2.0 certification with a native annotation save, byte-identical signed revision, and two page renderers.');
}

const input = archive('arlington-certified-annotations',sourceName,rootName,'manifest.json');
await verify(input,out);
await withSigningFixture(async scratch => {
  const documents = join(out,'generated');
  author(scratch,documents);
  await verify(documents,join(out,'generated-check'));
});
