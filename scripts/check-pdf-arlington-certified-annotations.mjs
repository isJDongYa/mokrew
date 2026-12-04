import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash, X509Certificate } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, Image, loadImage } from '@napi-rs/canvas';

const [mode, fixtureDirectory, outputDirectory] = process.argv.slice(2);
const fixtures = resolve(fixtureDirectory);
const output = resolve(outputDirectory ?? 'dist/test-results/pdf-batch93/signed-annotations');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const runtime = resolve(process.env.MOKREW_PDF_RUNTIME ?? join(tree, 'node_modules/@mokrew/growth.document.pdf/dist/engine/pdfRuntime'));
const load = (directory, file) => import(pathToFileURL(join(directory, file)).href);
const native = file => load(runtime, file);
const { writePdfWithFullCrossReference } = await native('document/pdfIncrementalUpdate.js');
const { parsePdfDocumentModel } = await native('document/pdfDocumentModel.js');
const { inspectPdfSignatures } = await native('document/pdfSignatureInspection.js');
const { derContents } = await native('document/pdfSignatureAsn1.js');
const { pdfSignatureCoverage } = await native('document/pdfSignatureCoverage.js');
const { preparePdfSigningDraft, signingByteRangePlaceholders } = await native('editing/pdfSigningDraft.js');
const { openPdf2CertifiedAnnotationSession, createPdf2DocumentSession } = await native('editing/pdfDocumentSession.js');
const { createPdfPreviewDocumentSource, readPdfDocumentBuffer } = await native('pdfEngine.js');
const { renderPdfPageToCanvas } = await load(join(tree, 'node_modules/@mokrew/document/dist/canvas'), 'pdfCanvasDevice.js');
const openssl = process.env.MOKREW_TEST_OPENSSL ?? '/opt/homebrew/bin/openssl';
const run = (bin, args) => execFileSync(bin, args, { stdio: ['ignore', 'pipe', 'pipe'], timeout: 18000 });
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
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

function author(scratch) {
  const rootCert = join(scratch, 'root.pem');
  const rootKey = join(scratch, 'root.key');
  const leafCert = join(scratch, 'leaf.pem');
  const leafKey = join(scratch, 'leaf.key');
  const request = join(scratch, 'leaf.csr');
  const extensions = join(scratch, 'leaf.cnf');
  const subject = 'mokrew Synthetic Release Inspector';
  const now = new Date().toISOString().slice(0, 19);
  const signatureDate = 'D:' + now.replace(/\D/gu, '') + 'Z';
  run(openssl, ['req', '-new', '-x509', '-newkey', 'rsa:2048', '-noenc', '-keyout', rootKey, '-out', rootCert,
    '-days', '3650', '-subj', '/CN=mokrew Synthetic PDF Acceptance Root', '-addext', 'basicConstraints=critical,CA:TRUE',
    '-addext', 'keyUsage=critical,keyCertSign,cRLSign']);
  run(openssl, ['req', '-new', '-newkey', 'rsa:2048', '-noenc', '-keyout', leafKey, '-out', request, '-subj', '/CN=' + subject]);
  writeFileSync(extensions, 'basicConstraints=critical,CA:FALSE\nkeyUsage=critical,digitalSignature\nsubjectKeyIdentifier=hash\nauthorityKeyIdentifier=keyid,issuer\n');
  run(openssl, ['x509', '-req', '-in', request, '-CA', rootCert, '-CAkey', rootKey, '-set_serial', '1001', '-days', '3650', '-out', leafCert, '-extfile', extensions]);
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

const environmentBonds = { requireById: id => ({
  'mokrew.trait.environment.filesystem': { existsSync, readFileSync },
  'mokrew.trait.environment.module': { createRequire },
}[id]) };
const browserRuntime = { window: { Image, DOMException, DOMMatrix }, document: { createElement: () => createCanvas(1, 1) } };
const options = { environmentBonds };

async function raster(file, bytes, label) {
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

function verifyCms(file, model, row, type) {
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

async function verify() {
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
  const byteRangeSha256 = verifyCms(source, model, row, 'source');
  const before = await raster(source, original, 'source');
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
  assert.equal(verifyCms(reopened, parsed, latest, 'reopened'), byteRangeSha256);
  const snapshot = await readPdfDocumentBuffer(reopened, revised, options);
  assert.equal(snapshot.pages.length, 1);
  const annotations = snapshot.pages[0].annotations;
  assert.equal(annotations.find(annotation => annotation.subtype === 'Ink')?.contents, ink.text);
  const editingAgain = await openPdf2CertifiedAnnotationSession(reopened, revised, { ...options, ...trust });
  assert.ok(editingAgain?.certifiedAnnotationsOnly);
  editingAgain.close();
  const after = await raster(reopened, revised, 'reopened');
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
  const lock=join(tree,'tree-lock.sha256');
  const treeLock=existsSync(lock) ? readFileSync(lock,'utf8').trim() : undefined;
  writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({ summary: { treeLock, files: 1, verified: 1, unverified: 0 }, results }, null, 2) + '\n');
  console.log('Verified a trusted PDF 2.0 certification with a native annotation save, byte-identical signed revision, and two page renderers.');
}

if (mode === 'generate') {
  const scratch = mkdtempSync(join(tmpdir(), 'mokrew-certified-fixture-'));
  try { author(scratch); }
  finally { rmSync(scratch, { force: true, recursive: true }); }
} else if (mode === 'verify') {
  await verify();
} else throw new Error('Use generate or verify.');
