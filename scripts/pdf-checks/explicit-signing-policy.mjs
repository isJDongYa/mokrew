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
import { canvas as surfaceKit } from './support/raster.mjs';
import { fromBER, ObjectIdentifier, OctetString, Sequence } from 'asn1js';
import { ContentInfo, SignedData } from 'pkijs';
import { installed, packageFile, buildId } from '../document-check.mjs';
import { engine, out as output, sample as fixture, sha as digest } from './support/runtime.mjs';
import { archive } from './support/arlington-fixtures.mjs';
import { openssl, withSigningFixture } from './support/identity.mjs';

const { createCanvas, DOMMatrix, Image } = surfaceKit;
const input = archive('arlington-v002-signature-policy', 'pdf20-inspection-signature-policy.pdf');
const { create } = await installed('growth.document.pdf/dist/format.js');
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { effectivePdfVersion } = await installed('document/dist/pdf/document/pdfVersion.js');
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { inspectPdfSignatures } = await engine('document/pdfSignatureInspection');
const { pdfSignatureCoverage } = await engine('document/pdfSignatureCoverage');
const { derContents } = await engine('document/pdfSignatureAsn1');
const { pdfSigningTargets, signPdf } = await engine('editing/pdfSigning');
const { pdfDict: dict, pdfName: name, pdfRef: ref, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');

const filename = 'pdf20-inspection-signature-policy.pdf';
const source = join(input, filename);
await withSigningFixture(async (signerRoot) => {
  const rootPem = join(signerRoot, 'root.pem');
  const signerPem = join(signerRoot, 'signer.pem');
  const signerKey = join(signerRoot, 'signer.key');
  const qpdf = process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
  const policyOid = '1.3.6.1.4.1.32473.107.1';
  const proofOfApproval = '1.2.840.113549.1.9.16.6.5';
  const proofOfCreation = '1.2.840.113549.1.9.16.6.6';
  const policyText = 'Synthetic inspection signing policy. The listed commitments mean approval of the reviewed inspection or creation of its record.';
  const policyHash = createHash('sha384').update(policyText).digest();
  const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
  const rawBytes = data => ({ kind: 'hex-bytes', data });
  const stream = (operators, entries) => pdfStream(Buffer.from(operators, 'ascii'), entries);
  const run = (bin, args) => execFileSync(bin, args, { stdio: ['ignore', 'pipe', 'pipe'], timeout: 25000 });

  function authored(certChanges = {}, seedChanges = {}, version = '2.0') {
    const certificate = dict(Object.fromEntries(Object.entries({
      Type: name('SVCert'),
      SignaturePolicyOID: policyOid,
      SignaturePolicyHashValue: rawBytes(policyHash),
      SignaturePolicyHashAlgorithm: name('SHA384'),
      SignaturePolicyCommitmentType: [proofOfApproval, proofOfCreation],
      ...certChanges,
    }).filter(([, value]) => value !== undefined)));
    const resources = dict({ Font: dict({ F1: ref(5) }) });
    const objects = [
      dict({ Type: name('Catalog'), Pages: ref(2), AcroForm: ref(9), Lang: 'en',
        ...(version === '1.7' && { Extensions: dict({ ESIC: dict({ BaseVersion: name('1.7'), ExtensionLevel: 2 }) }) }) }),
      dict({ Type: name('Pages'), Kids: [ref(3)], Count: 1 }),
      dict({ Type: name('Page'), Parent: ref(2), MediaBox: [0, 0, 504, 320], Resources: resources, Contents: ref(4), Annots: [ref(6)] }),
      stream('q 1 g 0 0 504 320 re f .12 .26 .35 rg 25 230 454 59 re f ' +
        '1 g BT /F1 19 Tf 40 252 Td (Inspection sign-off) Tj ET ' +
        '.15 .26 .35 rg BT /F1 12 Tf 40 188 Td (Review the policy and select a commitment before signing.) Tj ET ' +
        'BT /F1 11 Tf 40 158 Td (Record 107 - Harbor gate inspection) Tj ET Q'),
      dict({ Type: name('Font'), Subtype: name('Type1'), BaseFont: name('Courier'), Encoding: name('WinAnsiEncoding'),
        FirstChar: 32, LastChar: 126, Widths: Array(95).fill(600), FontDescriptor: ref(11) }),
      dict({ Type: name('Annot'), Subtype: name('Widget'), FT: name('Sig'), T: 'inspection-approval', TU: 'Inspection approval',
        P: ref(3), Rect: [40, 55, 464, 119], F: 4, SV: ref(8), AP: dict({ N: ref(7) }) }),
      stream('q .90 .95 .96 rg 0 0 424 64 re f .16 .40 .42 rg 1 w 1 1 422 62 re S ' +
        'BT /F1 12 Tf 14 27 Td (Inspection record signature field) Tj ET Q',
      { Type: name('XObject'), Subtype: name('Form'), BBox: [0, 0, 424, 64], Resources: resources }),
      dict({ Type: name('SV'), Ff: 2, SubFilter: [name('ETSI.CAdES.detached')], Cert: certificate, MDP: dict({ P: 0 }),
        LegalAttestation: ['The inspection record is intended for archival use.'], AppearanceFilter: 'Harbor archive',
        ...seedChanges }),
      dict({ Fields: [ref(6)], SigFlags: 1 }),
      dict({ Title: 'Inspection sign-off', Creator: creator }),
      dict({ Type: name('FontDescriptor'), FontName: name('Courier'), Flags: 33, FontBBox: [-23, -250, 715, 805], ItalicAngle: 0,
        Ascent: 629, Descent: -157, CapHeight: 562, StemV: 51 }),
    ];
    return createPdfFile(objects.map((value, index) => ({ ref: ref(index + 1), value })), ref(1), ref(10), version);
  }

  mkdirSync(output, { recursive: true });
  const bytes = readFileSync(source);
  const recorded = parsePdfDocumentModel(bytes);
  const creator = recorded.resolve(recorded.trailer.entries.Info).entries.Creator;
  assert.match(creator,/ synthetic signing policy fixture$/u);
  assert.deepEqual(bytes, authored());
  const passphrase = 'Synthetic mokrew signature policy fixture';
  const pfx = join(signerRoot, 'signer.p12');
  const fingerprint = new X509Certificate(readFileSync(signerPem)).fingerprint256;
  const anchors = { trustAnchors: [readFileSync(rootPem, 'utf8')] };
  const driver = create({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, { spawn });
  const signal = new AbortController().signal;

  async function render(id, path, data) {
    await driver.open({ id, name: filename, bytes: data, history: [], cursor: 0, cleanCursor: 0 });
    try {
      const echo = Buffer.from((await driver.render(id, 1, signal)).bytes);
      const poppler = run(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm', ['-r', '72', '-singlefile', '-png', path]);
      assert.ok(echo.length > 2500 && poppler.length > 2500);
      writeFileSync(join(output, id + '-echo.png'), echo);
      writeFileSync(join(output, id + '-poppler.png'), poppler);
      return { echo: sha256(echo), poppler: sha256(poppler) };
    } finally { driver.close(id); }
  }

  function oid(node) {
    assert.ok(node instanceof ObjectIdentifier);
    return node.valueBlock.toString();
  }

  function sequence(node) {
    assert.ok(node instanceof Sequence);
    return node.valueBlock.value;
  }

  async function signedPolicy(data) {
    const model = parsePdfDocumentModel(data);
    const [entry] = (await inspectPdfSignatures(model, anchors)).entries;
    assert.deepEqual([entry.integrity, entry.trust, entry.certificate.fingerprint], ['valid', 'trusted', fingerprint]);
    const signature = model.objects.get(entry.reference).value.entries;
    assert.equal(signature.Reason, undefined);
    const coverage = pdfSignatureCoverage(model, entry.reference, entry.byteRange);
    assert.equal(coverage.end, data.length);
    const der = Buffer.from(derContents(coverage.contents));
    const content = new ContentInfo({ schema: fromBER(der).result });
    const signed = new SignedData({ schema: content.content });
    const attributes = signed.signerInfos[0].signedAttrs.attributes;
    const policy = attributes.filter(attribute => attribute.type === '1.2.840.113549.1.9.16.2.15');
    assert.equal(policy.length, 1);
    const [policyName, digest] = sequence(policy[0].values[0]);
    const [algorithm, value] = sequence(digest);
    assert.ok(value instanceof OctetString);
    const commitment = attributes.filter(attribute => attribute.type === '1.2.840.113549.1.9.16.2.16');
    assert.ok(commitment.length <= 1);
    return { model, signature, coverage, der, algorithm: oid(sequence(algorithm)[0]), identifier: oid(policyName),
      digest: Buffer.from(value.getValue()), commitment: commitment[0] && oid(sequence(commitment[0].values[0])[0]) };
  }

  try {
    run(openssl, ['pkcs12', '-export', '-in', signerPem, '-inkey', signerKey, '-certfile', rootPem,
      '-passout', 'pass:' + passphrase, '-out', pfx]);
    const identity = readFileSync(pfx);
    const [field] = (await pdfSigningTargets(bytes, signal)).fields;
    const policy = field.seed.signaturePolicy;
    assert.equal(policy.oid, policyOid);
    assert.deepEqual(policy.digest, { algorithm: 'SHA384', value: policyHash.toString('hex') });
    assert.deepEqual(policy.commitments, [proofOfApproval, proofOfCreation]);
    assert.ok(policy.commitmentRequired);
    assert.deepEqual(field.seed.reasons, []);
    const sign = (data, additions) => signPdf(data, identity, passphrase,
      { fieldId: field.id, kind: 'approval', fingerprint, ...additions }, signal);
    const approved = { approvedSignaturePolicy: policy.confirmation, signatureCommitment: proofOfApproval };
    await assert.rejects(sign(bytes, {}), /确认/u);
    await assert.rejects(sign(bytes, { ...approved, signatureCommitment: undefined }), /承诺/u);
    await assert.rejects(sign(bytes, { ...approved, signatureCommitment: '1.2.3' }), /承诺/u);
    await assert.rejects(sign(bytes, { ...approved, reason: 'Arbitrary reason' }), /省略/u);
    await assert.rejects(sign(authored({ SignaturePolicyHashValue: rawBytes(Buffer.alloc(48, 1)) }), approved), /确认/u);
    assert.match((await pdfSigningTargets(authored({ SignaturePolicyHashValue: rawBytes(Buffer.alloc(32)) }), signal)).reason,
      /Cert.SignaturePolicyHashValue/u);
    assert.match((await pdfSigningTargets(authored({ SignaturePolicyHashAlgorithm: name('SHA1') }), signal)).reason,
      /Cert.SignaturePolicyHashAlgorithm/u);
    assert.match((await pdfSigningTargets(authored({}, {}, '1.7'), signal)).reason, /Cert.SignaturePolicyOID/u);
    assert.match((await pdfSigningTargets(authored({}, { Ff: 18 }), signal)).reason, /SV.LegalAttestation/u);
    assert.match((await pdfSigningTargets(authored({}, { Ff: 258 }), signal)).reason, /SV.AppearanceFilter/u);
    const noHash = authored({ SignaturePolicyHashValue: undefined, SignaturePolicyHashAlgorithm: undefined,
      SignaturePolicyCommitmentType: [''] });
    const unknownPolicy = (await pdfSigningTargets(noHash, signal)).fields[0].seed.signaturePolicy;
    assert.equal(unknownPolicy.digest, undefined);
    assert.equal(unknownPolicy.commitmentRequired, false);
    const unknown = await signedPolicy(Buffer.from(await sign(noHash, { approvedSignaturePolicy: unknownPolicy.confirmation })));
    assert.deepEqual([unknown.algorithm, unknown.digest, unknown.commitment], ['2.16.840.1.101.3.4.2.1', Buffer.alloc(32), undefined]);

    const signed = Buffer.from(await sign(bytes, approved));
    assert.deepEqual(signed.subarray(0, bytes.length), bytes);
    const reopened = join(output, filename.replace('.pdf', '-native-reopened.pdf'));
    writeFileSync(reopened, signed);
    run(qpdf, ['--check', source]);
    run(qpdf, ['--check', reopened]);
    const saved = readFileSync(reopened);
    const result = await signedPolicy(saved);
    assert.deepEqual([result.identifier, result.algorithm, result.digest, result.commitment],
      [policyOid, '2.16.840.1.101.3.4.2.2', policyHash, proofOfApproval]);
    const { model, coverage } = result;
    assert.equal(effectivePdfVersion(model), '2.0');
    assert.deepEqual(model.resolve(ref(8)), parsePdfDocumentModel(bytes).resolve(ref(8)));
    const cms = join(output, 'signed-cades.der');
    const coveredBytes = join(output, 'covered-byte-range.bin');
    writeFileSync(cms, result.der);
    writeFileSync(coveredBytes, Buffer.concat([signed.subarray(0, coverage.byteRange[1]),
      signed.subarray(coverage.byteRange[2], coverage.end)]));
    run(openssl, ['cms', '-verify', '-binary', '-inform', 'DER', '-in', cms, '-content', coveredBytes,
      '-CAfile', rootPem, '-purpose', 'any', '-out', '/dev/null']);
    const sourceRender = await render('source', source, bytes);
    const reopenedRender = await render('native-reopened', reopened, saved);
    assert.deepEqual(sourceRender, reopenedRender);
    const treeLock = buildId();
    assert.match(treeLock, /^[a-f0-9]{64}$/u);
    const save = (name, value) => writeFileSync(join(output, name + '.json'), JSON.stringify(value, null, 2) + '\n');
    save('roundtrip', { summary: { treeLock, files: 1, verified: 1, unverified: 0 }, results: [{ status: 'verified',
      source, sourceSha256: sha256(bytes), reopened, reopenedSha256: sha256(saved), version: '2.0', pages: model.getPages().length,
      edit: 'pdf.sign', renderers: ['echo', 'poppler'], sourceRender, reopenedRender }] });
    save('signature-policy-evidence', { policyOid, policyText, digest: policy.digest, commitments: policy.commitments,
      selectedCommitment: result.commitment, confirmationBoundToPolicy: true, unknownDigestUsesZeroHash: true,
      advisoryLegalAttestationAndAppearancePreserved: true, unsupportedRequiredLegalAttestationAndAppearanceRefused: true,
      independentOpenSslVerified: true });
    console.log('Verified PDF 2.0 explicit signing policy and selected commitment in the native reopened CMS.');
  } finally {
    await driver.release();
  }
});
