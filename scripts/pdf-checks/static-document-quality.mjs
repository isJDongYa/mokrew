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
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { canvas as surfaceKit } from './support/raster.mjs';
import { installed, packageFile, buildId } from '../document-check.mjs';
import { engine, out as output, sample, sha as digest } from './support/runtime.mjs';
import { archive } from './support/arlington-fixtures.mjs';
import { openssl, withSigningFixture } from './support/identity.mjs';

const { createCanvas, DOMMatrix, Image } = surfaceKit;
const { create: pdfFormat } = await installed('growth.document.pdf/dist/format.js');
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { pdfSignatureCoverage } = await engine('document/pdfSignatureCoverage');
const { inspectPdfSignatures } = await engine('document/pdfSignatureInspection');
const { derContents } = await engine('document/pdfSignatureAsn1');
const { writePdfWithFullCrossReference } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { checkedStaticSigningSource, checkedStaticSigningRevision } = await engine('editing/pdfSigningStaticQuality');
const { inspectPdfSigningIdentities } = await engine('editing/pdfSigningIdentity');
const { pdfSigningTargets, signPdf } = await engine('editing/pdfSigning');
const { pdfDict: dict, pdfName: name, pdfRef: ref, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');

const fileNames = {
  source: 'pdf17-static-signature-quality-before.pdf',
  signed: 'pdf17-static-signature-quality.pdf',
  action: 'pdf17-static-signature-quality-with-link.pdf',
  unknown: 'pdf17-static-signature-quality-with-unknown-operator.pdf',
  syntax: 'pdf17-static-signature-quality-noncanonical.pdf',
};
const fixtures=archive('arlington-static-signature-quality','manifest.json',...Object.values(fileNames));
const recorded=parsePdfDocumentModel(readFileSync(join(fixtures,fileNames.signed)));
const archivedChecker=recorded.resolve(ref(9)).entries.Prop_Build.entries.SigQ.entries.Name.value;
assert.match(archivedChecker,/\.StaticSigQ$/u);
assert.equal(digest(archivedChecker),'20e39bb7e72798da8050391cc32142b5cd7e1bbb2c3df9a2b390f5794d28e167');
await withSigningFixture(async (stage, root) => {
  const unknown = parsePdfDocumentModel(readFileSync(join(fixtures,fileNames.unknown)));
const operator = / BX 1 ([a-z]+FutureMark) EX$/u.exec(unknown.resolve(ref(4)).data.toString('ascii'))[1];
const issuer=join(stage,'trust.pem');
  const roots=[sample('test-30-signature-root.pem').toString('utf8'),root];
  writeFileSync(issuer,roots.join('\n'));
  const qpdf = process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
  const password = 'synthetic-static-signature-99';

  function run(binary, argumentsList) {
    return execFileSync(binary, argumentsList, { stdio: ['ignore', 'pipe', 'pipe'], maxBuffer: 8 * 1024 * 1024, timeout: 30000 });
  }

  function authored(variant) {
    const page = dict({
      Type: name('Page'), Parent: ref(2), MediaBox: [0, 0, 432, 292], Resources: dict({}), Contents: ref(4),
      Annots: [ref(5), ...(variant === 'action' ? [ref(9)] : [])],
    });
    const drawing = '1 g 0 0 432 292 re f .17 g 32 192 368 68 re f .82 g 32 48 368 105 re f .39 g 46 108 260 10 re f .53 g 46 82 207 10 re f';
    const alternate = '.91 g 0 0 432 292 re f .24 g 36 33 115 220 re f .46 g 169 33 79 133 re f .68 g 266 33 108 172 re f';
    const values = [
      dict({ Type: name('Catalog'), Pages: ref(2), AcroForm: ref(6) }),
      dict({ Type: name('Pages'), Kids: [ref(3), ref(7)], Count: 2 }),
      page,
      pdfStream(Buffer.from(drawing + (variant === 'unknown' ? ' BX 1 '+operator+' EX' : ''), 'ascii')),
      dict({ Type: name('Annot'), Subtype: name('Widget'), FT: name('Sig'), T: 'static-signature', P: ref(3), Rect: [0, 0, 0, 0], F: 2 }),
      dict({ Fields: [ref(5)], SigFlags: 1 }),
      dict({ Type: name('Page'), Parent: ref(2), MediaBox: [0, 0, 432, 292], Resources: dict({}), Contents: ref(8) }),
      pdfStream(Buffer.from(alternate, 'ascii')),
    ];
    if (variant === 'action') values.push(dict({
      Type: name('Annot'), Subtype: name('Link'), Rect: [40, 230, 382, 244], Border: [0, 0, 0],
      A: dict({ S: name('URI'), URI: 'https://example.invalid/' }),
    }));
    const bytes = writePdfWithFullCrossReference(values.map((value, index) => ({ ref: ref(index + 1), value })), { Root: ref(1) }, '1.7');
    if (variant === 'syntax') {
      // Equivalent whitespace in the trailer is valid, and outside the canonical form this checker analyses.
      bytes[bytes.lastIndexOf('trailer\n') + 'trailer'.length] = 0x20;
    }
    return bytes;
  }

  async function openAndRender(driver, file, imagePrefix) {
    const bytes = readFileSync(file);
    await driver.open({ id: imagePrefix, name: basename(file), bytes, history: [], cursor: 0, cleanCursor: 0 });
    const images = [];
    try {
      for (const page of [1, 2]) {
        const render = await driver.render(imagePrefix, page, new AbortController().signal);
        const echo = Buffer.from(render.bytes);
        const prefix = join(output, `${imagePrefix}-${page}`);
        const poppler = run(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm', ['-f', String(page), '-l', String(page), '-singlefile', '-r', '72', '-png', file]);
        assert.ok(echo.length > 450 && poppler.length > 450);
        writeFileSync(prefix + '-echo.png', echo);
        writeFileSync(prefix + '-poppler.png', poppler);
        images.push({ page, echo: digest(echo), poppler: digest(poppler) });
      }
    } finally {
      driver.close(imagePrefix);
    }
    return images;
  }

  function independentStaticGraph(file, range, checker, operatingSystem) {
    const { qpdf: [header, graph] } = JSON.parse(run(qpdf, ['--json', '--json-key=qpdf', '--json-stream-data=inline', file]));
    const object = (number) => graph[`obj:${number} 0 R`];
    assert.equal(header.pdfversion, '1.7');
    assert.equal(Object.keys(graph).length, 10);
    assert.deepEqual(graph.trailer.value, { '/Prev': 848, '/Root': '1 0 R', '/Size': 10 });
    assert.deepEqual(object(1).value, { '/Type': '/Catalog', '/Pages': '2 0 R', '/AcroForm': '6 0 R' });
    assert.deepEqual(object(2).value, { '/Type': '/Pages', '/Kids': ['3 0 R', '7 0 R'], '/Count': 2 });
    const page = { '/Type': '/Page', '/Parent': '2 0 R', '/MediaBox': [0, 0, 432, 292], '/Resources': {} };
    assert.deepEqual(object(3).value, { ...page, '/Contents': '4 0 R', '/Annots': ['5 0 R'] });
    assert.deepEqual(object(7).value, { ...page, '/Contents': '8 0 R' });
    const expected = ['85117fffeaaaacdebb692c878933809d21ac680b97129c6ab016637fcff3a63d',
      '1e1f485247e5ca4d840563506df05ccc128c0eef2554121db696d571396915be'];
    const streamHashes = [4, 8].map(number => {
      assert.deepEqual(object(number).stream.dict, {});
      return digest(Buffer.from(object(number).stream.data, 'base64'));
    });
    assert.deepEqual(streamHashes, expected);
    assert.deepEqual(object(5).value, { '/Type': '/Annot', '/Subtype': '/Widget', '/FT': '/Sig', '/T': 'u:static-signature',
      '/Rect': [0, 0, 0, 0], '/F': 2, '/P': '3 0 R', '/V': '9 0 R' });
    assert.deepEqual(object(6).value, { '/Fields': ['5 0 R'], '/SigFlags': 3 });
    const signature = object(9).value;
    assert.deepEqual(signature['/ByteRange'], range);
    assert.deepEqual(signature['/Prop_Build'], { '/SigQ': { '/Name': '/' + checker, '/R': 65537, '/OS': ['u:' + operatingSystem] } });
    assert.deepEqual(Object.keys(signature).sort(), ['/ByteRange', '/Contents', '/Filter', '/M', '/Name', '/Prop_Build', '/SubFilter', '/Type']);
    return { pages: 2, staticStreamHashes: streamHashes };
  }

  const profile = (name, os) => ({ profileVersion: 1, checkerRevision: 1, name, operatingSystems: [os] });
  const reportedQuality = profile('Mokrew.StaticSigQ', run('uname', ['-s']).toString('ascii').trim());
  const archivedQuality = profile(archivedChecker, 'Darwin');

  async function inspectWitness(file, source, expectedQuality, { tamper = false } = {}) {
    const { name: checker, operatingSystems: [operatingSystem] } = expectedQuality;
    const bytes = readFileSync(file);
    const pdf = parsePdfDocumentModel(bytes);
    // A valid signature from another checker is still verifiable, but is not a Mokrew approval.
    assert.equal(checkedStaticSigningRevision(pdf, ref(5), ref(9)), checker === reportedQuality.name);
    assert.ok(bytes.subarray(0, source.length).equals(source));
    const signature = pdf.resolve(pdf.resolve(ref(5)).entries.V);
    const { entries } = signature;
    const quality = entries.Prop_Build.entries.SigQ.entries;
    assert.equal(quality.Name.value, checker);
    assert.equal(quality.R >>> 16, 1);
    assert.equal(quality.R & 0xffff, 1);
    assert.deepEqual(quality.OS, [operatingSystem]);
    assert.equal(quality.Preview, undefined);
    assert.equal(entries.SubFilter.value, 'adbe.pkcs7.detached');
    const coverage = pdfSignatureCoverage(pdf, '9 0', entries.ByteRange);
    assert.ok(coverage && coverage.end === bytes.length && coverage.laterRevisions === 0);
    const independent = independentStaticGraph(file, coverage.byteRange, checker, operatingSystem);
    const [a, b, c, d] = coverage.byteRange;
    const signedBytes = Buffer.concat([bytes.subarray(a, a + b), bytes.subarray(c, c + d)]);
    assert.ok(signedBytes.includes(`/Prop_Build << /SigQ << /Name /${checker} /R 65537 /OS [(${operatingSystem})] >> >>`));
    const cms = derContents(coverage.contents);
    assert.ok(cms?.length);
    const dataFile = join(output, basename(file)+'.signed-bytes.bin');
    const cmsFile = join(output, basename(file)+'.cms.der');
    writeFileSync(dataFile, signedBytes);
    writeFileSync(cmsFile, cms);
    run(openssl, ['cms', '-verify', '-binary', '-inform', 'DER', '-in', cmsFile, '-content', dataFile,
      '-CAfile', issuer, '-purpose', 'any', '-out', '/dev/null']);
    const report = await inspectPdfSignatures(pdf, { trustAnchors: roots });
    assert.equal(report.entries[0].integrity, 'valid');
    assert.equal(report.entries[0].rangeStatus, 'covered');
    assert.deepEqual(report.entries[0].declaredQuality, expectedQuality);
    if (tamper) {
      const different = Buffer.from(bytes);
      const marker = different.indexOf('/R 65537 /OS');
      assert.ok(marker >= source.length && marker + 7 < b);
      different[marker + 7] = 0x38;
      const badPdf = parsePdfDocumentModel(different);
      const badReport = await inspectPdfSignatures(badPdf, { trustAnchors: roots });
      assert.equal(badReport.entries[0].integrity, 'invalid');
      assert.equal(badReport.entries[0].declaredQuality, undefined);
      const changed = Buffer.concat([different.subarray(a, a + b), different.subarray(c, c + d)]);
      writeFileSync(dataFile + '.changed', changed);
      assert.throws(() => run(openssl, ['cms', '-verify', '-binary', '-inform', 'DER', '-in', cmsFile, '-content', dataFile + '.changed',
        '-CAfile', issuer, '-purpose', 'any', '-out', '/dev/null']));
    }
    return { sha256: digest(bytes), byteRange: coverage.byteRange, declaredQuality: expectedQuality, independent };
  }

  const pfx = join(stage, 'signer.p12');
  run(openssl, ['pkcs12', '-export', '-in', join(stage, 'signer.pem'), '-inkey',
    join(stage, 'signer.key'), '-certfile', join(stage,'root.pem'), '-out', pfx, '-passout', 'pass:' + password]);
  const credential = readFileSync(pfx);
  const [identity] = await inspectPdfSigningIdentities(credential, password);
  const fingerprint = identity.fingerprint;
  for (const variant of ['source','action','unknown','syntax']) {
    assert.equal(digest(authored(variant)),digest(readFileSync(join(fixtures,fileNames[variant]))),variant);
  }
  const source = readFileSync(join(fixtures, fileNames.source));
  for (const { file, sha256 } of JSON.parse(readFileSync(join(fixtures, 'manifest.json'))).files) {
    const path = join(fixtures, file);
    assert.equal(digest(readFileSync(path)), sha256);
    run(qpdf, ['--check', path]);
  }
  assert.ok(checkedStaticSigningSource(parsePdfDocumentModel(source), ref(5)));
  const original = await inspectWitness(join(fixtures, fileNames.signed), source, archivedQuality);
  const { fields } = await pdfSigningTargets(source);
  assert.equal(fields[0].staticDocumentCheck, true);
  const approval = { fieldId: fields[0].id, fingerprint, kind: 'approval' };
  const ordinaryRequest = await signPdf(source, credential, password, approval);
  const ordinary = await inspectPdfSignatures(parsePdfDocumentModel(Buffer.from(ordinaryRequest)), { trustAnchors: roots });
  assert.equal(ordinary.entries[0].integrity, 'valid');
  assert.equal(ordinary.entries[0].subFilter, 'ETSI.CAdES.detached');
  assert.equal(ordinary.entries[0].declaredQuality, undefined);
  const defaultModel = parsePdfDocumentModel(Buffer.from(ordinaryRequest));
  assert.equal(defaultModel.resolve(defaultModel.resolve(ref(5)).entries.V).entries.Prop_Build, undefined);
  for (const incompatible of [{ kind: 'certification', permission: 1 }, { timestampAuthority: 'https://timestamp.example.invalid/' }]) {
    await assert.rejects(signPdf(source, credential, password, { ...approval, ...incompatible, staticDocumentCheck: true }), /仅支持不带时间戳的批准签名/u);
  }
  const freshlySigned = await signPdf(source, credential, password, { ...approval, staticDocumentCheck: true });
  const reopened = join(output, 'saved-reopened.pdf');
  writeFileSync(reopened, freshlySigned);
  run(qpdf, ['--check', reopened]);
  const signed = await inspectWitness(reopened, source, reportedQuality, { tamper: true });
  const withheld = [];
  for (const variant of ['action', 'unknown', 'syntax']) {
    const negative = readFileSync(join(fixtures, fileNames[variant]));
    assert.equal(checkedStaticSigningSource(parsePdfDocumentModel(negative), ref(5)), false);
    const { fields: eligible } = await pdfSigningTargets(negative);
    assert.equal(eligible[0].staticDocumentCheck, undefined);
    const request = { ...approval, fieldId: eligible[0].id };
    await assert.rejects(signPdf(negative, credential, password, { ...request, staticDocumentCheck: true }), /静态子集/u);
    const saved = await signPdf(negative, credential, password, { ...request, staticDocumentCheck: false });
    const native = parsePdfDocumentModel(Buffer.from(saved));
    const signature = native.resolve(native.resolve(ref(5)).entries.V);
    assert.equal(signature.entries.Prop_Build, undefined, variant);
    const report = await inspectPdfSignatures(native, { trustAnchors: roots });
    assert.equal(report.entries[0].integrity, 'valid');
    assert.equal(report.entries[0].subFilter, 'ETSI.CAdES.detached');
    withheld.push({ file: fileNames[variant], optInRejected: true, ordinaryApproval: report.entries[0].integrity });
  }
  const driver = pdfFormat({ context: async () => ({ createCanvas, DOMMatrix, Image }) }, { existsSync, readFileSync }, { spawn });
  await driver.open({ id: 'signature-projection', name: basename(reopened), bytes: freshlySigned, history: [], cursor: 0, cleanCursor: 0 });
  try {
    const view = await driver.project('signature-projection', { view: 'signatures' });
    assert.deepEqual(view.entries[0].declaredQuality, reportedQuality);
  } finally {
    driver.close('signature-projection');
  }
  const beforeRender = await openAndRender(driver, join(fixtures, fileNames.source), 'before');
  const frozenSigned = join(fixtures, fileNames.signed);
  const frozenRender = await openAndRender(driver, frozenSigned, 'signed-sample');
  const afterRender = await openAndRender(driver, reopened, 'reopened');
  assert.deepEqual(afterRender, beforeRender);
  assert.deepEqual(afterRender, frozenRender);
  assert.notEqual(afterRender[0].echo, afterRender[1].echo);
  assert.notEqual(afterRender[0].poppler, afterRender[1].poppler);
  const defaultApproval = { subFilter: ordinary.entries[0].subFilter, integrity: ordinary.entries[0].integrity };
  const sha = digest;
  const results = [join(fixtures, fileNames.source), frozenSigned].map(source => ({
    status: 'verified', source, sourceSha256: sha(readFileSync(source)), reopened,
    reopenedSha256: sha(freshlySigned), version: '1.7', pages: 2,
    renderers: ['mokrew', 'Poppler'], edit: 'replayed native static-document approval and reopened the signed revision',
  }));
  const summary = { treeLock: buildId(), files: results.length, verified: results.length };
  writeFileSync(join(output, 'roundtrip.json'), JSON.stringify({
    summary, results, original, signed, defaultApproval, beforeRender, frozenRender, afterRender, withheld,
  }, null, 2) + '\n');
  await driver.release();
});
