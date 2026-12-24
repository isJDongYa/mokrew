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
import * as fs from 'node:fs';
import { registerHooks } from 'node:module';
import { test } from 'node:test';
import { installed, packageFile } from '../scripts/document-check.mjs';

const engine = name => installed('growth.document.pdf/dist/engine/pdfRuntime/' + name + '.js');
const environmentBonds = { requireById: id => id === 'mokrew.trait.environment.filesystem' ? fs : undefined };

test('Fast Web View exports and validates a standalone PDF without a helper', async t => {
  const { createBlankPdf } = await installed('growth.document.pdf/dist/blank-pdf.js');
  const { create } = await installed('growth.document.pdf/dist/format.js');
  const { parsePdfDocumentAst } = await engine('document/pdfDocumentAst');
  const { planPdfLinearizedFirstWindow } = await engine('document/pdfLinearizedWindow');
  const driver = create({ context: () => import('@napi-rs/canvas') }, fs, {
    spawn() { assert.fail('native export must not start a process'); },
  });
  t.after(() => driver.release());
  await driver.open({ id: 'blank', name: 'blank.pdf', bytes: createBlankPdf(), history: [], cursor: 0, cleanCursor: 0 });
  const options = await driver.project('blank', { view: 'fast-web-options' });
  assert.deepEqual(options, { available: true, source: 'native' });
  const copy = await driver.project('blank', { view: 'fast-web-copy' });
  const bytes = Buffer.from(copy.base64, 'base64');
  assert.equal(copy.size, bytes.length);
  assert.equal(copy.pages, 1);
  const reopened = parsePdfDocumentAst(bytes, { strictLinearization: true });
  assert.equal(reopened.source.linearization.status, 'valid');
  // Tiny first pages can end before the parser’s minimum header window.
  const prefix = bytes.subarray(0, Math.max(1024, copy.firstPageBytes));
  const first = planPdfLinearizedFirstWindow(prefix, bytes.length);
  assert.equal(first.kind, 'first-page');
  assert.equal(first.end, copy.firstPageBytes);
});

test('the shipping PDF engine can open, project and save without the reference viewer', async t => {
  const attempts = [];
  const hook = registerHooks({
    resolve(specifier, context, next) {
      if (/(^|\/)(?:pdfjs-dist|jpeg2000|utif)(\/|$)/u.test(specifier)) {
        attempts.push(specifier);
        throw new Error('Unexpected external PDF decoder');
      }
      return next(specifier, context);
    },
  });
  t.after(() => hook.deregister());
  const { createBlankPdf } = await installed('growth.document.pdf/dist/blank-pdf.js');
  const { parsePdfDocumentAst, compilePdfDocumentAst } = await engine('document/pdfDocumentAst');
  const { create } = await installed('growth.document.pdf/dist/format.js');
  const bytes = compilePdfDocumentAst(parsePdfDocumentAst(createBlankPdf()), { mode: 'full' });
  const driver = create({ context: () => import('@napi-rs/canvas') }, fs, {});
  await driver.open({ id: 'blank', name: 'blank.pdf', bytes, history: [], cursor: 0, cleanCursor: 0 });
  const result = await driver.project('blank', { page: 1 });
  assert.equal(result.pages.length, 1);
  assert.deepEqual(attempts, []);
  const wasm = new WebAssembly.Module(fs.readFileSync(packageFile('growth.document.pdf/assets/codecs/mokrew-pdf.wasm')));
  assert.deepEqual(WebAssembly.Module.imports(wasm), []);
  assert.equal(WebAssembly.Module.customSections(wasm, 'license').length, 1);
});

test('JBIG2 needs no host and preserves row padding and the original striped stream', async () => {
  const { decodePdfJbig2Data } = await engine('codec/pdfJbig2');
  // Page information segment for two 13-pixel rows with no painted regions.
  const data = Buffer.from('00000001300001000000130000000d000000020000000000000000000000', 'hex');
  const options = { width: 13, height: 2 };
  for (const striped of [false, true]) {
    data.writeUInt32BE(striped ? 0xffffffff : 2, 15);
    data[28] = striped ? 128 : 0;
    for (const black of [false, true]) {
      data[27] = black ? 4 : 0;
      const original = Buffer.from(data);
      assert.deepEqual(decodePdfJbig2Data(data, options), Buffer.alloc(4, black ? 0 : 255));
      assert.deepEqual(data, original);
    }
  }
  assert.throws(() => decodePdfJbig2Data(data.subarray(0, 24), options), /Truncated JBIG2/u);
  assert.throws(() => decodePdfJbig2Data(data, { ...options, width: 12 }), /dimensions/u);
  const truncated = Buffer.from('974a42320d0a1a0a01', 'hex');
  assert.throws(() => decodePdfJbig2Data(data, { ...options, globals: truncated }), /Truncated JBIG2 file header/u);
});

test('linear gray ICC converts to sRGB and a malformed profile cannot affect a cached transform', async () => {
  const { transformPdfIccColor } = await engine('color/pdfIccRuntime');
  const gray = Buffer.alloc(192);
  gray.writeUInt32BE(gray.length);
  gray.writeUInt32BE(0x02100000, 8);
  gray.write('mntrGRAYXYZ ', 12);
  gray.write('acsp', 36);
  gray.writeUInt32BE(2, 128);
  gray.write('kTRC', 132);
  gray.writeUInt32BE(156, 136);
  gray.writeUInt32BE(14, 140);
  gray.write('wtpt', 144);
  gray.writeUInt32BE(172, 148);
  gray.writeUInt32BE(20, 152);
  gray.write('curv', 156);
  gray.writeUInt32BE(1, 164);
  gray.writeUInt16BE(256, 168);
  gray.write('XYZ ', 172);
  gray.writeUInt32BE(63190, 180);
  gray.writeUInt32BE(65536, 184);
  gray.writeUInt32BE(54061, 188);
  const convert = (profile, value) => transformPdfIccColor(environmentBonds, profile, 1, [value], 'RelativeColorimetric');
  assert.deepEqual(convert(gray, 0.5), Array(3).fill(188 / 255));
  assert.equal(convert(Buffer.alloc(192), 0.5), null);
  assert.deepEqual(convert(gray, 1), [1, 1, 1]);
});
