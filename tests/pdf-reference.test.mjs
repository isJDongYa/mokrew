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
import { existsSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { createCanvas } from '@napi-rs/canvas';
import { pdfjsReference } from '../scripts/pdf-checks/support/pdfjs-reference.mjs';

test('an absent or failing PDF.js reference cannot invalidate a native rendering', async t => {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-reference-'));
  const previous = process.env.MOKREW_REFERENCE_PDFJS;
  t.after(() => {
    if (previous === undefined) delete process.env.MOKREW_REFERENCE_PDFJS;
    else process.env.MOKREW_REFERENCE_PDFJS = previous;
    rmSync(root, { recursive: true, force: true });
  });
  process.env.MOKREW_REFERENCE_PDFJS = root;
  const source = join(root, 'input.pdf'), png = join(root, 'reference.png');
  writeFileSync(source, '%PDF-1.7\n%%EOF\n');
  writeFileSync(png, 'stale result');
  const native = createCanvas(1, 1);
  const context = native.getContext('2d');
  context.fillRect(0, 0, 1, 1);
  const compare = () => pdfjsReference(source, png, native);
  assert.equal((await compare()).status, 'unavailable');
  assert.equal(existsSync(png), false);

  const directory = join(root, 'legacy', 'build');
  mkdirSync(directory, { recursive: true });
  const viewer = join(directory, 'pdf.mjs');
  writeFileSync(viewer, 'throw new Error("reference initialization failed");');
  assert.match((await compare()).reason, /reference initialization failed/u);

  // A blank reference differs from the native black pixel by the entire alpha range.
  writeFileSync(viewer, `
    export const version = 'test';
    const page = { getViewport: () => ({ width: 1, height: 1 }), render: () => ({ promise: Promise.resolve() }) };
    export const getDocument = () => ({ promise: Promise.resolve({ getPage: () => page }), destroy() {} });
  `);
  const result = await compare();
  assert.equal(result.status, 'rendered');
  assert.equal(result.changedPixels, 1);
  assert.equal(result.maxChannelDelta, 255);
  assert.deepEqual([...context.getImageData(0, 0, 1, 1).data], [0, 0, 0, 255]);
});
