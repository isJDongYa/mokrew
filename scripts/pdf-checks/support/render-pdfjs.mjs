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
// Run the optional viewer in its own process so its globals and failures cannot affect Mokrew.
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createCanvas, DOMMatrix, ImageData, Path2D } from '@napi-rs/canvas';

const [source, destination] = process.argv.slice(2);
const root = process.env.MOKREW_REFERENCE_PDFJS
  ? resolve(process.env.MOKREW_REFERENCE_PDFJS)
  : fileURLToPath(new URL('../../', import.meta.resolve('pdfjs-dist/legacy/build/pdf.mjs')));
Object.assign(globalThis, { DOMMatrix, ImageData, Path2D });
const viewer = await import(pathToFileURL(join(root, 'legacy/build/pdf.mjs')));
const task = viewer.getDocument({
  data: new Uint8Array(readFileSync(source)),
  wasmUrl: join(root, 'wasm') + '/',
  standardFontDataUrl: join(root, 'standard_fonts') + '/',
  isEvalSupported: false,
  useSystemFonts: false,
});
try {
  const page = await (await task.promise).getPage(1);
  const viewport = page.getViewport({ scale: 1 });
  const canvas = createCanvas(viewport.width, viewport.height);
  await page.render({ canvas, canvasContext: canvas.getContext('2d'), viewport }).promise;
  writeFileSync(destination, canvas.toBuffer('image/png'));
} finally {
  await task.destroy();
}
console.log(viewer.version);
