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
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, rmSync } from 'node:fs';
import { delimiter } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const renderer = fileURLToPath(new URL('./render-pdfjs.mjs', import.meta.url));
// An unpacked reference outside the workspace also needs the development canvas binding.
const modules = fileURLToPath(new URL('../../../node_modules/', import.meta.url));

function difference(native, reference) {
  const { width, height } = reference;
  if (width !== native.width || height !== native.height) {
    return { nativeSize: [native.width, native.height], referenceSize: [width, height] };
  }
  const pixels = canvas => canvas.getContext('2d').getImageData(0, 0, width, height).data;
  const a = pixels(native), b = pixels(reference);
  let changedPixels = 0, maxChannelDelta = 0;
  for (let i = 0; i < a.length; i += 4) {
    let delta = 0;
    for (let c = i; c < i + 4; c++) delta = Math.max(delta, Math.abs(a[c] - b[c]));
    if (delta) changedPixels++;
    maxChannelDelta = Math.max(maxChannelDelta, delta);
  }
  return { changedPixels, maxChannelDelta };
}

// Native assertions belong in the caller. The reference only contributes diagnostics.
export async function pdfjsReference(source, destination, native) {
  try {
    rmSync(destination, { force: true });
    const output = execFileSync(process.execPath, [renderer, source, destination], {
      encoding: 'utf8', stdio: 'pipe', timeout: 15000, killSignal: 'SIGKILL',
      env: { ...process.env, NODE_PATH: [modules, process.env.NODE_PATH].filter(Boolean).join(delimiter) },
    });
    const bytes = readFileSync(destination);
    const image = await loadImage(bytes);
    const canvas = createCanvas(image.width, image.height);
    canvas.getContext('2d').drawImage(image, 0, 0);
    return {
      status: 'rendered', version: output.trim().split('\n').at(-1),
      sha256: createHash('sha256').update(bytes).digest('hex'),
      ...difference(native, canvas),
    };
  } catch (error) {
    const reason = error.stderr?.split('\n').find(line => /^\w*Error[: ]/u.test(line)) ?? error.message.split('\n')[0];
    return { status: 'unavailable', reason };
  }
}
