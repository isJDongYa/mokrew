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
import { readFileSync } from 'node:fs';
import { basename } from 'node:path';

// Chromium can create the destination before it finishes writing the file.
// This only checks framing. Callers still parse and verify the output.
export function finishedOutput(file) {
  let data;
  try { data = readFileSync(file) }
  catch (error) {
    if (error.code === 'ENOENT') return false;
    throw error;
  }
  const pdf = file.toLowerCase().endsWith('.pdf');
  const complete = pdf
    ? data.subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF')
    : data.length > 12 && data.subarray(-8, -4).toString('ascii') === 'IEND';
  console.log('Print download', basename(file), data.length, complete ? 'complete' : 'pending');
  return complete;
}

// Inspect the downloaded file independently, even in an installation without the PDF editor.
export async function printedPages(bytes) {
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const task = getDocument({ data: new Uint8Array(bytes), isEvalSupported: false });
  try {
    const pdf = await task.promise;
    assert.ok(pdf.numPages > 0);
    const pages = [];
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n);
      assert.ok((await page.getOperatorList()).fnArray.length > 0, 'printed page has content');
      const { items } = await page.getTextContent();
      pages.push({ text: items.map(item => item.str ?? '').join('') });
    }
    return pages;
  } finally { await task.destroy() }
}
