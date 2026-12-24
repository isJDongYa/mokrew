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
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

export const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
// Independent PDF checks use a developer-supplied tool outside the application.
export const testQpdf = process.env.MOKREW_TEST_QPDF || 'qpdf';
export const treeLock = join(tree, 'tree-lock.json');
export const packageFile = file => join(tree, 'node_modules/@mokrew', file);
export const installed = file => import(pathToFileURL(packageFile(file)));
export const buildId = () => readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim();

export function documentCheck(format, name) {
  const testRoot = process.env.MOKREW_TEST1_DIR;
  if (!testRoot) throw new Error('Set MOKREW_TEST1_DIR to the root containing __echoink_document_fixtures__.');
  const root = resolve(testRoot);
  const fixtures = join(root, '__echoink_document_fixtures__', format);
  const output = resolve(process.env.MOKREW_CHECKLIST_SAVED ?? 'dist/test-results', format + '-' + name);
  mkdirSync(output, { recursive: true });
  return { root, fixtures, output };
}

// Record each original once. The runner checks it again after all suites finish.
export function documentSamples(format, name) {
  const check = documentCheck(format, name);
  const sources = new Map();
  function sample(file) {
    const data = readFileSync(join(check.fixtures, file));
    const digest = createHash('sha256').update(data).digest('hex');
    if (sources.has(file)) {
      if (sources.get(file) !== digest) throw new Error('Fixture changed during the run: ' + file);
    } else {
      sources.set(file, digest);
      writeFileSync(join(check.output, 'input-hashes.json'), JSON.stringify(Object.fromEntries(sources), null, 2));
    }
    return data;
  }
  return { ...check, sample };
}

// A browser download can create the destination before its contents arrive.
// Return the exact completed buffer the caller should inspect.
export function downloadedZip(path) {
  let bytes;
  try { bytes = readFileSync(path); }
  catch (error) {
    if (error.code === 'ENOENT') return;
    throw error;
  }
  const minimum = Math.max(0, bytes.length - 22 - 0xffff);
  for (let end = bytes.length - 22; end >= minimum; end--) {
    if (bytes.readUInt32LE(end) === 0x06054b50 && end + 22 + bytes.readUInt16LE(end + 20) === bytes.length)
      return bytes;
  }
}
