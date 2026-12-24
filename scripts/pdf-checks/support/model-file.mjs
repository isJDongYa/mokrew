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
import { installed } from '../../document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { deflateSync } from 'node:zlib';
import { out, sample, sha } from './runtime.mjs';

const { createPdfFile, writePdfWithFullCrossReference } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');

export const name = value => ({ kind: 'name', value });
export const dict = entries => ({ kind: 'dict', entries });

export function modelFile() {
  const objects = [];
  const add = value => {
    const ref = { kind: 'ref', objectNumber: objects.length + 1, generationNumber: 0 };
    objects.push({ ref, value });
    return ref;
  };
  const replace = (ref, value) => { objects[ref.objectNumber - 1].value = value; };
  const stream = (content, entries = {}, compress = false) => {
    const bytes = Buffer.from(content);
    return add({ kind: 'stream', dict: dict(compress ? { ...entries, Filter: name('FlateDecode') } : entries),
      data: compress ? deflateSync(bytes) : bytes });
  };
  function finish(root, info, id, version = '2.0') {
    if (!info && !id) return createPdfFile(objects, root, undefined, version);
    return writePdfWithFullCrossReference(objects, { Root: root, ...(info ? { Info: info } : {}), ...(id ? { ID: [id, id] } : {}) }, version);
  }
  return { add, replace, stream, finish };
}

// Test both generations. Their creator fields can differ, so bind each file
// to its own manifest and compare the actual views after opening both.
export function modelInputs(folder, bytes, manifest, assets = {}) {
  function copy(label, data, metadata, files) {
    const output = join(out, label, Array.isArray(entries) ? manifest.filename + '-case' : '');
    const path = join(output, 'input');
    mkdirSync(path, { recursive: true });
    const source = join(path, manifest.filename);
    assert.equal(metadata.filename, manifest.filename);
    assert.equal(metadata.version, manifest.version);
    assert.equal(metadata.pages, manifest.pages);
    assert.equal(sha(data), metadata.sha256);
    for (const [file, value] of Object.entries({ ...files, [manifest.filename]: data })) {
      writeFileSync(join(path, file), value);
    }
    writeFileSync(join(path, 'manifest.json'), JSON.stringify(metadata, null, 2) + '\n');
    return { label, source, bytes: data, output, manifest: metadata };
  }
  const entries = JSON.parse(sample(join(folder, 'manifest.json')).toString());
  const original = Array.isArray(entries) ? entries.find(item => item.filename === manifest.filename) : entries;
  assert.ok(original, manifest.filename);
  const originalFiles = Object.fromEntries(Object.keys(assets).map(file => [file, sample(join(folder, file))]));
  return [
    copy('sample', sample(join(folder, manifest.filename)), original, originalFiles),
    copy('generated', bytes, manifest, assets),
  ];
}

export async function checkModelViews(inputs, expected, check) {
  const pictures = [];
  for (const { source, bytes, manifest, output } of inputs) {
    await check(source, bytes, manifest, output);
    assert.equal(sha(readFileSync(source)), manifest.sha256);
    const files = readdirSync(output).filter(file => file.endsWith('.png')).sort();
    assert.equal(files.length, expected);
    pictures.push(Object.fromEntries(files.map(file => [file, sha(readFileSync(join(output, file)))])));
  }
  assert.equal(pictures.length, 2);
  assert.deepEqual(pictures[1], pictures[0]);
  writeFileSync(join(out, 'verified-views.json'), JSON.stringify(pictures[0], null, 2) + '\n');
}
