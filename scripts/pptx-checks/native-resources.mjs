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
import { createHash } from 'node:crypto';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { registerHooks } from 'node:module';
import { after, test } from 'node:test';
import { decks, session } from './support/deck.mjs';
import { installed } from '../document-check.mjs';

const { read, output } = decks('native-resources');
const file = 'pptx-50-mtx-compressed-embedded-font.pptx';
const input = read(file);
const sha = b => createHash('sha256').update(b).digest('hex');
const calls = [];
globalThis.__pptxMtxProbe = (input, config) => calls.push({ bytes: input.length, cap: config.maxOutputBytes });
const hooks = registerHooks({
  resolve(specifier, context, next) {
    if (specifier !== 'mtx-decompressor' || !context.parentURL.endsWith('/presentation/embeddedFonts.js'))
      return next(specifier, context);
    const real = next(specifier, context).url;
    const source = 'import {decompressMtx as decode} from ' + JSON.stringify(real)
      + ';export function decompressMtx(bytes,config){globalThis.__pptxMtxProbe(bytes,config);return decode(bytes,config)}';
    return { shortCircuit: true, url: 'data:text/javascript,' + encodeURIComponent(source) };
  },
});
const { createPptxDocumentSession: open } = await session();
const { pptxPreviewResource } = await installed('growth.document.pptx/dist/engine/pptxRuntime/render/presentationProjection.js');
const { readOoxmlArchive, writeOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
hooks.deregister();
after(() => { delete globalThis.__pptxMtxProbe; });

const original = readOoxmlArchive(input);
const mtx = 'ppt/fonts/awesome.fntdata';
const info = session => session.ast().presentation.embeddedFonts[0].variants.regular;
const reference = '30c0dcd407769157fa0dcaae11ad7a85d08f0a5e22baa2dd67a44486fe6c11de';

test('P097 each session registers its own MTX once and returns isolated preview bytes', () => {
  assert.equal(calls.length, 0);
  const first = open(file, input);
  try {
    assert.equal(calls.length, 1);
    assert.equal(info(first).encoding, 'eot-mtx');
    const second = open('fresh.pptx', Buffer.from(input));
    try {
      assert.equal(calls.length, 2);
      assert.deepEqual(info(second), info(first));
      assert.equal(info(second).status, 'available');
      const copy = first.readPreviewResource(mtx);
      assert.equal(sha(copy.bytes), reference);
      copy.bytes.fill(0);
      assert.equal(sha(first.readPreviewResource(mtx).bytes), reference);
      assert.equal(calls.length, 2);
      assert.equal(sha(second.readPreviewResource(mtx).bytes), reference);
      assert.equal(calls.length, 2);
      assert.equal(sha(second.readPreviewResource(mtx).bytes), reference);
      assert.equal(calls.length, 2);
      assert.equal(sha(second.readPart(mtx)), sha(original.get(mtx)));
      assert.ok(calls.every(call => call.cap === 64 * 1024 * 1024));
    } finally { second.close(); }
  } finally { first.close(); }
});

test('P097 same name and length, modified header or malformed stream must revalidate', () => {
  const alt = Buffer.from(original.get(mtx));
  const count = calls.length;
  alt[28] ^= 1;
  const modified = new Map(original);
  modified.set(mtx, alt);
  const valid = open(file, writeOoxmlArchive(modified));
  try {
    assert.equal(info(valid).status, 'available');
    assert.equal(sha(valid.readPreviewResource(mtx).bytes), reference);
    assert.equal(calls.length, count + 1);
  } finally { valid.close(); }
  const start = alt.length - alt.readUInt32LE(4);
  alt.fill(0, start);
  const damaged = open(file, writeOoxmlArchive(modified));
  try {
    assert.equal(info(damaged).status, 'unsupported');
    assert.equal(info(damaged).resourceId, undefined);
    assert.throws(() => damaged.readPreviewResource(mtx), /not found/);
    assert.equal(sha(damaged.readPart(mtx)), sha(alt));
    assert.equal(calls.length, count + 2);
  } finally { damaged.close(); }
  alt.set(original.get(mtx));
  const restored = open(file, writeOoxmlArchive(modified));
  try {
    assert.equal(info(restored).status, 'available');
    assert.equal(info(restored).encoding, 'eot-mtx');
    assert.equal(sha(restored.readPreviewResource(mtx).bytes), reference);
    assert.equal(calls.length, count + 3);
  } finally { restored.close(); }
});

test('Resource lookup follows the current immutable AST and reads MIME from the active revision', () => {
  const session = open(file, input);
  try {
    const ast = session.ast();
    assert.ok(Object.isFrozen(ast.resourcePaths));
    assert.equal(pptxPreviewResource(ast, mtx).mimeType, 'font/ttf');
    assert.equal(pptxPreviewResource({ ...ast, resourceMimeTypes: { [mtx]: 'application/octet-stream' } }, mtx).mimeType, 'application/octet-stream');
    assert.equal(pptxPreviewResource({ ...ast, resourcePaths: Object.freeze([]) }, mtx), undefined);
    assert.equal(pptxPreviewResource(ast, mtx).mimeType, 'font/ttf');
    const invalid = 'ppt/fonts/../fonts/awesome.fntdata';
    const changed = { ...ast, resourcePaths: [mtx, invalid] };
    assert.equal(pptxPreviewResource(changed, invalid), undefined);
    assert.ok(pptxPreviewResource(changed, mtx));
    changed.resourcePaths.shift();
    assert.equal(pptxPreviewResource(changed, mtx), undefined);
    assert.throws(() => pptxPreviewResource({}, mtx), /AST/);
  } finally { session.close(); }
});

const manifest = {};
for (const [name,count] of [[file,2],['pptx-55-audio-video-captions.pptx',4],['pptx-81-reusable-survey-prism-model.pptx',2]]) {
  test('Resources remain independent across reads and reopen · ' + name, () => {
    const bytes = read(name);
    const archive = readOoxmlArchive(bytes);
    function inspect(label) {
      const data = Buffer.from(bytes);
      const doc = open(label + '-' + name,data);
      try {
        const parts = doc.ast().source.resources;
        assert.equal(parts.length,count);
        return parts.map(({partPath}) => {
          const expected = partPath === mtx ? reference : sha(archive.get(partPath));
          const first = doc.readPreviewResource(partPath);
          assert.notEqual(first.bytes.buffer,bytes.buffer);
          // A small Buffer.from copy can use the same allocation pool as a preview.
          if (first.bytes.buffer === data.buffer) {
            assert.ok(first.bytes.byteOffset >= data.byteOffset + data.byteLength ||
              data.byteOffset >= first.bytes.byteOffset + first.bytes.byteLength);
          }
          assert.equal(sha(first.bytes),expected);
          const repeat = doc.readPreviewResource(partPath);
          assert.notEqual(first.bytes,repeat.bytes);
          assert.deepEqual(first,repeat);
          first.bytes.fill(0);
          assert.ok(data.equals(bytes),'preview mutation changed document bytes');
          assert.equal(sha(repeat.bytes),expected);
          assert.equal(sha(doc.readPreviewResource(partPath).bytes),expected);
          return {partPath,bytes:repeat.bytes.length,mime:repeat.mimeType,sha:expected};
        });
      } finally {
        doc.close();
        assert.ok(Object.values(doc.retainedState()).every(n=>n===0));
      }
    }
    manifest[name] = inspect('initial');
    assert.deepEqual(inspect('reopened'),manifest[name]);
    writeFileSync(join(output,'parts.json'),JSON.stringify(manifest,null,2)+'\n');
  });
}
