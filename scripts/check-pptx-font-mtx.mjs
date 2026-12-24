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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-50-mtx-compressed-embedded-font.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-font-mtx');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const path = join(fixtures,name);
const bytes = readFileSync(path);
const archive = readOoxmlArchive(bytes);
const open = (source = bytes) => createPptxDocumentSession(path,source);
const tables = font => new Map(Array.from({ length: font.readUInt16BE(4) }, (_, index) => {
  const directory = 12 + index * 16;
  const start = font.readUInt32BE(directory + 8);
  const size = font.readUInt32BE(directory + 12);
  return [font.toString('ascii',directory,directory+4), font.subarray(start,start+size)];
}));
// The original and renamed fixtures have the same font tables but distinct
// display names. Both memory and cold reopen must retain the authored label.
const referenceName = Buffer.from(archive.get('ppt/presentation.xml')).toString('utf8')
  .match(/typeface="((?:Echo Ink|mokrew) Metric Icon Reference)"/u)?.[1];
assert.ok(referenceName);
function assertCompressedFont(session) {
  const fonts = session.ast().presentation.embeddedFonts;
  assert.deepEqual(fonts.map(font => [font.typeface,font.variants.regular.encoding]), [
    ['FontAwesome','eot-mtx'], [referenceName,'sfnt'],
  ]);
  const [mtx, ttf] = fonts.map(font => {
    const variant = font.variants.regular;
    assert.equal(variant.status,'available');
    assert.ok(session.readPart(variant.partPath).equals(Buffer.from(archive.get(variant.partPath))));
    const loaded = session.readPreviewResource(variant.resourceId);
    assert.equal(loaded.mimeType,'font/ttf');
    assert.equal(loaded.bytes.readUInt32BE(0),0x00010000);
    return tables(loaded.bytes);
  });
  for (const name of ['cmap','hmtx','hhea','maxp','name']) assert.ok(mtx.get(name)?.equals(ttf.get(name)),name);
  assert.ok(session.readPart(fonts[0].variants.regular.partPath).readUInt32LE(12) & 4,'original bytes really use MTX');
}

test('PPTX-R035 materializes authentic MTX font metrics and keeps the original compressed EOT after AST save/reopen', () => {
  const session = open();
  try {
    assertCompressedFont(session);
    assert.equal(session.apply({ kind: 'presentation.replaceText', search: 'Compressed typeface verification',
      replacement: 'Compressed typeface verified' }).changed,true);
    const edited = session.serialize();
    const reopened = open(edited);
    try {
      assertCompressedFont(reopened);
      assert.match(reopened.ast().presentation.slides[0].elements[0].text,/typeface verified/u);
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-50-mtx-font-native-reopened.pptx'),edited);
  } finally { session.close() }
});
