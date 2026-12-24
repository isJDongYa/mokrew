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

const name = 'pptx-46-embedded-font-metrics-and-fallback.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-embedded-fonts');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const path = join(fixtures,name);
const bytes = readFileSync(path);
const archive = readOoxmlArchive(bytes);
const open = (source = bytes) => createPptxDocumentSession(path,source);

test('PPTX-P088 reads four native faces and their relationship/preview resources', () => {
  const session = open();
  try {
    const [record] = session.ast().presentation.embeddedFonts;
    assert.equal(record.typeface, 'Echo Ink Fixture Metric');
    assert.deepEqual(Object.keys(record.variants), ['regular','bold','italic','boldItalic']);
    assert.deepEqual(Object.values(record.variants).map(value => value.encoding), ['sfnt','eot','sfnt','eot']);
    for (const [kind,variant] of Object.entries(record.variants)) {
      const extension = variant.encoding === 'eot' ? 'fntdata' : 'ttf';
      assert.equal(variant.resourceId,'ppt/fonts/metric-' + kind + '.' + extension);
      assert.equal(variant.partPath,variant.resourceId);
      assert.equal(variant.status,'available');
      const resource = session.readPreviewResource(variant.resourceId);
      assert.equal(resource.mimeType,'font/ttf');
      assert.equal(resource.bytes.readUInt32BE(0),0x00010000);
      const original = session.readPart(variant.partPath);
      assert.ok(original.equals(Buffer.from(archive.get(variant.partPath))), variant.partPath);
      if (variant.encoding === 'eot') {
        const wrapped = original.subarray(original.length-original.readUInt32LE(4));
        assert.deepEqual(resource.bytes,kind === 'boldItalic' ? Buffer.from(wrapped.map(byte => byte ^ 0x50)) : wrapped);
      } else assert.deepEqual(resource.bytes,original);
    }
  } finally { session.close() }
});

test('Native PPTX save/reopen preserves four font resources and the original missing name', () => {
  const session = open();
  try {
    const before = session.ast().presentation.embeddedFonts;
    const changed = session.apply({ kind: 'presentation.replaceText', search: 'Pressure gauge lettering', replacement: 'Pressure gauge type review', all: true });
    assert.equal(changed.changed,true);
    const written = session.serialize();
    for (const [name,part] of archive) if (name !== 'ppt/slides/slide1.xml') assert.deepEqual(readOoxmlArchive(written).get(name),part,name);
    const reopened = open(written);
    try {
      assert.deepEqual(reopened.ast().presentation.embeddedFonts,before);
      assert.equal(reopened.ast().presentation.slides[1].elements.find(shape => shape.id === '4').textBody.paragraphs[1].runs[0].fontFamily,
        'Echo Ink Absent Slide Typeface 64');
      assert.match(reopened.ast().presentation.slides[0].elements.find(shape => shape.id === '2').text,/type review/u);
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-46-embedded-fonts-native-reopened.pptx'),written);
  } finally { session.close() }
});
