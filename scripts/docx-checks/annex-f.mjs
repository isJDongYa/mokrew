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
import { documentCheck, installed, packageFile } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'annex-f');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { predefinedWordPageBorder } = await installed('growth.document.docx/dist/ui/word-page-art-borders.js');

const docxAssets = packageFile('growth.document.docx/assets/');
const art = readFileSync(docxAssets + 'ooxml-art-borders/OfficeOpenXML-WordprocessingMLArtBorders.zip');
const fixtures = checkFiles.fixtures;
const sides = ['top', 'bottom', 'left', 'right', 'topLeft', 'topRight', 'bottomLeft', 'bottomRight'];
const styles = ['apples', 'palmsColor', 'waveline'];
const schemaFamilies = ['Strict', 'Transitional'];

test('DOCX-V006 maps every official Annex F image to its proper Strict and Transitional ST_Border name and position', () => {
  assert.equal(createHash('sha256').update(art).digest('hex'), 'f9894d9a26f7b59ba2b233fe87930c9f0a1ec17967fe66f3d2ddf83b79c631ff');
  const assets = unzipSync(art);
  assert.equal(Object.keys(assets).length, 1320);
  for (const family of schemaFamilies) {
    const schema = Buffer.from(unzipSync(readFileSync(packageFile(`document/assets/ooxml-schemas/OfficeOpenXML-XMLSchema-${family}.zip`)))['wml.xsd']).toString();
    const border = /<xsd:simpleType name="ST_Border">([\s\S]+?)<\/xsd:simpleType>/u.exec(schema)[1];
    const enumerations = [...border.matchAll(/<xsd:enumeration value="([^"]+)"/gu)].map(match => match[1]);
    assert.equal(enumerations.length, 193);
    const found = new Set(enumerations.flatMap(style => sides.map(side => predefinedWordPageBorder(style, side).split('/').at(-1)).filter(Boolean)));
    assert.deepEqual([...found].sort(), Object.keys(assets).sort());
    assert.equal(predefinedWordPageBorder('custom', 'top'), '');
    assert.equal(predefinedWordPageBorder('palmsColor', 'top'), '/office-art-borders/palmsColo_top.png');
    assert.equal(predefinedWordPageBorder('waveline', 'topRight'), '/office-art-borders/waveLine_topRight.png');
  }
});

for (const family of schemaFamilies) test(`DOCX-V006 renders ${family} stock-art style values and preserves them in the native save/reopen`, async () => {
  const name = `docx-99-${family.toLowerCase()}-annex-f-art-borders.docx`;
  const input = readFileSync(join(fixtures, name));
  const session = open(name, input);
  const read = model => model.ast().word.sections.map(section => Object.values(section.pageLayout.pageBorders.edges).map(edge => edge.style));
  const before = read(session);
  assert.deepEqual(before, styles.map(style => Array(4).fill(style)));
  const p = session.ast().word.blocks.find(block => block.text === 'Art border apples');
  session.apply({ kind: 'word.setParagraph', paragraphId: p.id, runs: [{ text: 'Art border apples verified' }] });
  const saved = session.save();
  const originalParts = unzipSync(input);
  const savedParts = unzipSync(saved);
  const documentPart = session.ast().mainPart.path;
  assert.deepEqual(Object.keys(savedParts).sort(), Object.keys(originalParts).sort());
  const changed = Object.keys(savedParts).filter(path => !Buffer.from(savedParts[path]).equals(Buffer.from(originalParts[path])));
  assert.deepEqual(changed, [documentPart]);
  const reopened = open(name, saved);
  assert.equal((await reopened.validateSchema()).issueCount, 0);
  assert.deepEqual(read(reopened), before);
  assert.ok(reopened.ast().word.blocks.some(block => block.text === 'Art border apples verified'));
  assert.doesNotMatch(reopened.readPart('word/document.xml').toString(), /office-art-borders|\.png/u);
});
