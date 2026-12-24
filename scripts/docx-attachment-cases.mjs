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
import CFB from 'cfb';
import { unzipSync } from 'fflate';

export const attachmentDocument = 'docx-87-reservoir-attachment-return.docx';
export const attachmentName = 'Hydraulic 阀门 87.csv';
export const fallbackImage = 'docx-87-fallback-certificate.png';
export const attachmentFixtures = [attachmentDocument, attachmentName, fallbackImage];

export function attachmentCommand(session, payload, previewImage) {
  const afterParagraphId = session.preview().word.blocks.find(block => block.text?.includes('Registry witness')).id;
  return { kind: 'word.insertFileAttachment', afterParagraphId, fileName: attachmentName,
    base64: payload.toString('base64'), previewImage };
}

export function assertPackageAttachment(documentBytes, payload) {
  const entries = unzipSync(documentBytes);
  const body = Buffer.from(entries['word/document.xml']).toString();
  const relationships = Buffer.from(entries['word/_rels/document.xml.rels']).toString();
  const object = /<o:OLEObject\b[^>]*ProgID="Package"[^>]*r:id="([^"]+)"/u.exec(body);
  assert.ok(object, 'an ordinary Word Package OLE object references the embedded payload');
  assert.match(body, /<v:shape\b[^>]*alt="Hydraulic 阀门 87\.csv"/u);
  const relation = relationships.match(new RegExp('<Relationship Id="' + object[1] + '"[^>]*relationships/oleObject"[^>]*Target="([^"]+)"', 'u'));
  assert.ok(relation, 'the OLE object references the real internal CFB package');
  const packagePart = 'word/' + relation[1];
  const cfb = CFB.read(Buffer.from(entries[packagePart]), { type: 'buffer' });
  assert.equal(cfb.FileIndex[0].clsid.toLowerCase(), '0c00030000000000c000000000000046');
  assert.ok(CFB.find(cfb, '/\x01Ole'));
  const stream = Buffer.from(CFB.find(cfb, '/\x01Ole10Native').content);
  assert.equal(stream.readUInt32LE(0), stream.byteLength - 4);
  assert.equal(stream.readUInt16LE(4), 2);
  const labelEnd = stream.indexOf(0, 6);
  assert.ok(labelEnd > 6);
  const pathEnd = stream.indexOf(0, labelEnd + 1);
  assert.ok(pathEnd > labelEnd);
  const commandLength = stream.readUInt32LE(pathEnd + 5);
  const sizeOffset = pathEnd + 9 + commandLength;
  const dataStart = sizeOffset + 4;
  const dataEnd = dataStart + stream.readUInt32LE(sizeOffset);
  assert.deepEqual(stream.subarray(dataStart, dataEnd), payload);
  let index = dataEnd;
  const names = Array.from({ length: 3 }, () => {
    const length = stream.readUInt32LE(index) * 2;
    const begin = index + 4;
    index = begin + length;
    return stream.subarray(begin, index).toString('utf16le');
  });
  assert.equal(index, stream.byteLength);
  assert.deepEqual(names, Array(3).fill(attachmentName));
  return packagePart;
}

export function assertUpdatedFallback(documentBytes, originalBytes, imageBytes) {
  const now = unzipSync(documentBytes);
  const original = unzipSync(originalBytes);
  const body = Buffer.from(now['word/document.xml']).toString();
  const relations = Buffer.from(now['word/_rels/document.xml.rels']).toString();
  const figure = /<v:shape\b[^>]*id="archive-capsule-preview"[^>]*><v:imagedata\b[^>]*r:id="([^"]+)"/u.exec(body);
  assert.ok(figure);
  assert.notEqual(figure[1], 'rId9');
  const relation = relations.match(new RegExp('<Relationship Id="' + figure[1] + '"[^>]*relationships/image"[^>]*Target="([^"]+)"', 'u'));
  assert.ok(relation);
  assert.deepEqual(Buffer.from(now['word/' + relation[1]]), imageBytes);
  assert.match(body, /<a:blip r:embed="rId9"/u);
  assert.match(relations, /<Relationship Id="rId9"[^>]*Target="media\/image1\.png"/u);
  for (const path of ['word/media/image1.png', 'word/embeddings/archive-report.bin', 'word/embeddings/river-reading.xlsx']) {
    assert.deepEqual(now[path], original[path], path + ' remains byte-identical');
  }
}
