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
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-metadata');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const fixture = join(fixtures, 'pptx-41-sync-and-programmable-tags.pptx');
const bytes = readFileSync(fixture);
const open = (source = bytes) => createPptxDocumentSession(fixture, source);

function assertMetadata(presentation) {
  const slide = presentation.slides[0];
  const { slideSync, tags: [slideTags] } = slide.attachedMetadata;
  assert.equal(slideSync.partPath, 'ppt/slideUpdateInfo/slideUpdateInfo1.xml', 'PPTX-P082');
  assert.equal(slideSync.readable, true, 'PPTX-P082');
  assert.equal(slideSync.serverSlideId, 'maintenance-west-9', 'PPTX-P082');
  assert.equal(slideSync.serverModifiedAt, '2026-10-12T08:00:00Z', 'PPTX-P082');
  assert.equal(slideSync.clientInsertedAt, '2026-10-12T12:15:00Z', 'PPTX-P082');
  assert.deepEqual(slideSync.server, {
    relationshipId: 'rId1', targetMode: 'External', target: 'https://planning.example.invalid/library/templates.pptx',
  }, 'PPTX-P083');
  assert.deepEqual(presentation.htmlPublication, {
    partPath: 'ppt/presProps.xml', title: 'Harbor maintenance notice', relationshipId: 'rId1',
    showSpeakerNotes: false, outputProfile: undefined,
    location: { relationshipId: 'rId1', targetMode: 'External', target: 'https://planning.example.invalid/pub/harbor.html' },
  }, 'PPTX-P084');
  assert.equal(slideTags.partPath, 'ppt/tags/tag2.xml', 'PPTX-P085');
  assert.equal(slideTags.declared, true, 'PPTX-P085');
  assert.deepEqual(slideTags.items, [{ name: 'SHIFT_CODE', value: 'West watch' }, { name: 'BLOCK', value: '09' }], 'PPTX-P086');
  const { tags: [tags], attachments: [payload] } = presentation.attachedMetadata;
  assert.equal(tags.partPath, 'ppt/tags/tag1.xml', 'PPTX-P085');
  assert.equal(tags.declared, true, 'PPTX-P085');
  assert.deepEqual(tags.items, [
    { name: 'PROJECT_PHASE', value: 'Maintenance' }, { name: 'RELEASE_CHANNEL', value: 'field-lab' },
  ], 'PPTX-P086');
  assert.equal(payload.partPath, 'customXml/harborPlanning.xml', 'PPTX-P086');
  assert.equal(payload.contentType, 'application/xml', 'PPTX-P086');
  assert.equal(payload.bytes, unzipSync(bytes)[payload.partPath].byteLength, 'PPTX-P086');
  assert.deepEqual(presentation.package.propertyParts, {
    core: 'docProps/core.xml', extended: 'docProps/app.xml', custom: 'docProps/custom.xml',
  }, 'PPTX-P087');
  assert.equal(presentation.package.properties.custom.find(property => property.name === 'HarborNotice')?.value, 'West window', 'PPTX-P087');
}

test('PPTX-P082 PPTX-P083 PPTX-P084 PPTX-P085 PPTX-P086 PPTX-P087 parse legacy locations, ancillary parts, and OPC properties', () => {
  const session = open();
  try { assertMetadata(session.ast().presentation); } finally { session.close(); }
});

test('PPTX-E353 preserves the sync, publish and tags graph when editing text and saving the native AST', () => {
  const session = open();
  let saved;
  try {
    const change = session.apply({ kind: 'presentation.replaceText', search: 'Maintenance window', replacement: 'Reviewed maintenance' });
    assert.equal(change.changed, true);
    assert.equal(session.ast().presentation.slides[0].elements[0].text, 'Reviewed maintenance');
    saved = session.serialize();
  } finally { session.close(); }
  const original = unzipSync(bytes);
  const reopenedData = unzipSync(saved);
  for (const part of Object.keys(original)) {
    if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(reopenedData[part], original[part], part);
  }
  assert.match(Buffer.from(reopenedData['ppt/slides/slide1.xml']).toString(), /<p:custDataLst><p:tags r:id="rId4"\s*\/>/u);
  const reopened = open(saved);
  try {
    assertMetadata(reopened.ast().presentation);
    assert.equal(reopened.ast().presentation.slides[0].elements[0].text, 'Reviewed maintenance');
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-41-metadata-retained-reopened.pptx'), saved);
});
