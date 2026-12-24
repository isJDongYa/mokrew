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
import { readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { installed } from './document-check.mjs';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { decks, session } from './pptx-checks/support/deck.mjs';

const [strictFile,transitionalFile] = process.argv.slice(2);
assert.ok(strictFile && transitionalFile, 'Supply the Strict packageEditing and Transitional transitionalCompatibility desktop saves');
const { read, output, build } = decks('saved-conformance');
const { readOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { parseOoxmlPackageModel, ooxmlContentTypeForPart } = await installed('document/dist/opc/ooxml/packageModel.js');
const { OOXML_NAMESPACE } = await installed('document/dist/opc/ooxml/namespaces.js');
const { createPptxDocumentSession } = await session();

const evidence = [];
for (const [family, sample, file] of [
  ['strict', 'pptx-37-strict-channel-survey.pptx', strictFile],
  ['transitional', 'pptx-71-transitional-survey-panel.pptx', transitionalFile],
]) {
  const original = read(sample);
  const written = readFileSync(file);
  assert.notEqual(sha256(written), sha256(original), 'the actual desktop saved a changed presentation');
  const entries = readOoxmlArchive(written);
  const model = parseOoxmlPackageModel(entries);
  const relationships = [];
  for (const set of model.relationshipSets) {
    for (const relationship of set.relationships) {
      const { id, type, resolvedTarget, target, targetMode } = relationship;
      if (targetMode === 'External') {
        assert.ok(target);
        relationships.push({ source: set.sourcePart, id, type, target, targetMode });
        continue;
      }
      assert.equal(targetMode, 'Internal', id);
      const part = resolvedTarget.replace(/[?#].*$/u, '');
      assert.ok(entries.has(part), set.sourcePart + ' → ' + part);
      const mediaType = ooxmlContentTypeForPart(model.contentTypes, part);
      assert.ok(mediaType, part);
      relationships.push({ source: set.sourcePart, id, type, target, part, mediaType, targetMode });
    }
  }
  const reopened = createPptxDocumentSession(file, written);
  try {
    const schema = await reopened.validateSchema({});
    assert.deepEqual([schema.family, schema.invalidParts], [family, 0]);
    assert.ok(schema.checkedParts > 0);
    const { presentation } = reopened.ast();
    assert.equal(presentation.conformance, family);
    if (family === 'strict') {
      const property = relationships.find(row => row.type === OOXML_NAMESPACE.strictRelationshipAttributes + '/customProperties');
      assert.equal(property?.mediaType, 'application/vnd.openxmlformats-officedocument.custom-properties+xml');
      assert.equal(presentation.package.properties.custom.find(item => item.name === 'Reviewed rows')?.value, 21);
    } else {
      const drawing = relationships.find(row => row.type === OOXML_NAMESPACE.relationshipAttributes + '/vmlDrawing');
      assert.equal(drawing?.part, 'ppt/drawings/legacyIndicator1.vml');
      assert.equal(drawing?.mediaType, 'application/vnd.openxmlformats-officedocument.vmlDrawing');
      const image = relationships.find(row => row.source === drawing.part && row.part === 'ppt/media/legacyIndicator.png');
      assert.equal(image?.mediaType, 'image/png');
      assert.equal(presentation.slides[0].legacy.preview[0].resourceId, image.part);
      assert.equal(presentation.slides[0].background.fill.color, '#FBF2DC');
    }
    evidence.push({ sample, file:basename(file), inputSha256: sha256(original), outputSha256: sha256(written), schema, relationships });
  } finally { reopened.close(); }
}
writeFileSync(join(output,'report.json'), JSON.stringify({build,evidence}, null, 2) + '\n');
console.log('Saved conformance verified: PPTX-E357 PPTX-V513 PPTX-V514 PPTX-V515');
