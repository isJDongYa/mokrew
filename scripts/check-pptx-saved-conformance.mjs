import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const [fixtureDirectory, strictFile, transitionalFile, report] = process.argv.slice(2);
assert.ok(report, 'Supply the fixture directory, two actual desktop saves, and the evidence path');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const from = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)));
const { readOoxmlArchive } = await from('document/dist/opc/opc/package.js');
const { parseOoxmlPackageModel, ooxmlContentTypeForPart } = await from('document/dist/opc/ooxml/packageModel.js');
const { OOXML_NAMESPACE } = await from('document/dist/opc/ooxml/namespaces.js');
const { createPptxDocumentSession } = await from('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');

const evidence = [];
for (const [family, sample, file] of [
  ['strict', 'pptx-37-strict-channel-survey.pptx', strictFile],
  ['transitional', 'pptx-71-transitional-survey-panel.pptx', transitionalFile],
]) {
  const original = readFileSync(join(fixtureDirectory, sample));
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
    evidence.push({ sample, file, inputSha256: sha256(original), outputSha256: sha256(written), schema, relationships });
  } finally { reopened.close(); }
}
writeFileSync(report, JSON.stringify(evidence, null, 2) + '\n');
console.log('Saved conformance verified: PPTX-E357 PPTX-V513 PPTX-V514 PPTX-V515');
