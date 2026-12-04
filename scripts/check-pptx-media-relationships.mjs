import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-media-relationships');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const original = join(fixtures, 'pptx-78-narration-and-saved-timings.pptx');
const replacement = readFileSync(join(fixtures, 'pptx-53-harbor-cue.wav'));
const sourcePart = 'ppt/media/harbor-cue.wav';
const slidePart = 'ppt/slides/slide1.xml';
const relationshipPart = 'ppt/slides/_rels/slide1.xml.rels';

test('PPTX-E354 edit preserves a second shape using the same OPC relationship IDs and a separate alias to the original media part', async () => {
  const entries = unzipSync(readFileSync(original));
  const sourceXml = Buffer.from(entries[slidePart]).toString();
  const existing = [...sourceXml.matchAll(/<p:pic\b[^>]*>[\s\S]*?<\/p:pic>/gu)].map(result => result[0]).find(picture => /<p:cNvPr\b[^>]*\bid="91"/u.test(picture));
  assert.match(existing, /r:link="rIdFixtureAudio"/u);
  const duplicate = existing.replace(/(<p:cNvPr\b[^>]*\bid=")91"/u, '$1191"');
  assert.match(duplicate, /<p:cNvPr\b[^>]*\bid="191"/u);
  entries[slidePart] = Buffer.from(sourceXml.replace(existing, () => existing + duplicate));
  const input = createPptxDocumentSession(original, zipSync(entries));
  let saved;
  try {
    const slide = input.ast().presentation.slides[0];
    assert.ok(slide.elements.some(shape => shape.id === '191' && shape.resourceId === sourcePart));
    assert.equal((await input.validateSchema({})).invalidParts, 0);
    const edit = input.apply({ kind: 'presentation.replaceAudio', slideId: slide.id, shapeId: '91',
      name: 'local.wav', mimeType: 'audio/wav', dataBase64: replacement.toString('base64') });
    assert.equal(edit.changed, true);
    assert.equal(input.state().legacyFallbackCount, 0);
    saved = input.serialize();
  } finally { input.close() }
  mkdirSync(output, { recursive: true });
  const file = join(output, 'pptx-78-replace-one-of-two-shared-media-shapes.pptx');
  writeFileSync(file, saved);
  const after = createPptxDocumentSession(file, readFileSync(file));
  try {
    const models = after.ast().presentation.slides[0].elements;
    const edited = models.find(shape => shape.id === '91');
    const retained = models.find(shape => shape.id === '191');
    assert.notEqual(edited.relationshipId, retained.relationshipId);
    assert.equal(retained.relationshipId, 'rIdFixtureAudio');
    assert.equal(retained.resourceId, sourcePart);
    assert.notEqual(edited.resourceId, sourcePart);
    assert.deepEqual(after.readPreviewResource(edited.resourceId).bytes, replacement);
    assert.deepEqual(after.readPreviewResource(retained.resourceId).bytes, Buffer.from(entries[sourcePart]));
    assert.match(after.entries().get(relationshipPart).toString(), /<Relationship Id="rIdHarborCue" [^>]*Target="\.\.\/media\/harbor-cue\.wav"/u);
    for (const [part, data] of after.entries()) if (![slidePart, relationshipPart, edited.resourceId].includes(part)) {
      assert.deepEqual(data, Buffer.from(entries[part]), part);
    }
    assert.equal((await after.validateSchema({})).invalidParts, 0);
  } finally { after.close() }
});
