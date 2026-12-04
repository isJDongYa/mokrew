import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-51-ole-embedded-linked-and-fallback.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-ole-fallback');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const path = join(fixtures,name);
const bytes = readFileSync(path);
const archive = readOoxmlArchive(bytes);
const open = (source = bytes) => createPptxDocumentSession(path,source);
const slides = session => session.ast().presentation.slides;
const objects = slide => slide.elements.filter(shape => shape.type === 'embedded-object');

test('PPTX-P109, P194 and P195 resolve legacy relationships, source bytes, object properties and authored fallback images', () => {
  const session = open();
  try {
    const [[workbook, incident], [linked, absent, unsupported]] = slides(session).map(objects);
    assert.deepEqual([workbook,incident].map(item => item.embeddedObject.sourcePartPath),
      ['ppt/embeddings/valve-workbook.xlsx','ppt/embeddings/incident-archive.bin']);
    assert.deepEqual([workbook,incident].map(item => [
      item.embeddedObject.sourceRelationshipType.split('/').at(-1), item.embeddedObject.showAsIcon, item.embeddedObject.programId,
    ]),[['package',false,'Excel.Sheet.12'],['oleObject',true,'Package']]);
    assert.equal(linked.embeddedObject.kind,'linked');
    assert.equal(linked.embeddedObject.externalTarget,'https://example.invalid/inspection/linked-valve.xlsx');
    assert.equal(linked.embeddedObject.automaticUpdate,false);
    assert.equal(absent.embeddedObject.fallback,undefined);
    assert.equal(unsupported.embeddedObject.fallback.mimeType,'image/x-emf');
    assert.deepEqual([workbook,incident].map(item => item.embeddedObject.fallback.resourceId),
      ['ppt/media/ole-workbook.png','ppt/media/ole-archive.png']);
    assert.deepEqual([workbook,incident].map(item => [item.embeddedObject.thumbnailWidth,item.embeddedObject.thumbnailHeight]),
      [[4960000,2620000],[4960000,2620000]]);
    for (const shape of [workbook,incident]) {
      const source = shape.embeddedObject.sourcePartPath;
      const fallback = shape.embeddedObject.fallback.resourceId;
      assert.equal(shape.embeddedObject.byteLength,archive.get(source).byteLength);
      assert.ok(session.readPart(source).equals(Buffer.from(archive.get(source))));
      const preview = session.readPreviewResource(fallback);
      assert.equal(preview.mimeType,'image/png');
      assert.ok(preview.bytes.equals(Buffer.from(archive.get(fallback))));
      assert.throws(() => session.readPreviewResource(source),/resource was not found/u);
    }
    assert.ok(session.serialize().equals(bytes));
  } finally { session.close() }
});

test('Resizing native OLE, save and reopen preserve every embedded source, thumbnail and relationship bytes', () => {
  const session = open();
  try {
    const [workbook, incident] = objects(slides(session)[0]);
    const bounds = { ...workbook.bounds, x: workbook.bounds.x + 340000, y: workbook.bounds.y + 180000 };
    const result = session.apply({ kind: 'presentation.setShapeTransform', slideId: slides(session)[0].id, shapeId: workbook.id, bounds });
    assert.equal(result.changed,true);
    assert.equal(session.state().legacyFallbackCount,0);
    const edited = session.serialize();
    const changed = readOoxmlArchive(edited);
    for (const [part, content] of archive) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(changed.get(part),content,part);
    const reopened = open(edited);
    try {
      assert.equal(objects(slides(reopened)[0])[0].id,workbook.id);
      assert.deepEqual(objects(slides(reopened)[0])[0].bounds,bounds);
      assert.deepEqual(objects(slides(reopened)[0])[0].embeddedObject,workbook.embeddedObject);
      assert.deepEqual(objects(slides(reopened)[0])[1],incident);
      assert.deepEqual(objects(slides(reopened)[1]),objects(slides(session)[1]));
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-51-ole-fallback-native-reopened.pptx'),edited);
  } finally { session.close() }
});
