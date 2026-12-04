import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-51-ole-embedded-linked-and-fallback.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-attachments');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { readOfficeFileAttachment } = await load('document/dist/opc/ooxml/embeddedFile.js');
const path = join(fixtures,name);
const bytes = readFileSync(path);
const archive = readOoxmlArchive(bytes);
const open = (source = bytes) => createPptxDocumentSession(path,source);
const firstSlide = session => session.ast().presentation.slides[0];
const fileName = '水压附件.pptx';

test('PPTX-E212 inserts a native package attachment, preserving Unicode filename, nested source bytes and fallback PNG after save and reopen', () => {
  const session = open();
  try {
    const slideId = firstSlide(session).id;
    const command = { kind: 'presentation.addAttachment', slideId, fileName, base64: bytes.toString('base64'),
      bounds: { x: 900000, y: 4850000, width: 7900000, height: 1410000 },
      previewBase64: Buffer.from(archive.get('ppt/media/ole-archive.png')).toString('base64'),
    };
    assert.throws(() => session.apply({ ...command, fileName: '../report.pptx' }),/Invalid PPTX attachment filename/u);
    assert.throws(() => session.apply({ ...command, base64: '%%%bad' }),/Invalid PPTX attachment bytes/u);
    assert.ok(session.serialize().equals(bytes));
    const changed = session.apply(command);
    assert.equal(changed.changed,true);
    assert.equal(session.state().legacyFallbackCount,0);
    const source = session.serialize();
    const edited = readOoxmlArchive(source);
    const reopened = open(source);
    try {
      const item = firstSlide(reopened).elements.find(shape => shape.name === fileName);
      assert.equal(item.type,'embedded-object');
      const data = item.embeddedObject;
      assert.equal(data.kind,'embedded');
      assert.equal(data.programId,'Package');
      assert.equal(data.showAsIcon,true);
      assert.ok(data.sourcePartPath.startsWith('ppt/embeddings/oleObject'));
      assert.ok(changed.changedParts.includes(data.sourcePartPath));
      assert.ok(changed.changedParts.includes(data.fallback.resourceId));
      const attached = readOfficeFileAttachment(reopened.readPart(data.sourcePartPath));
      assert.equal(attached.name,fileName);
      assert.ok(Buffer.from(attached.bytes).equals(bytes));
      assert.ok(reopened.readPreviewResource(data.fallback.resourceId).bytes.equals(Buffer.from(archive.get('ppt/media/ole-archive.png'))));
      assert.equal(data.mimeType,'application/vnd.openxmlformats-officedocument.oleObject');
      assert.match(new TextDecoder().decode(edited.get('ppt/slides/slide1.xml')),/<p:oleObj [^>]+progId="Package" showAsIcon="1"/u);
    } finally { reopened.close() }
    for (const [part, content] of archive) if (!changed.changedParts.includes(part)) assert.deepEqual(edited.get(part),content,part);
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-51-attachment-native-reopened.pptx'),source);
  } finally { session.close() }
});
