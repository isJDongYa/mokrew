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

const name = 'pptx-51-ole-embedded-linked-and-fallback.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-ole-fallback');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive,writeOoxmlArchive } = await load('document/dist/opc/opc/package.js');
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

test('P098 a External OLE alternative can lend a preview only for the same object, without enabling package editing',()=>{
  const part='ppt/slides/slide1.xml';
  const original=Buffer.from(archive.get(part)).toString();
  const native=original.match(/<p:oleObj\b[^>]*>[\s\S]*?<\/p:oleObj>/u)?.[0];
  assert.ok(native);
  const selected=native.replace(/<p:pic>[\s\S]*?<\/p:pic>/u,'');
  assert.doesNotMatch(selected,/<p:pic/u);
  for(const [source,same] of [[native,true],[native.replace('rIdWorkbook"','rIdArchive"'),false],
    [native.replace('Excel.Sheet.12','Package'),false],[native.replace('Valve workbook','Other'),false],
    [native.replace('rIdWorkbookThumb','rIdArchive'),false],[native.replace('r:embed=','r:link='),false]]){
    const entries=new Map(archive);
    const wrapper='<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml">'
      +'<mc:Choice Requires="v">'+selected+'</mc:Choice><mc:Fallback>'+source+'</mc:Fallback></mc:AlternateContent>';
    entries.set(part,Buffer.from(original.replace(native,wrapper)));
    const input=writeOoxmlArchive(entries);
    const d=open(input);
    try{
      const s=slides(d)[0];
      const shape=objects(s)[0];
      const inspect=item=>{
        assert.equal(item.embeddedObject.relationshipId,'rIdWorkbook');
        assert.equal(item.embeddedObject.sourcePartPath,'ppt/embeddings/valve-workbook.xlsx');
        assert.equal(item.embeddedObject.editableWorkbook,undefined);
        assert.equal(item.embeddedObject.fallback?.resourceId,same?'ppt/media/ole-workbook.png':undefined);
      };
      inspect(shape);
      assert.deepEqual(d.serialize(),input);
      const moved={...shape.bounds,x:shape.bounds.x+5000};
      d.apply({kind:'presentation.setShapeTransform',slideId:s.id,shapeId:shape.id,bounds:moved});
      const result=d.serialize();
      const again=open(result);
      try{
        inspect(objects(slides(again)[0])[0]);
        assert.deepEqual(objects(slides(again)[0])[0].bounds,moved);
      }finally{again.close()}
      const parts=readOoxmlArchive(result);
      for(const [name,data] of entries)if(name!==part)assert.deepEqual(parts.get(name),data,name);
      const xml=Buffer.from(parts.get(part)).toString();
      assert.equal((xml.match(/<p:oleObj\b/gu)||[]).length,3);
      assert.match(xml,/<mc:Choice\b/u);
      assert.match(xml,/<mc:Fallback\b/u);
    }finally{d.close()}
  }
});
