import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-73-native-shape-picture-appearance.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-shape-appearance');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = module => import(pathToFileURL(join(tree,'node_modules/@mokrew',module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const file = join(fixtures,name);
const original = readFileSync(file);
const archive = readOoxmlArchive(original);
const bitmap = readFileSync(join(fixtures,'pptx-73-shape-picture-fill-source.png'));
const open = (bytes = original) => createPptxDocumentSession(file,bytes);
const slide = (session,index) => session.ast().presentation.slides[index];
const shape = (session,index,id) => slide(session,index).elements.find(item => item.id === id);
const decode = bytes => new TextDecoder().decode(bytes);
const effectDefinitions = [
  ['PPTX-E181','outerShdw',{radius:8,color:'#19263b',opacity:85,direction:0,distance:22},/blurRad="101600" dist="279400" dir="0"/u],
  ['PPTX-E182','softEdge',{radius:16},/rad="203200"/u],
  ['PPTX-E183','glow',{radius:22,color:'#e1184a',opacity:100},/rad="279400"/u],
  ['PPTX-E184','reflection',{radius:2,opacity:65,distance:4,extent:60},/blurRad="25400" dist="50800"/u],
];

function preservedExcept(written, changed) {
  for (const [part,data] of archive) if (!changed.includes(part)) assert.ok(Buffer.from(data).equals(Buffer.from(written.get(part))),part);
}
function saved(name,bytes) {
  mkdirSync(output,{recursive:true});
  writeFileSync(join(output,name),bytes);
}

test('PPTX-E181–E184 draw four independently editable shape effects using native effectLst children', () => {
  const session = open();
  try {
    for (const [index,[id,effect,settings,attrs]] of effectDefinitions.entries()) {
      const shapeId = String(index+4);
      const command = { kind:'presentation.setShapeEffect',slideId:slide(session,0).id,shapeId,effect,settings };
      assert.equal(shape(session,0,shapeId).effects.length,0);
      assert.equal(session.apply(command).changed,true,id);
      assert.equal(session.apply(command).changed,false,id);
      assert.equal(shape(session,0,shapeId).effects[0].type,effect);
      const bytes = readOoxmlArchive(session.serialize());
      const xml = decode(bytes.get('ppt/slides/slide1.xml'));
      assert.match(xml,new RegExp('<a:' + effect + '\\b[^>]*' + attrs.source));
      preservedExcept(bytes,['ppt/slides/slide1.xml']);
      const still = open(session.serialize());
      try {
        assert.deepEqual(shape(still,0,shapeId).effects,shape(session,0,shapeId).effects,id);
        assert.equal(still.apply({ ...command,settings:null }).changed,true);
        assert.equal(shape(still,0,shapeId).effects.length,0);
        assert.equal(still.state().legacyFallbackCount,0);
      } finally { still.close(); }
    }
    assert.equal(session.state().legacyFallbackCount,0);
    saved('pptx-73-native-shape-effects-reopened.pptx',session.serialize());
  } finally { session.close() }
});

test('PPTX-E178 imports local PNG bytes into native stretch/tile shape fill and reopens its relationships', () => {
  const session = open();
  try {
    const slideId = slide(session,1).id;
    for (const [shapeId,mode] of [['4','stretch'],['5','tile']]) {
      const command = { kind:'presentation.setShapePictureFill',slideId,shapeId,fill:{ mode,mimeType:'image/png',dataBase64:bitmap.toString('base64') } };
      assert.equal(session.apply(command).changed,true);
      const fill = shape(session,1,shapeId).fill;
      assert.equal(fill.kind,'image');
      assert.equal(fill.mode,mode);
      assert.ok(Buffer.from(readOoxmlArchive(session.serialize()).get(fill.partPath)).equals(bitmap));
    }
    const bytes = session.serialize();
    const edited = readOoxmlArchive(bytes);
    const slideXml = decode(edited.get('ppt/slides/slide2.xml'));
    assert.match(slideXml,/<a:blipFill><a:blip r:embed="rId\d+"\s*\/><a:srcRect\s*\/><a:stretch><a:fillRect\s*\/><\/a:stretch><\/a:blipFill>/u);
    assert.match(slideXml,/<a:blipFill><a:blip r:embed="rId\d+"\s*\/><a:srcRect\s*\/><a:tile sx="100000" sy="100000"/u);
    preservedExcept(edited,['ppt/slides/slide2.xml','ppt/slides/_rels/slide2.xml.rels','[Content_Types].xml']);
    const reopened = open(bytes);
    try {
      const fill = shape(reopened,1,'4').fill;
      assert.deepEqual(fill,shape(session,1,'4').fill);
      assert.equal(shape(reopened,1,'5').fill.mode,'tile');
      assert.equal(reopened.apply({kind:'presentation.setShapeStyle',slideId,shapeId:'4',fill:{color:'#5682AC'}}).changed,true);
      assert.equal(readOoxmlArchive(reopened.serialize()).has(fill.partPath),false);
      assert.equal(reopened.state().legacyFallbackCount,0);
    } finally { reopened.close(); }
    assert.equal(session.state().legacyFallbackCount,0);
    saved('pptx-73-native-shape-picture-fill-reopened.pptx',bytes);
  } finally { session.close() }
});
