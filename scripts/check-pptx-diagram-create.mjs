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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-diagram-create');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const { compilePptxArchive } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/compiler/package.js')).href);
const { readOoxmlArchive } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/document/dist/opc/opc/package.js')).href);
const { validateOoxmlSchema } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/document/dist/opc/ooxml/schemaValidation.js')).href);
const fixture = join(fixtures, 'pptx-72-native-list-and-picture-to-smartart.pptx');
const original = readFileSync(fixture);
const open = input => createPptxDocumentSession(fixture, input);
const slides = session => session.ast().presentation.slides;
const diagram = (session, index) => slides(session)[index].elements.find(shape => shape.type === 'diagram');
const labels = ['Read intake pressure', 'Compare the morning log', 'Approve the outlet gate'];
const captions = ['Intake status indicator', 'Discharge runner & valves'];
const images = ['ppt/media/intakeCaption.png', 'ppt/media/dischargeCaption.png'];
const diagramsBySlide = (session, id) => slides(session).find(slide => slide.id === id).elements.find(item=>item.type==='diagram');
const readNodes = (session, slideId, shapeId, selector = {}) => session.preview({ view:'pptx-agent-ast',
  selector:{ scope:'diagram',slideId,shapeId,...selector } }).pptx.nodes;
const previewImageSources = shape => shape.diagram.drawing.filter(item=>item.fill?.kind==='image').map(item=>item.fill);
function checkChangedParts(receipt,bytes) {
  const before=unzipSync(original),after=unzipSync(bytes);
  const files=new Set([...Object.keys(before),...Object.keys(after)]);
  const changed=[...files].filter(name=>!name.endsWith('/') &&
    (!before[name]||!after[name]||!Buffer.from(before[name]).equals(after[name]))).sort();
  assert.deepEqual([...receipt.changedParts].sort(),changed);
}

function validateNative(bytes, shape, slidePart) {
  const parts = unzipSync(bytes);
  const selected = [slidePart, ...Object.values(shape.diagram.parts)]
    .map(path => ({ path, contentType: 'application/xml' }));
  const schema = validateOoxmlSchema(new Map(Object.entries(parts)), selected, 'transitional');
  assert.equal(schema.checkedParts, 5);
  assert.equal(schema.skippedParts, 1, 'the remaining cache conforms to the Microsoft drawing extension');
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  for (const part of selected) assert.ok(parts[part.path].length > 50, part.path);
}

test('PPTX-E220 converts the actual list into native editable SmartArt and retains the original slide anchor', () => {
  const native = open(original);
  let bytes, created;
  try {
    const snapshot = native.ast();
    const initial = slides(native)[0].elements[0];
    assert.ok(initial.textBody.paragraphs.every(paragraph => paragraph.bullet.kind === 'character'));
    assert.deepEqual(initial.textBody.paragraphs.map(paragraph => paragraph.text), labels);
    const receipt=native.apply({ kind: 'presentation.convertListToDiagram', slideId: slides(native)[0].id, shapeId: initial.id });
    assert.equal(receipt.changed,true);
    created = diagram(native, 0);
    assert.equal(created.id, initial.id);
    assert.deepEqual(created.bounds, initial.bounds);
    assert.deepEqual(created.diagram.labels, labels);
    assert.equal(created.diagram.canInsert, true);
    assert.strictEqual(native.ast().source,snapshot.source);
    assert.strictEqual(slides(native)[1],snapshot.presentation.slides[1]);
    assert.equal(native.ast().shapeStructureEdits.at(-1).kind,'insertDiagram');
    assert.deepEqual(readNodes(native,slides(native)[0].id,created.id,{limit:2}).items.map(item=>item.text),labels.slice(0,2));
    bytes = native.serialize();
    checkChangedParts(receipt,bytes);
    assert.deepEqual(Buffer.from(compilePptxArchive(native.ast(),readOoxmlArchive(original)).bytes),Buffer.from(bytes));
  } finally { native.close(); }
  validateNative(bytes, created, 'ppt/slides/slide1.xml');
  const reopened = open(bytes);
  try {
    const shape = diagram(reopened, 0);
    assert.deepEqual(shape.diagram.labels, labels);
    assert.ok(shape.diagram.drawing.some(member => member.geometry.preset === 'rightArrow'));
    const node = shape.diagram.nodes.find(node => node.text === labels[0]);
    assert.equal(reopened.apply({ kind: 'presentation.setDiagramNodeText', slideId: slides(reopened)[0].id, shapeId: shape.id,
      nodeId: node.id, text: 'Review intake pressure' }).changed, true);
    assert.equal(diagram(reopened, 0).diagram.labels[0], 'Review intake pressure');
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-72-native-list-smartart-reopened.pptx'), bytes);
});

test('PPTX-E263 builds a native picture-and-caption diagram and remaps raster relationships into the semantic and cached parts', () => {
  const native = open(original);
  let bytes, created;
  try {
    const snapshot = native.ast();
    const initial = slides(native)[1];
    assert.deepEqual(initial.elements.map(shape => shape.description), captions);
    const receipt=native.apply({ kind: 'presentation.convertPicturesToDiagram', slideId: initial.id,
      shapeIds: initial.elements.map(shape => shape.id) });
    assert.equal(receipt.changed,true);
    created = diagram(native, 1);
    assert.equal(slides(native)[1].elements.length, 1);
    assert.deepEqual(created.diagram.labels, captions);
    assert.deepEqual(created.diagram.drawing.flatMap(shape => shape.fill?.resourceId ? [shape.fill.resourceId] : []), images);
    assert.strictEqual(native.ast().source,snapshot.source);
    assert.strictEqual(slides(native)[0],snapshot.presentation.slides[0]);
    assert.equal(native.ast().shapeStructureEdits.at(-1).kind,'insertDiagram');
    bytes = native.serialize();
    checkChangedParts(receipt,bytes);
    assert.deepEqual(Buffer.from(compilePptxArchive(native.ast(),readOoxmlArchive(original)).bytes),Buffer.from(bytes));
  } finally { native.close(); }
  validateNative(bytes, created, 'ppt/slides/slide2.xml');
  const after = unzipSync(bytes);
  for (const nativePart of [created.diagram.parts.data, created.diagram.parts.drawing]) {
    const linked = nativePart.replace(/\/([^/]+)$/u, '/_rels/$1.rels');
    const xml = Buffer.from(after[linked]).toString();
    assert.match(xml, /Target="..\/media\/intakeCaption.png"/u);
    assert.match(xml, /Target="..\/media\/dischargeCaption.png"/u);
  }
  const before = unzipSync(original);
  for (const name of images) assert.deepEqual(after[name], before[name]);
  const reopened = open(bytes);
  try {
    const shape = diagram(reopened, 1);
    assert.deepEqual(shape.diagram.labels, captions);
    assert.deepEqual(shape.diagram.drawing.flatMap(shape => shape.fill?.resourceId ? [shape.fill.resourceId] : []), images);
    const node = shape.diagram.nodes.find(item => item.text === captions[1]);
    assert.equal(reopened.apply({ kind: 'presentation.setDiagramNodeText', slideId: slides(reopened)[1].id, shapeId: shape.id,
      nodeId: node.id, text: 'Review discharge valves' }).changed, true);
    assert.equal(diagram(reopened, 1).diagram.labels[1], 'Review discharge valves');
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-72-native-picture-smartart-reopened.pptx'), bytes);
});

test('PPTX-E220 converts the unsaved list and forks newly created diagrams with independent captions', async () => {
  const native=open(original);
  try {
    const slideId=slides(native)[0].id, shapeId=slides(native)[0].elements[0].id;
    const texts=['Measure inlet pressure','Confirm intake state','Record the next reading'];
    native.apply({kind:'presentation.setShapeText',slideId,shapeId,paragraphs:texts.map(text=>({runs:[{text}]}))});
    native.apply({kind:'presentation.convertListToDiagram',slideId,shapeId});
    const made=diagramsBySlide(native,slideId);
    assert.deepEqual(made.diagram.labels,texts);
    const nodeId=readNodes(native,slideId,shapeId,{limit:1}).items[0].id;
    native.apply({kind:'presentation.setDiagramNodeText',slideId,shapeId,nodeId,text:'Snapshot inlet pressure'});
    native.apply({kind:'presentation.duplicateSlide',slideId,position:1});
    const copyId=slides(native)[1].id;
    const originalParts=diagramsBySlide(native,slideId).diagram.parts;
    const copyParts=diagramsBySlide(native,copyId).diagram.parts;
    for (const key of Object.keys(originalParts)) assert.notEqual(originalParts[key],copyParts[key]);
    native.apply({kind:'presentation.setDiagramNodeText',slideId,shapeId,nodeId,text:'Current inlet pressure'});
    assert.equal(readNodes(native,copyId,shapeId,{nodeId}).items[0].text,'Snapshot inlet pressure');
    assert.equal(readNodes(native,slideId,shapeId,{nodeId}).items[0].text,'Current inlet pressure');
    assert.equal(native.undo(),true);
    assert.equal(readNodes(native,slideId,shapeId,{nodeId}).items[0].text,'Snapshot inlet pressure');
    assert.equal(native.redo(),true);
    const bytes=native.serialize();
    const cold=open(bytes);
    try {
      assert.equal(readNodes(cold,copyId,shapeId,{nodeId}).items[0].text,'Snapshot inlet pressure');
      assert.equal(readNodes(cold,slideId,shapeId,{nodeId}).items[0].text,'Current inlet pressure');
      assert.deepEqual(diagramsBySlide(cold,copyId).diagram.parts,copyParts);
      assert.deepEqual(diagramsBySlide(cold,slideId).diagram.parts,originalParts);
      assert.equal((await cold.validateSchema({})).invalidParts,0);
    } finally { cold.close(); }
    writeFileSync(join(output,'pptx-72-unsaved-list-copy-diagrams-reopened.pptx'),bytes);
  } finally { native.close(); }
});

test('PPTX-E263 converts a pending replacement, crop and clipboard picture and edits the result before save', async () => {
  const native=open(original), source=open(original);
  try {
    const slideId=slides(native)[1].id;
    const first=slides(native)[1].elements[0];
    const originalSecond=slides(source)[1].elements[1];
    const replacement=Buffer.from(unzipSync(original)[images[0]]);
    const crop={left:15,top:4,right:8,bottom:2};
    native.apply({kind:'presentation.replaceImage',slideId,shapeId:first.id,name:'replacement.png',
      mimeType:'image/png',dataBase64:replacement.toString('base64')});
    native.apply({kind:'presentation.setImageCrop',slideId,shapeId:first.id,crop});
    const captured=source.preview({view:'shape-clipboard',slideId,shapeIds:[originalSecond.id]});
    native.apply({kind:'presentation.pasteShapes',slideId,sameDocument:false,dataBase64:captured.dataBase64});
    const pasted=slides(native)[1].elements.at(-1);
    const updated=slides(native)[1].elements.find(item=>item.id===first.id);
    assert.ok(native.ast().pictureAssets[updated.resourceId]);
    assert.ok(native.ast().clipboardAssets[pasted.resourceId]);
    const initial=native.ast();
    assert.throws(()=>native.apply({kind:'presentation.convertPicturesToDiagram',slideId,shapeIds:[first.id,first.id]}),/embedded pictures/u);
    assert.strictEqual(native.ast(),initial);
    native.apply({kind:'presentation.convertPicturesToDiagram',slideId,shapeIds:[pasted.id,first.id]});
    const created=diagramsBySlide(native,slideId);
    assert.equal(created.id,first.id);
    assert.deepEqual(created.diagram.labels,captions);
    assert.deepEqual(previewImageSources(created).map(item=>item.resourceId),[updated.resourceId,pasted.resourceId]);
    const sourceBounds={l:crop.left,t:crop.top,r:crop.right,b:crop.bottom};
    assert.deepEqual(previewImageSources(created)[0].sourceBounds,sourceBounds);
    const nodeId=readNodes(native,slideId,created.id,{snapshot: native.preview({ view: 'pptx-agent-ast' }).snapshot, offset:1,limit:1}).items[0].id;
    native.apply({kind:'presentation.setDiagramNodeText',slideId,shapeId:created.id,nodeId,text:'Clipboard image verified'});
    const live=diagramsBySlide(native,slideId);
    assert.equal(live.diagram.labels[1],'Clipboard image verified');
    assert.deepEqual(previewImageSources(live).map(item=>item.resourceId),[updated.resourceId,pasted.resourceId]);
    const bytes=native.serialize();
    const cold=open(bytes);
    try {
      const restored=diagramsBySlide(cold,slideId);
      assert.deepEqual(restored.diagram.labels,live.diagram.labels);
      assert.deepEqual(previewImageSources(restored)[0].sourceBounds,sourceBounds);
      assert.deepEqual(Buffer.from(cold.readPreviewResource(updated.resourceId).bytes),replacement);
      assert.deepEqual(cold.readPreviewResource(pasted.resourceId).bytes,source.readPreviewResource(originalSecond.resourceId).bytes);
      assert.equal((await cold.validateSchema({})).invalidParts,0);
    } finally { cold.close(); }
    validateNative(bytes,live,'ppt/slides/slide2.xml');
    writeFileSync(join(output,'pptx-72-staged-picture-assets-smartart-reopened.pptx'),bytes);
  } finally { native.close(); source.close(); }
});

test('PPTX-E263 deleting a newly generated diagram retires only its exclusive native graph', async () => {
  const current=open(original);
  try {
    const second=slides(current)[1];
    const selection=second.elements.map(shape=>shape.id);
    current.apply({kind:'presentation.convertPicturesToDiagram',slideId:second.id,shapeIds:selection});
    const source=diagramsBySlide(current,second.id);
    current.apply({kind:'presentation.duplicateSlide',slideId:second.id,position:2});
    const copyId=slides(current)[2].id;
    current.apply({kind:'presentation.deleteShape',slideId:second.id,shapeId:source.id});
    const bytes=current.serialize();
    const parts=unzipSync(bytes);
    const cold=open(bytes);
    try {
      assert.equal(diagramsBySlide(cold,second.id),undefined);
      for (const part of Object.values(source.diagram.parts)) assert.equal(parts[part],undefined,part);
      const retained=diagramsBySlide(cold,copyId);
      assert.deepEqual(retained.diagram.labels,captions);
      assert.deepEqual(previewImageSources(retained).map(item=>item.resourceId),images);
      assert.equal((await cold.validateSchema({})).invalidParts,0);
    } finally { cold.close(); }
    writeFileSync(join(output,'pptx-72-smartart-deletion-retains-copy.pptx'),bytes);
  } finally { current.close(); }
});

test('PPTX-E263 converts images on a staged imported slide without materializing it first', async () => {
  const current=open(original);
  try {
    assert.equal(current.apply({kind:'presentation.importSlides',theme:'source',slideNumbers:[2],position:2,
      dataBase64:original.toString('base64')}).changed,true);
    const incoming=slides(current)[2];
    const ids=incoming.elements.map(item=>item.id);
    const paths=incoming.elements.map(item=>item.resourceId);
    assert.ok(paths.every(path=>current.ast().importedSlideAssets[path]));
    const baseline=current.ast().source;
    assert.equal(current.apply({kind:'presentation.convertPicturesToDiagram',slideId:incoming.id,shapeIds:ids}).changed,true);
    assert.strictEqual(current.ast().source,baseline);
    assert.deepEqual(previewImageSources(diagramsBySlide(current,incoming.id)).map(item=>item.resourceId),paths);
    const bytes=current.serialize();
    const cold=open(bytes);
    try {
      assert.deepEqual(diagramsBySlide(cold,incoming.id).diagram.labels,captions);
      const originalParts=unzipSync(original);
      for (const [index,path] of paths.entries()) {
        assert.deepEqual(Buffer.from(cold.readPreviewResource(path).bytes),Buffer.from(originalParts[images[index]]));
      }
      assert.equal((await cold.validateSchema({})).invalidParts,0);
    } finally { cold.close(); }
    writeFileSync(join(output,'pptx-72-imported-picture-smartart-reopened.pptx'),bytes);
  } finally { current.close(); }
});

test('PC-048 preserves parentage, original order and text in a three-level unsaved list and in a forest', () => {
  const target = { slideId:'256', shapeId:'71' };
  for (const levels of [[0,1,2,1],[0,1,0,1]]) {
    const names = ['Scope','Collect','Measure','Review'];
    const native = open(original);
    let saved;
    try {
      native.apply({kind:'presentation.setShapeText', ...target, paragraphs:names.map((text,index) =>
        ({level:levels[index],runs:[{text}]}))});
      native.apply({kind:'presentation.convertListToDiagram', ...target});
      const shape = diagram(native,0);
      assert.deepEqual(shape.diagram.labels,names);
      saved = native.serialize();
      validateNative(saved,shape,'ppt/slides/slide1.xml');
    } finally { native.close(); }
    const current = open(saved);
    try {
      const {diagram:data} = diagram(current,0);
      const nodes = readNodes(current,'256','71').items;
      assert.deepEqual(nodes.map(node=>node.text),names);
      const titles = new Map(nodes.map(item => [item.id,item.text]));
      const parentage = nodes.map(item => {
        const edge = data.connections.find(link => link.type === 'parOf' && link.destinationId === item.id);
        return titles.get(edge.sourceId);
      });
      assert.deepEqual(parentage,levels[2] === 2
        ? [undefined,'Scope','Collect','Scope'] : [undefined,'Scope',undefined,'Measure']);
      assert.deepEqual(data.drawing.filter(item => item.text).map(item => item.text),names);
      const nodeId = nodes[2].id;
      current.apply({kind:'presentation.setDiagramNodeText', ...target, nodeId, text:'Revised measure'});
      assert.equal(readNodes(current,'256','71').items[2].text,'Revised measure');
    } finally { current.close(); }
  }
});

for (const [layout, count, preset] of [
  ['list',3,'roundRect'], ['cycle',4,'ellipse'], ['hierarchy',3,'rect'],
  ['relationship',2,'roundRect'], ['matrix',4,'rect'], ['pyramid',3,'trapezoid'],
]) test('PPTX U-D10 native editable '+layout+' layout, semantic links and cold round trip',()=>{
  const native=open(original);
  try {
    const slide=slides(native)[0],slideId=slide.id,shapeId=slide.elements[0].id;
    const words=Array.from({length:count},(_,i)=>'节点 '+(i+1));
    native.apply({kind:'presentation.setShapeText',slideId,shapeId,paragraphs:words.map(text=>({runs:[{text}]}))});
    const source=native.ast().source;
    native.apply({kind:'presentation.convertListToDiagram',slideId,shapeId,layout});
    const made=diagram(native,0), {layout:definition,connections,drawing,semanticOrder}=made.diagram;
    assert.ok(definition?.id);
    assert.equal(connections.filter(edge=>edge.type==='parOf').length,count);
    assert.deepEqual(readNodes(native,slideId,shapeId).items.map(node=>node.text),words);
    assert.ok(drawing.filter(node=>node.geometry?.preset===preset).length>=count);
    for(const item of drawing) {
      const {x,y,width,height}=item.bounds;
      assert.ok(x>=0 && y>=0 && x+width<=made.bounds.width+1 && y+height<=made.bounds.height+1,JSON.stringify(item.bounds));
    }
    assert.equal(native.undo(),true);
    assert.equal(diagram(native,0),undefined);
    assert.equal(native.redo(),true);
    const nodeId=semanticOrder[1];
    words[1]='复核 & 校正';
    native.apply({kind:'presentation.setDiagramNodeText',slideId,shapeId,nodeId,text:words[1]});
    native.apply({kind:'presentation.setDiagramPalette',slideId,shapeId,palette:'accent2'});
    assert.deepEqual(diagram(native,0).diagram.connections,connections);
    assert.equal(native.ast().source,source);
    const bytes=native.serialize();
    assert.deepEqual(Buffer.from(compilePptxArchive(native.ast(),readOoxmlArchive(original)).bytes),Buffer.from(bytes));
    validateNative(bytes,made,'ppt/slides/slide1.xml');
    const cold=open(bytes);
    try {
      const result=diagram(cold,0).diagram;
      assert.deepEqual(result.layout,definition);
      assert.deepEqual(result.connections,connections);
      assert.deepEqual(result.semanticOrder,semanticOrder);
      assert.equal(result.appearance.palette,'accent2');
      assert.deepEqual(readNodes(cold,slideId,shapeId).items.map(node=>node.text),words);
      assert.ok(result.drawing.some(item=>item.text===words[1]));
    } finally { cold.close(); }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-72-layout-'+layout+'.pptx'),bytes);
  } finally { native.close(); }
});

test('PPTX U-D10 reject incompatible sources and unsupported templates without changing the AST',()=>{
  const native=open(original);
  try {
    const slide=slides(native)[0],initial=native.ast();
    for (const layout of ['relationship','matrix','picture','other']) {
      assert.throws(()=>native.apply({kind:'presentation.convertListToDiagram',slideId:slide.id,shapeId:slide.elements[0].id,layout}),
        /requires|does not match/);
      assert.equal(native.ast(),initial);
    }
  } finally { native.close(); }
});
