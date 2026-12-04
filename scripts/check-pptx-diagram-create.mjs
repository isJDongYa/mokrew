import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-diagram-create');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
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
    const initial = slides(native)[0].elements[0];
    assert.ok(initial.textBody.paragraphs.every(paragraph => paragraph.bullet.kind === 'character'));
    assert.deepEqual(initial.textBody.paragraphs.map(paragraph => paragraph.text), labels);
    assert.equal(native.apply({ kind: 'presentation.convertListToDiagram', slideId: slides(native)[0].id, shapeId: initial.id }).changed, true);
    created = diagram(native, 0);
    assert.equal(created.id, initial.id);
    assert.deepEqual(created.bounds, initial.bounds);
    assert.deepEqual(created.diagram.labels, labels);
    assert.equal(created.diagram.canInsert, true);
    assert.equal(native.state().legacyFallbackCount, 0);
    bytes = native.serialize();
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
    const initial = slides(native)[1];
    assert.deepEqual(initial.elements.map(shape => shape.description), captions);
    assert.equal(native.apply({ kind: 'presentation.convertPicturesToDiagram', slideId: initial.id,
      shapeIds: initial.elements.map(shape => shape.id) }).changed, true);
    created = diagram(native, 1);
    assert.equal(slides(native)[1].elements.length, 1);
    assert.deepEqual(created.diagram.labels, captions);
    assert.deepEqual(created.diagram.drawing.flatMap(shape => shape.fill?.resourceId ? [shape.fill.resourceId] : []), images);
    assert.equal(native.state().legacyFallbackCount, 0);
    bytes = native.serialize();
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
