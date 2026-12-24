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
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-annex-h');
const packages = join(tree, 'node_modules/@mokrew');
const load = path => import(pathToFileURL(join(packages, path)).href);
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { validateOoxmlSchema } = await load('document/dist/opc/ooxml/schemaValidation.js');
const { parseOoxmlXml, childOoxmlElements } = await load('document/dist/opc/ooxml/xmlAst.js');
const { readDrawingShapeGeometry } = await load('document/dist/drawing/shapeGeometry.js');
const { drawingShapePresets } = await load('document/dist/drawing/shapePresets.js');
const { resolveDrawingShapeGeometry } = await load('document/dist/drawing/shape-geometry-core.js');
const fixture = join(fixtures, 'pptx-82-annex-h-preset-geometry-grid.pptx');
const open = bytes => createPptxDocumentSession(fixture, bytes);
const goodPaths = shape => shape.paths?.length && shape.paths.every(path => /^M /u.test(path.d) && !/NaN|Infinity/u.test(path.d));
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const canonical = value => Array.isArray(value) ? value.map(canonical)
  : value && typeof value === 'object' ? Object.fromEntries(Object.keys(value).sort().map(key => [key, canonical(value[key])])) : value;

// The reference deck and the ECMA geometry attachment have the same 186
// definitions. The runtime derives upArrow by reflecting downArrow.
const { upArrow } = drawingShapePresets;
// Canonical digest of the ECMA-376 geometry attachment. It covers
// adjustment values, formulas, change handles, connection sites, text rectangles, path sizes and operations.
const expectedDigest = '7e6d0f503eb20ffa4a35a7b4ec29da5af7c19c341680165d8a3236a6ddf5086b';

// The fixture is from the 2016 distribution. The current ISO table also
// defines upArrow and changes circularArrow and the three wedge callouts.
const currentDigest = 'f913834c3b8cc57fd1c1543baa40327ed6a7658f44ce829521c3e64d5533512c';
const originalNames=Object.keys(drawingShapePresets).filter(name=>name!=='upArrow').sort();
test('PPTX-V007 keeps the 2016 basis and resolves all 187 current geometry definitions', () => {
  if (process.env.MOKREW_ECMA_GEOMETRIES) {
    const file = unzipSync(readFileSync(process.env.MOKREW_ECMA_GEOMETRIES))['presetShapeDefinitions.xml'];
    assert.ok(file, 'the ECMA geometry ZIP contains its original shape definitions');
    assert.equal(sha(file), '2f7c868d857c1e3c4b5a6068759fe0e07d77ad58377a6618d1b02ba3507b6939');
    const root=childOoxmlElements(parseOoxmlXml(Buffer.from(file).toString(),'presetShapeDefinitions.xml'))[0];
    const definitions={};
    for (const node of childOoxmlElements(root)) {
      const name=node.name.localName;
      const body={...node,name:{...childOoxmlElements(node)[0].name,localName:'custGeom'}};
      const source=readDrawingShapeGeometry({children:[body]},1,1).source;
      if (!source.connections.length) delete source.connections;
      if (Object.hasOwn(definitions,name)) assert.deepEqual(source,definitions[name]);
      else definitions[name]=source;
    }
    assert.deepEqual(Object.keys(definitions).sort(),originalNames);
    assert.equal(sha(JSON.stringify(canonical(definitions))), expectedDigest);
  }
  assert.equal(sha(JSON.stringify(canonical(drawingShapePresets))), currentDigest);
  assert.equal(Object.keys(drawingShapePresets).length, 187);
  assert.deepEqual(upArrow.adjustments, [{name:'adj1',formula:'val 50000'},{name:'adj2',formula:'val 50000'}]);
  assert.equal(originalNames.length,186);
  for (const preset of Object.keys(drawingShapePresets)) {
    for (const [width, height] of [[914400,914400], [1280000,520000], [520000,1280000]]) {
      assert.ok(goodPaths(resolveDrawingShapeGeometry({ kind: 'preset', preset, adjustments: [] }, width, height)), preset);
    }
  }
});

test('the supplemental upward arrow uses both adjustments and points to the top centre',()=>{
  const render = adjustments => resolveDrawingShapeGeometry({kind:'preset',preset:'upArrow',adjustments},800,400);
  const original=render([]);
  assert.match(original.paths[0].d,/L 400 0(?: |$)/u);
  for (const name of ['adj1','adj2']) {
    const adjusted=render([{name,formula:'val 27000'}]);
    assert.ok(goodPaths(adjusted));
    assert.notEqual(adjusted.paths[0].d,original.paths[0].d);
    assert.match(adjusted.paths[0].d,/L 400 0(?: |$)/u);
  }
});

test('PPTX-V007 reopens a native deck with every unique Annex H preset and one native adjustment', () => {
  const original = readFileSync(fixture);
  const session = open(original);
  let bytes, expected;
  const shapes = deck => deck.ast().presentation.slides.flatMap(slide => slide.elements.filter(shape => Number(shape.id) < 1500));
  const arrow = deck => deck.ast().presentation.slides[7].elements.find(shape => shape.id === '1145');
  try {
    const base = shapes(session);
    assert.deepEqual(base.map(shape => shape.geometry.preset), originalNames);
    assert.ok(base.every(shape => goodPaths(shape.geometry)));
    const before = arrow(session).geometry.paths[0].d;
    const { id } = session.ast().presentation.slides[7];
    assert.equal(session.apply({ kind: 'presentation.setShapeAdjustment', slideId: id, shapeId: '1145', handle: 0,
      values: { adj1: 76000 } }).changed, true);
    expected = arrow(session).geometry.paths[0].d;
    assert.notEqual(expected, before);
    bytes = session.serialize();
  } finally { session.close(); }
  const packageMap = new Map(Object.entries(unzipSync(bytes)));
  const parts = Array.from({ length: 10 }, (_, i) => ({ path: 'ppt/slides/slide' + (i + 1) + '.xml', contentType: 'application/xml' }));
  const schema = validateOoxmlSchema(packageMap, parts, 'transitional');
  assert.equal(schema.checkedParts, 10);
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  const reopened = open(bytes);
  try {
    assert.equal(shapes(reopened).length, 186);
    assert.equal(arrow(reopened).geometry.paths[0].d, expected);
    assert.deepEqual(arrow(reopened).geometry.adjustments, [{ name: 'adj1', formula: 'val 76000' }]);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-82-annex-h-native-adjustment.pptx'), bytes);
});
