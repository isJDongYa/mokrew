// Run with a P052 fixture directory, an output directory, and a root containing the ET/IT Transitional XSD sets.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? join(process.env.MOKREW_TEST1_DIR ?? '../../test_echo_code/test1', '__echoink_document_fixtures__/pptx'));
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-preset-catalog');
const schemas = resolve(process.argv[4] ?? process.env.MOKREW_PPTX_SCHEMAS ?? 'schemas');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)).href);
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { pptxInsertableShapePresets } = await load('document/dist/drawing/pptx-drawing-presets.js');
const { resolveDrawingShapeGeometry } = await load('document/dist/drawing/shape-geometry-core.js');
const sha = data => createHash('sha256').update(data).digest('hex');
const filename = 'pptx-07-tables-and-charts.pptx';
const source = readFileSync(join(fixtures, filename));
const open = bytes => createPptxDocumentSession(join(fixtures, filename), bytes);
const slide = deck => deck.ast().presentation.slides[0];
const shape = deck => slide(deck).elements.find(item => item.id === '9001');
const add = (deck, preset) => deck.apply({ kind: 'presentation.addShape', slideId: slide(deck).id, shapeId: '9001',
  name: 'Preset', preset, text: 'P052', bounds: { x: 400000, y: 700000, width: 2200000, height: 1300000 } });
const xmlPart = 'ppt/slides/slide1.xml';
const xsdFiles = ['ET', 'IT'].map(version => join(schemas, version, 'pml.xsd'));
const enumerations = version => {
  const drawing = readFileSync(join(schemas, version, 'dml-main.xsd'), 'utf8');
  const body = /<\w+:simpleType name="ST_ShapeType">([\s\S]*?)<\/\w+:simpleType>/u.exec(drawing)[1];
  return [...body.matchAll(/<\w+:enumeration value="([^"]+)"/gu)].map(match => match[1]);
};
const names = enumerations('ET');
assert.equal(names.length, 187);
assert.equal(new Set(names).size, 187);
assert.deepEqual(new Set(names), new Set(enumerations('IT')));
assert.deepEqual(names, pptxInsertableShapePresets);
const base = open(source);
let triangle;
try {
  assert.equal(add(base, 'triangle').changed, true);
  triangle = unzipSync(base.serialize());
} finally { base.close() }
const triangleXml = Buffer.from(triangle[xmlPart]).toString();
const marker = 'prst="triangle"';
assert.equal(triangleXml.split(marker).length, 2);
assert.ok(triangleXml.indexOf('id="9001"') < triangleXml.indexOf(marker));
const variant = preset => zipSync({ ...triangle, [xmlPart]: Buffer.from(triangleXml.replace(marker, 'prst="' + preset + '"')) }, { level: 1 });
const xmlSamples = [];
const save = (name, bytes, preset, checkSchema = true) => {
  const path = join(output, name + '.pptx');
  writeFileSync(path, bytes);
  const written = readFileSync(path);
  const xml = unzipSync(written)[xmlPart];
  const text = Buffer.from(xml).toString();
  assert.ok(text.slice(text.indexOf('id="9001"')).includes('prst="' + preset + '"'));
  assert.ok(text.includes('>P052<'));
  if (checkSchema) {
    const target = join(output, name + '.xml');
    writeFileSync(target, xml);
    xmlSamples.push(target);
  }
  return { bytes: written, digest: { sha256: sha(written), slideSHA256: sha(xml) } };
};

function verify(deck, preset, hidden, known) {
  const item = shape(deck);
  assert.equal(item.geometry.preset, preset);
  assert.equal(item.geometry.kind, 'preset');
  assert.equal(slide(deck).hidden, hidden);
  assert.equal(deck.state().nativeAst, true);
  assert.equal(deck.state().legacyFallbackCount, 0);
  if (known) {
    assert.ok(item.geometry.paths.length > 0);
    for (const path of item.geometry.paths) assert.ok(/^M /u.test(path.d) && !/NaN|Infinity/u.test(path.d));
  } else assert.equal(item.geometry.paths, undefined);
  return item.geometry;
}

function check(id, preset, known = true) {
  const imported = save(id + '-source', variant(preset), preset, known);
  const doc = open(imported.bytes);
  let edited;
  try {
    const initial = verify(doc, preset, false, known);
    assert.equal(doc.apply({ kind: 'presentation.setSlideHidden', slideId: slide(doc).id, hidden: true }).changed, true);
    assert.deepEqual(verify(doc, preset, true, known), initial);
    doc.undo();
    verify(doc, preset, false, known);
    doc.redo();
    verify(doc, preset, true, known);
    edited = save(id + '-preserved', doc.serialize(), preset, known);
  } finally { doc.close() }
  const cold = open(edited.bytes);
  try { verify(cold, preset, true, known) } finally { cold.close() }
  const fresh = open(source);
  let created, geometry;
  try {
    const before = fresh.ast();
    if (!known) {
      assert.throws(() => add(fresh, preset), /insertable preset shape is unsupported/u);
      assert.equal(fresh.ast(), before);
      assert.equal(fresh.state().dirty, false);
      return { preset, source: imported.digest, preserved: edited.digest, rejectedCreation: true };
    }
    assert.equal(add(fresh, preset).changed, true);
    geometry = verify(fresh, preset, false, true);
    fresh.undo();
    assert.equal(shape(fresh), undefined);
    assert.equal(fresh.state().dirty, false);
    fresh.redo();
    assert.deepEqual(verify(fresh, preset, false, true), geometry);
    created = save(id + '-created', fresh.serialize(), preset);
  } finally { fresh.close() }
  const reopened = open(created.bytes);
  try { assert.deepEqual(verify(reopened, preset, false, true), geometry) } finally { reopened.close() }
  return { preset, source: imported.digest, preserved: edited.digest, created: created.digest,
    paths: geometry.paths.length, handles: geometry.handles.length, nativeHistory: true };
}

mkdirSync(output, { recursive: true });
const results = { 'GE-04': check('GE-04', 'mokrewUnknown', false) };
for (const invalid of ['__proto__', 'constructor', 'UpArrow']) {
  assert.equal(resolveDrawingShapeGeometry({ kind: 'preset', preset: invalid, adjustments: [] }, 100, 50).paths, undefined);
}
for (const [index, preset] of names.entries()) {
  const id = 'GP-' + String(index + 1).padStart(3, '0');
  try { results[id] = check(id, preset) } catch (error) { console.error(id, preset); throw error }
  if ((index + 1) % 20 === 0) console.log(id, preset);
}
assert.equal(xmlSamples.length, 561);
for (const schema of xsdFiles) execFileSync('xmllint', ['--nonet', '--noout', '--schema', schema, ...xmlSamples], { stdio: 'pipe' });
const report = { filename, sha256: sha(source), part: xmlPart, checkedPartsPerSchema: xmlSamples.length,
  schemaSHA256: xsdFiles.map(file => sha(readFileSync(file))), results };
writeFileSync(join(output, 'geometry.json'), JSON.stringify(report, null, 2) + '\n');
console.log('GE-04 and GP-001 through GP-187 passed. Validated 561 slide parts against both Transitional schemas.');
