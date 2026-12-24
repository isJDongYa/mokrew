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
import { installed, buildId, packageFile, documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('docx', 'preset-catalog');
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const out = checkFiles.output;
mkdirSync(out, { recursive: true });
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
const path = 'word/document.xml';
const main = { path, contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml' };
const archive = readFileSync(packageFile('document/assets/ooxml-schemas/OfficeOpenXML-XMLSchema-Transitional.zip'));
const dml = strFromU8(unzipSync(archive)['dml-main.xsd']);
// GP numbering follows ST_ShapeType in the shipped XSD. Read independently
// of the renderer and the insert command, and detect any reordering.
const type = dml.match(/<xsd:simpleType name="ST_ShapeType">([\s\S]*?)<\/xsd:simpleType>/u)[1];
const names = [...type.matchAll(/<xsd:enumeration value="([^"]+)"/gu)].map(m => m[1]);
assert.equal(new Set(names).size, 187);
assert.equal(hash(names.join('\n')), '00faa117485688b32f438ee7b08eb98d635793d907dde9de5c88f70d80ce65e5');
const report = { build: buildId(), schema2016: hash(archive), items: {}, failures: [] };
const blank = Buffer.from(createBlankDocx());
const command = (session, geometry) => ({
  kind: 'word.insertShape', geometry, afterParagraphId: session.ast().word.blocks[0].id,
  placement: 'floating', width: 100, height: 160, horizontalOffset: 44, verticalOffset: 67,
});
const base = open('GP.docx', blank);
base.apply(command(base, 'triangle'));
const template = unzipSync(base.save());
base.close();
const templateXML = strFromU8(template[path]);
assert.equal(templateXML.match(/prst="triangle"/gu)?.length, 1);

function keep(file, bytes, preset) {
  writeFileSync(file, bytes);
  const disk = readFileSync(file);
  const parts = unzipSync(disk);
  const xml = strFromU8(parts[path]);
  assert.deepEqual([...xml.matchAll(/<a:prstGeom\b[^>]*\bprst="([^"]+)"/gu)].map(m => m[1]), [preset]);
  // WC-076. These independent packages each contain just the first drawing.
  assert.equal(xml.match(/<wp:docPr\b/gu)?.length, 1);
  assert.match(xml, /<wp:docPr\b[^>]*\bid="1"/u);
  for (const [axis,value] of [['H',44],['V',67]]) {
    assert.ok(xml.includes('<wp:position'+axis+' relativeFrom="page"><wp:posOffset>'+value*12700+'</wp:posOffset>'));
  }
  const properties = xml.match(/<[\w.-]+:spPr>([\s\S]*?)<\/[\w.-]+:spPr>/u)?.[1];
  assert.ok(properties?.includes('<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'));
  assert.ok(properties?.includes('<a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"><a:shade val="65000"/>'));
  const test = validateOoxmlSchema(new Map(Object.entries(parts)), [main], 'transitional');
  assert.equal(test.checkedParts, 1);
  assert.deepEqual(test.issues, []);
  return { sha256: hash(disk), xml: hash(parts[path]), schema2016: 'pass' };
}

function drawing(session, preset) {
  const shapes = session.read({ scope: 'drawings', limit: 5 }).word.items;
  assert.equal(shapes.length, 1);
  const item = session.read({ scope: 'drawings', id: shapes[0].id }).word.item;
  assert.equal(item.drawingId, '1');
  assert.deepEqual([item.drawingKind, item.geometry, item.placement, item.width, item.height,
    item.horizontalOffset, item.verticalOffset], ['shape', preset, 'floating', 100, 160, 44, 67]);
  assert.equal(item.unsupportedShapePresets, undefined);
  assert.equal(item.geometryDetail.preset, preset);
  const paths = item.geometryDetail.paths;
  assert.ok(paths.length);
  for (const { d } of paths) {
    assert.ok(d.length);
    assert.doesNotMatch(d, /NaN|undefined|Infinity/u);
  }
  return { id: item.drawingId, preset, paths: paths.length, geometry: hash(JSON.stringify(item.geometryDetail)) };
}

function trial(id, preset, create) {
  const input = create ? blank : readFileSync(join(out, id + '-source.docx'));
  const file = join(out, id + (create ? '-create' : '-edit') + '.docx');
  const session = open(id + '.docx', input);
  try {
    const previous = session.ast();
    const original = create ? undefined : drawing(session, preset);
    const edit = create ? command(session, preset) : {
      kind: 'word.insertParagraph', afterParagraphId: previous.word.blocks[0].id, text: 'Adjacent ' + id,
    };
    const result = session.apply(edit);
    assert.equal(result.changed, true);
    assert.deepEqual(result.changedParts, [path]);
    const next = session.ast();
    const live = drawing(session, preset);
    if (original) assert.deepEqual(live, original);
    if (!create) assert.ok(next.word.blocks.some(block => block.text === edit.text));
    assert.ok(session.undo());
    assert.equal(session.ast(), previous);
    assert.deepEqual(Buffer.from(session.save()), input);
    assert.ok(session.redo());
    assert.equal(session.ast(), next);
    assert.deepEqual(drawing(session, preset), live);
    const saved = session.save();
    const a = unzipSync(input), b = unzipSync(saved);
    assert.deepEqual(Object.keys(a).sort(), Object.keys(b).sort());
    assert.deepEqual(Object.keys(a).filter(k => hash(a[k]) !== hash(b[k])), [path]);
    const record = keep(file, saved, preset);
    session.close();
    const cold = open(id + '.docx', readFileSync(file));
    try {
      assert.deepEqual(drawing(cold, preset), live);
      if (!create) assert.ok(cold.ast().word.blocks.some(block => block.text === edit.text));
      assert.deepEqual(Buffer.from(cold.save()), Buffer.from(saved));
      return { ...record, ...live, undo: true, redo: true, reopen: true };
    } finally {
      cold.close();
    }
  } catch (error) {
    session.close();
    throw error;
  }
}

for (const [i, preset] of names.entries()) {
  const id = 'GP-' + String(i + 1).padStart(3, '0');
  const item = report.items[id] = { preset };
  try {
    const input = zipSync({ ...template, [path]: strToU8(templateXML.replace('prst="triangle"', 'prst="' + preset + '"')) });
    item.source = keep(join(out, id + '-source.docx'), input, preset);
    item.edit = trial(id, preset, false);
    item.create = trial(id, preset, true);
    assert.equal(item.edit.geometry, item.create.geometry);
  } catch (error) {
    report.failures.push({ id, preset, reason: error.message.slice(0, 500) });
    if (report.failures.length < 3) console.error(id, preset, error.stack.slice(0, 750));
  }
}
assert.equal(buildId(), report.build);
writeFileSync(join(out, 'catalog.json'), JSON.stringify(report, null, 2) + '\n');
console.log('DOCX GP', names.length, 'tested,', report.failures.length, 'failed');
assert.equal(report.failures.length, 0);
