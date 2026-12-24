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
import { unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-vml-source-inspection');
const load = (name, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', path)));
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { compilePptxArchive } = await load('growth.document.pptx', 'engine/pptxRuntime/compiler/package.js');
const { decodeOoxmlXmlSource } = await load('document', 'opc/ooxml/xmlAst.js');
const filename = 'pptx-63-legacy-vml-static-control.pptx';
const fixture = join(fixtures, filename);
const source = readFileSync(fixture);
const drawing = 'ppt/drawings/legacyIndicator1.vml';
const bitmap = 'ppt/media/legacyIndicator.png';
const slidePart = 'ppt/slides/slide1.xml';
const vmlType = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
const vml = '{urn:schemas-microsoft-com:vml}';
const office = '{urn:schemas-microsoft-com:office:office}';
const relationships = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}';
const imagePath = '/xml[1]/' + vml + 'group[1]/' + vml + 'shape[1]/' + vml + 'imagedata[1]';
const sections = ['source-elements', 'source-attributes', 'compatibility'];
const sha256 = bytes => createHash('sha256').update(bytes).digest('hex');
const open = (bytes = source) => createPptxDocumentSession(fixture, bytes);

function locate(session, part) {
  const query = 'name=' + vml + 'imagedata' + ' path=' + imagePath;
  const elements = session.inspectPackage({ section: 'source-elements', part, query });
  assert.equal(elements.total, 1);
  assert.ok(elements.xmlParts.includes(part));
  const element = elements.rows[0].detail;
  assert.deepEqual([element.part, element.name, element.parent, element.path],
    [part, vml + 'imagedata', vml + 'shape', imagePath]);
  const text = decodeOoxmlXmlSource(session.readPart(part));
  assert.equal(text.slice(element.position, element.end), '<v:imagedata r:id="rIdRaster" o:title="Intake status lamp"/>');
  const attributes = [];
  for (const [name, value, literal] of [
    [relationships + 'id', 'rIdRaster', 'r:id="rIdRaster"'],
    [office + 'title', 'Intake status lamp', 'o:title="Intake status lamp"'],
  ]) {
    const attributesView = session.inspectPackage({ section: 'source-attributes', part,
      query: 'name=' + name + ' parent=' + vml + 'imagedata' + ' path=' + imagePath });
    assert.equal(attributesView.total, 1);
    const attribute = attributesView.rows[0].detail;
    assert.deepEqual([attribute.part, attribute.name, attribute.parent, attribute.path, attribute.value, attribute.raw],
      [part, name, vml + 'imagedata', imagePath, value, value]);
    assert.equal(text.slice(attribute.position, attribute.end), literal);
    const lines = text.slice(0, attribute.position).split(/\r\n|[\r\n]/u);
    assert.equal(attribute.line, lines.length);
    assert.equal(attribute.column, lines.at(-1).length + 1);
    attributes.push(attribute);
  }
  const compatibility = session.inspectPackage({ section: 'compatibility', part });
  assert.equal(compatibility.part, part);
  assert.ok(compatibility.xmlParts.includes(part));
  assert.ok(!compatibility.rows.some(row => row.detail.kind === 'diagnostic'));
  for (const section of sections) {
    const list = session.inspectPackage({ section }).xmlParts;
    assert.ok(list.includes(part));
    assert.ok(!list.includes(bitmap));
    assert.throws(() => session.inspectPackage({ section, part: bitmap }), /XML 部件/u);
  }
  return { element, attributes, compatibility: compatibility.rows };
}

test('inspect native VML elements and attributes at their exact source paths before and after saving', async () => {
  const session = open();
  try {
    const beforeSchema = await session.validateSchema({});
    assert.equal(beforeSchema.invalidParts, 0, JSON.stringify(beforeSchema.issues));
    const slide = session.ast().presentation.slides[0];
    assert.equal(slide.partPath, slidePart);
    assert.equal(slide.legacy.drawings[0].partPath, drawing);
    const before = locate(session, drawing);
    const originalParts = session.entries();
    assert.equal(session.apply({ kind: 'presentation.replaceText', slideId: slide.id,
      search: 'Legacy intake panel', replacement: 'Legacy VML source verified' }).changed, true);
    const compiled = compilePptxArchive(session.ast(), originalParts);
    assert.deepEqual(compiled.changedParts, [slidePart]);
    const bytes = session.save();
    assert.deepEqual(bytes, compiled.bytes);
    const previous = unzipSync(source);
    const next = unzipSync(bytes);
    assert.deepEqual(next[drawing], previous[drawing]);
    assert.deepEqual(next[bitmap], previous[bitmap]);
    mkdirSync(output, { recursive: true });
    const saved = join(output, 'pptx-63-vml-source-inspection-reopened.pptx');
    writeFileSync(saved, bytes);
    const reopened = open(readFileSync(saved));
    try {
      const afterSchema = await reopened.validateSchema({});
      assert.equal(afterSchema.invalidParts, 0, JSON.stringify(afterSchema.issues));
      assert.ok(reopened.ast().presentation.slides[0].elements.some(item => item.text === 'Legacy VML source verified'));
      const cold = locate(reopened, drawing);
      assert.deepEqual(cold, before);
      writeFileSync(join(output, 'vml-source-inspection-evidence.json'), JSON.stringify({
        fixture: filename, fixtureSha256: sha256(source), outputSha256: sha256(bytes),
        vmlSha256: sha256(next[drawing]), changedParts: compiled.changedParts, before, cold,
      }, null, 2) + '\n');
    } finally { reopened.close(); }
  } finally { session.close(); }
});

test('VML content type exposes XML source regardless of the part suffix', () => {
  const parts = unzipSync(source);
  const path = 'ppt/drawings/legacyIndicator.witness';
  parts[path] = parts[drawing];
  const contentTypesPath = '[Content_Types].xml';
  const types = decodeOoxmlXmlSource(parts[contentTypesPath]);
  const replacement = types.replace('</Types>',
    '<Override PartName="/' + path + '" ContentType="' + vmlType + '"/></Types>');
  assert.notEqual(replacement, types);
  parts[contentTypesPath] = Buffer.from(replacement);
  const session = open(zipSync(parts));
  try {
    locate(session, path);
  } finally { session.close(); }
});
