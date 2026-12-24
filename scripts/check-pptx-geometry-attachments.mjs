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
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { documentCheck, installed } from './document-check.mjs';

const { readDrawingShapeGeometry, resolveDrawingShapeGeometry } = await installed('document/dist/drawing/shapeGeometry.js');
const { parseOoxmlXml } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { drawingShapePresets } = await installed('document/dist/drawing/shapePresets.js');
const sha = data => createHash('sha256').update(data).digest('hex');
const normalize = node => [node.name.namespaceUri, node.name.localName,
  node.attributes.map(attr => [attr.name.qualifiedName, attr.value]).sort(), node.children.filter(n => n.kind === 'element').map(normalize)];
const { output } = documentCheck('pptx', 'geometry-attachments');
assert.equal(process.argv.length, 4, 'Supply the 2016 and 2026 geometry attachments, in order.');
const details = {};
for (const [version, input, expected] of [
  [2016, process.argv[2], '2f7c868d857c1e3c4b5a6068759fe0e07d77ad58377a6618d1b02ba3507b6939'],
  [2026, process.argv[3], 'a546e36a44aa44cfdde6cd9d28380081bb232505490c98d21fa39bb193051843'],
]) {
  const zip = readFileSync(input);
  const source = unzipSync(zip)['presetShapeDefinitions.xml'];
  assert.equal(sha(source), expected);
  const xml = parseOoxmlXml(Buffer.from(source).toString(), 'presetShapeDefinitions.xml');
  const nodes = xml.children.find(node => node.kind === 'element').children.filter(node => node.kind === 'element');
  const grouped = new Map();
  for (const node of nodes) {
    const key = node.name.localName;
    const hash = sha(JSON.stringify(normalize(node)));
    const known = grouped.get(key);
    if (known) {
      assert.equal(known.hash, hash, 'conflicting same-name definitions for ' + key);
      known.occurrences++;
    } else grouped.set(key, { hash, node, occurrences: 1 });
  }
  assert.equal(grouped.size, version === 2016 ? 186 : 187);
  assert.deepEqual([...grouped.keys()].filter(name => grouped.get(name).occurrences > 1), ['upDownArrow']);
  assert.equal(grouped.get('upDownArrow').occurrences, 2);
  assert.equal(grouped.has('upArrow'), version === 2026);
  const summary = { zip: sha(zip), shapes: sha(source), records: nodes.length, unique: grouped.size, arrows: {} };
  for (const preset of ['upArrow', 'upDownArrow', 'rightArrow', 'leftArrow', 'downArrow', 'leftRightArrow']) {
    const entry = grouped.get(preset);
    if (!entry) { summary.arrows[preset] = { occurrences: 0 }; continue }
    const { node, hash, occurrences } = entry;
    const markup = { children: [{ ...node, name: { localName: 'custGeom', namespaceUri: node.children.find(n => n.kind === 'element').name.namespaceUri } }] };
    const reference = readDrawingShapeGeometry(markup, 220, 130).source;
    const actual = drawingShapePresets[preset];
    assert.deepEqual(actual.adjustments, reference.adjustments);
    assert.deepEqual(actual.handles, reference.handles);
    const result = { hash, occurrences, adjustments: actual.adjustments, paths: [] };
    for (const [width, height] of [[220,130],[130,220],[120,120]]) for (const adjustments of [
      [], [{ name: 'adj1', formula: 'val 32000' }, { name: 'adj2', formula: 'val 40000' }],
    ]) {
      const want = resolveDrawingShapeGeometry({ kind: 'custom', source: reference, adjustments }, width, height);
      const got = resolveDrawingShapeGeometry({ kind: 'preset', preset, adjustments }, width, height);
      const contour = geometry => geometry.paths.map(({ d, stroke, fill }) => ({ d, stroke, fill }));
      assert.deepEqual(contour(got), contour(want));
      assert.deepEqual(got.handles, want.handles);
      assert.deepEqual(got.textBounds, want.textBounds);
      assert.deepEqual(got.connections, want.connections);
      result.paths.push({ width, height, adjustments, outline: contour(got) });
    }
    summary.arrows[preset] = result;
  }
  details[version] = summary;
}
writeFileSync(join(output, 'geometry-attachments.json'), JSON.stringify(details, null, 2) + '\n');
console.log('GD-01 passed. The 2016 and 2026 attachments each contain two identical upDownArrow definitions. Only 2026 defines upArrow.');
