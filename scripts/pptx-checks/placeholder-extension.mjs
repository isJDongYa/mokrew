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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import { changedParts, sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, archiveModes, validateParts, writeCopy } from './support/native-edits.mjs';

const { read: sample, output: out, build } = decks('placeholder-extension');
const { createPptxDocumentSession: open } = await runtime();
const file = 'powerpoint-interop/V011-master-font-and-placeholder.pptx';
const original = sample(file);
const parts = unzipSync(original), slide = 'ppt/slides/slide1.xml', layout = 'ppt/slideLayouts/slideLayout6.xml';
const namespace = 'http://schemas.microsoft.com/office/powerpoint/2023/02/main';
const report = { file, input: sha(original), build, cases: [] };
const detail = (doc, shapeId) => {
  const { name, placeholder, placeholderSources, modificationId } = doc.preview({
    view: 'pptx-agent-ast', selector: { scope: 'shape', page: 1, shapeId, detail: true },
  }).pptx.shape;
  return { name, placeholder, placeholderSources, modificationId };
};
const inspect = doc => ['2', '3', '4'].map(id => detail(doc, id));
// A witness URI identifies this test fixture. The extension payload is
// identified by the qualified element per MS-PPTX 2.22.1.1, 5.20.
function slot(index, choices, ns = namespace) {
  const type = '<q:type>' + choices.map(name => '<q:' + name + '/>').join('') + '</q:type>';
  return '<p:ph idx="' + index + '"><p:extLst><p:ext uri="urn:mokrew:test:placeholder-type">' +
    '<q:phTypeExt xmlns:q="' + ns + '">' + type + '</q:phTypeExt></p:ext></p:extLst></p:ph>';
}
const template = Buffer.from(parts[layout]).toString()
  .replace('<p:ph type="dt" sz="half" idx="10"/>', slot(10, ['cameo']))
  .replace('<p:ph type="ftr" sz="quarter" idx="11"/>', slot(11, ['unknown']));
for (const [label, left, right, choices, ns = namespace] of [
  ['local', 10, 11, ['cameo']], ['swapped', 11, 10, ['unknown']],
  ['vendor', 10, 11, ['cameo'], 'urn:mokrew:test:foreign'],
  ['two-choices', 10, 11, ['cameo', 'unknown']], ['empty', 10, 11, []],
]) {
  const xml = Buffer.from(parts[slide]).toString().replace(/<p:cNvPr id="([34])"[^>]*>[\s\S]*?<p:nvPr\/>/gu,
    (match, id) => match.replace('<p:nvPr/>', '<p:nvPr>' + (id === '3' ? slot(left, choices, ns) :
      slot(right, [right === 10 ? 'cameo' : 'unknown'])) + '</p:nvPr>'));
  const inputs = { ...parts, [slide]: Buffer.from(xml), [layout]: Buffer.from(template) };
  const path = join(out, label + '.pptx');
  writeFileSync(path, zipSync(inputs));
  const bytes = readFileSync(path), session = open(path, bytes);
  const row = { label, sha256: sha(bytes), outputs: [] };
  try {
    const baseline = row.baseline = inspect(session);
    assert.equal(baseline[0].placeholder.type, 'title');
    assert.equal(baseline[0].placeholder.extendedType, undefined);
    for (const [i, idx] of [[1, left], [2, right]]) {
      const { placeholder, placeholderSources: sources } = baseline[i];
      const expected = idx === 10 ? 'cameo' : 'unknown';
      assert.equal(placeholder.index, idx);
      assert.equal(placeholder.type, 'obj');
      assert.equal(sources.layout.partPath, layout);
      assert.equal(sources.layout.shapeId, idx === 10 ? '3' : '4');
      assert.equal(sources.layout.index, idx);
      assert.equal(sources.layout.extendedType, expected);
      assert.equal(placeholder.extendedType, i === 1 && (ns !== namespace || choices.length !== 1) ? undefined : expected);
      assert.equal(placeholder.extensionIssue, i === 1 && choices.length !== 1 ? 'invalid-placeholder-type' : undefined);
    }
    assert.equal(sha(session.serialize()), sha(bytes));
    const command = { kind: 'presentation.setShapeName', slideId: session.ast().presentation.slides[0].id, shapeId: '3', name: 'renamed ' + label };
    const receipt = applyWithHistory(session, command);
    assert.deepEqual(receipt.changedParts, [slide]);
    const wanted = inspect(session);
    assert.deepEqual(wanted, baseline.map((shape, i) => i === 1 ? { ...shape, name: command.name } : shape));
    for (const archiveMode of archiveModes) {
      const target = join(out, label + '-' + archiveMode + '.pptx');
      const output = writeCopy(session, target, archiveMode, slide);
      const saved = unzipSync(output), cold = open(target, output);
      try {
        assert.deepEqual(inspect(cold), wanted);
        assert.deepEqual(changedParts(bytes, output), [slide]);
        const raw = Buffer.from(saved[slide]).toString();
        assert.equal(raw.match(/<q:phTypeExt\b[^>]*>[\s\S]*?<\/q:phTypeExt>/gu).length, 2);
        const schema = await validateParts(cold, slide, layout);
        row.outputs.push({ archiveMode, sha256: sha(output), schema });
      } finally { cold.close(); }
    }
    report.cases.push(row);
  } finally { session.close(); }
}
writeFileSync(join(out, 'placeholder-extension.json'), JSON.stringify(report, null, 2) + '\n');
console.log('PPTX placeholder types, 5 source variants, 10 saved copies, slide and layout validation');
