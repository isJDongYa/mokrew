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
import * as fs from 'node:fs';
import { readFileSync, writeFileSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import * as processes from 'node:child_process';
import { join } from 'node:path';
import test from 'node:test';
import { installed } from '../document-check.mjs';
import { canvas } from './support/raster.mjs';
import { engine, out as proof, save, sha as hash } from './support/runtime.mjs';
import { witness } from './support/standard-sources.mjs';
import { verify } from './support/standard-verify.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { parsePdfDocumentModel } = await engine('document/pdfDocumentModel');
const { effectivePdfVersion } = await installed('document/dist/pdf/document/pdfVersion.js');
const verapdf = process.env.MOKREW_VERAPDF ?? 'verapdf';
const poppler = process.env.MOKREW_PDFTOPPM ?? 'pdftoppm';
const filename = 'pdf20-wtpdf-reuse-harbour-gate-footnote.pdf';
const source = join(proof, filename);
const reopened = join(proof,'reopened.pdf');
const alternateDescription = 'Opening time on Sundays is 08:00.';


function checkStructure(bytes) {
  const model = parsePdfDocumentModel(bytes);
  assert.equal(effectivePdfVersion(model), '2.0');
  const get = value => model.resolve(value).entries;
  const structure = get(model.catalog.entries.StructTreeRoot);
  const document = get(structure.K);
  assert.equal(document.S.value, 'Document');
  assert.deepEqual(structure.Namespaces, [document.NS]);
  assert.equal(get(document.NS).NS, 'http://iso.org/pdf2/ssn');
  const [title, paragraph, note] = document.K;
  const footnote = get(note);
  assert.equal(footnote.S.value, 'FENote');
  assert.deepEqual(footnote.NS, document.NS);
  const attr = get(footnote.A);
  assert.deepEqual(attr.O, { kind: 'name', value: 'FENote' });
  assert.deepEqual(attr.NoteType, { kind: 'name', value: 'Footnote' });
  const [label, body] = footnote.K;
  assert.equal(get(label).S.value, 'Lbl');
  const [bodyMcid, citation] = get(paragraph).K;
  assert.equal(bodyMcid, 1);
  assert.deepEqual(get(citation).Ref, [note]);
  assert.deepEqual(footnote.Ref, [citation]);
  assert.deepEqual(get(structure.ParentTree).Nums, [0, [title, paragraph, citation, label, body]]);
  const font = get(get(get(model.getPages()[0].dict.entries.Resources).Font).F1);
  assert.equal(font.Subtype.value, 'TrueType');
  assert.ok(model.resolve(get(font.FontDescriptor).FontFile2).data.length > 1000);
  assert.ok(model.resolve(font.ToUnicode).data.length > 100);
}

function validateProfile(id, path) {
  const xml = execFileSync(verapdf, ['--format', 'xml', '--flavour', 'wt1r', '--success', path],
    { encoding: 'utf8', maxBuffer: 4 * 1024 * 1024 });
  assert.match(xml, /<validationReport\b[^>]*profileName="WTPDF 1\.0 Reuse validation profile"[^>]*isCompliant="true"/u);
  for (const testNumber of [2, 3, 4]) {
    const rule = new RegExp(`<rule[^>]*clause="8\\.2\\.5\\.14"[^>]*testNumber="${testNumber}"[^>]*`
      + 'status="passed"[^>]*passedChecks="1"[^>]*failedChecks="0"', 'u');
    assert.match(xml, rule);
  }
  const report = join(proof, id + '-verapdf.xml');
  writeFileSync(report, xml);
  return report;
}

async function inspect(driver, id, path) {
  const bytes = readFileSync(path);
  checkStructure(bytes);
  await driver.open({ id, name: filename, bytes, history: [], cursor: 0, cleanCursor: 0 });
  const projection = await driver.project(id, { page: 1 });
  assert.equal(projection.pageCount, 1);
  assert.ok(projection.profileDeclarations.some(item => item.family === 'WTPDF' && item.label === 'WTPDF 1.0 reuse'));
  const note = projection.logicalStructure.elements.find(item => item.effectiveRole.role === 'FENote');
  assert.equal(note.noteType, 'Footnote');
  assert.equal(note.attributes.find(item => item.owner === 'FENote').values.NoteType, 'Footnote');
  const text = projection.pages[0].textItems.map(item => item.text).join(' ');
  assert.match(text, /pedestrian gate opens at 07:00/u);
  assert.match(text, /On Sundays, the gate opens at 08:00/u);
  const native = Buffer.from((await driver.render(id, 1, new AbortController().signal)).bytes);
  const independent = execFileSync(poppler, ['-r', '96', '-f', '1', '-l', '1', '-singlefile', '-png', path]);
  assert.ok(native.length > 7000 && independent.length > 7000);
  writeFileSync(join(proof, id + '-native.png'), native);
  writeFileSync(join(proof, id + '-poppler.png'), independent);
  return { note, render: { native: hash(native), poppler: hash(independent) }, validation: validateProfile(id, path) };
}

test('A WTPDF reuse footnote retains its citation, tagged body, fonts and appearance', async t => {
  const original = witness('F214');
  verify('footnote',proof);
  const driver = create({ context: async () => canvas }, fs, processes);
  t.after(()=>driver.release());
  const authored = readFileSync(source);
  checkStructure(authored);
  // Different pypdf versions emit either raw or hex-encoded file IDs.
  // Only the two identical trailer identifiers may vary across builds.
  function payload(bytes) {
    const data = bytes.toString('latin1');
    const id = /\/ID \[ <([0-9a-f]{32}(?:[0-9a-f]{32})?)> <\1> \]\n>>\nstartxref\n\d+\n%%EOF\s*$/u.exec(data);
    assert.ok(id);
    return hash(Buffer.from(data.slice(0,id.index)+id[0].replaceAll(id[1],'ID'),'latin1'));
  }
  assert.equal(payload(authored),payload(original));
  validateProfile('generated',source);
  writeFileSync(join(proof,'original.pdf'),original);
  const before = await inspect(driver,'source',join(proof,'original.pdf'));
  const command = {operation:'setStructureElement',elementId:before.note.id,alternateDescription};
  assert.equal(driver.apply('source',command).changed,true);
  assert.equal(driver.undo('source'),true);
  assert.equal(driver.redo('source'),true);
  const saved = Buffer.from(await driver.serialize('source',false));
  assert.deepEqual(saved.subarray(0,original.length),original);
  assert.ok(saved.length>original.length);
  writeFileSync(reopened,saved);
  const after = await inspect(driver,'reopened',reopened);
  assert.equal(after.note.alternateDescription,alternateDescription);
  assert.deepEqual(before.note.attributes,after.note.attributes);
  assert.deepEqual(before.render,after.render);
  save('F214',{source:hash(original),saved:hash(saved),appearance:before.render,ref:after.note.id});
});
