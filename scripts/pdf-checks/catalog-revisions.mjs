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
import {execFileSync} from 'node:child_process';
import {readFileSync, writeFileSync} from 'node:fs';
import {join} from 'node:path';
import test from 'node:test';
import {engine, fixtures, out, parse, sample} from './support/runtime.mjs';

const { createPdf2DocumentSession } = await engine('editing/pdfDocumentSession');
const { readPdfDocumentModel } = await engine('pdfEngine');
const raster = (file, page) => execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
  ['-singlefile', '-r', '96', '-f', String(page), '-l', String(page), '-png', file]);

test('PDF-E250/E251/E252 edit structure roles, descriptions and sibling reading order without changing visual page content', async () => {
  const name = 'pdf-46-harbor-tagged-catalog.pdf';
  const original = sample(name);
  const base = await readPdfDocumentModel(name,parse(original).model);
  const session = createPdf2DocumentSession(name,original);
  const originalElement = base.logicalStructure.elements.find(item => item.id === 'struct:24:0');
  const changed = { operation:'setStructureElement', elementId:originalElement.id, role:'Formula',
    alternateDescription:'蓝色泊位示意 · berth plan' };
  const order = { operation:'setStructureOrder', parentId:'struct:22:0', order:['struct:23:0','struct:25:0','struct:24:0','struct:28:0'] };
  assert.throws(() => session.apply({...changed,elementId:'struct:39:0'}), /reachable/u);
  assert.throws(() => session.apply({...changed,role:'unmapped-role'}), /not defined/u);
  assert.throws(() => session.apply({...order,order:order.order.map((id,index) => index === 1 ? order.order[0] : id)}), /exactly/u);
  const revision = session.apply({operation:'batch',edits:[changed,order]});
  // This fixture has no Info dictionary. Saving the modification date also updates the trailer.
  assert.deepEqual([...revision.changedNodeIds].sort(),['pdf:document','pdf:object:22:0','pdf:object:24:0','pdf:object:40:0']);
  const model = session.ast().model;
  assert.equal(model.trailer.entries.Info.objectNumber,40);
  const info = model.resolve(model.trailer.entries.Info).entries;
  assert.deepEqual(Object.keys(info),['ModDate']);
  assert.match(info.ModDate,/^D:\d{14}Z$/u);
  assert.ok(session.undo());
  assert.deepEqual((await readPdfDocumentModel(name,session.ast().model)).logicalStructure,base.logicalStructure);
  assert.ok(session.redo());
  const saved = session.save();
  assert.deepEqual(saved.subarray(0,original.length),original);
  const file = join(out,'pdf-46-native-structures-edited-reopened.pdf');
  writeFileSync(file,saved);
  const reopened = createPdf2DocumentSession(file,readFileSync(file));
  const after = await readPdfDocumentModel(file,reopened.ast().model);
  const element = after.logicalStructure.elements.find(item => item.id === originalElement.id);
  assert.equal(element.type,'Formula');
  assert.equal(element.alternateDescription,'蓝色泊位示意 · berth plan');
  assert.deepEqual(element.kids,originalElement.kids);
  assert.equal(element.effectiveRole.role,'Formula');
  assert.deepEqual(after.logicalStructure.elements.find(item=>item.id===order.parentId).kids.map(item=>'struct:'+ item.ref),order.order);
  assert.deepEqual(after.logicalStructure.parentTree,base.logicalStructure.parentTree,'reverse marked-content ownership is untouched');
  assert.deepEqual(after.pages.map(page=>page.markedContent),base.pages.map(page=>page.markedContent));
  for (const pp of [1,2]) {
    assert.deepEqual(raster(file, pp), raster(join(fixtures, name), pp));
  }
  reopened.close();
  session.close();
});


test('Hybrid trailers keep the original file identifier and replace the revision identifier on edit', () => {
  const name = 'pdf-37-hybrid-reference-and-filter-pipeline.pdf', original = sample(name);
  const session = createPdf2DocumentSession(name, original);
  try {
    session.apply({ operation: 'setMetadata', values: { Title: 'Harbor hybrid verified' } });
    const bytes = session.save();
    assert.deepEqual(bytes.subarray(0, original.length), original);
    const { model } = parse(bytes);
    assert.deepEqual(model.xref.sections.map(section => section.kind), ['table', 'table', 'stream', 'table']);
    const identifiers = trailer => trailer.entries.ID.map(value => Buffer.from(value, 'latin1').toString('hex'));
    const previous = identifiers(model.xref.revisions[1].sections[0].trailer);
    assert.deepEqual(previous, ['0123456789abcdef1032547698badcfe', 'abcdef0123456789547698badcfe1032']);
    const current = identifiers(model.trailer);
    assert.equal(current.length, 2);
    assert.equal(current[0], previous[0]);
    assert.match(current[1], /^[0-9a-f]{32}$/u);
    assert.notEqual(current[1], previous[1]);
    writeFileSync(join(out, 'hybrid.pdf'), bytes);
  } finally { session.close() }
});
