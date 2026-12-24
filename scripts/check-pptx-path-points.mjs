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
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-43-native-contours-and-fills.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-path-points');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { parsePptxDocument } = await load('growth.document.pptx/dist/engine/pptxRuntime/parser/document.js');
const { applyPptxTransaction } = await load('growth.document.pptx/dist/engine/pptxRuntime/editor/transaction.js');
const { compilePptxArchive } = await load('growth.document.pptx/dist/engine/pptxRuntime/compiler/package.js');
const { readOoxmlArchive, writeOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const path = join(fixtures,name);
const bytes = readFileSync(path);
const archive = readOoxmlArchive(bytes);
const open = (source = bytes) => createPptxDocumentSession(path,source);
const page = session => session.ast().presentation.slides[0];
const shape = session => page(session).elements.find(item => item.id === '4');
const text = bytes => new TextDecoder().decode(bytes);
const command = session => ({ kind:'presentation.setShapePathPoint', slideId:page(session).id, shapeId:'4',
  path:0,step:1,point:0,x:33000 });

test('PPTX-E170 commits lexical control points in the AST before a compiler writes any source part', () => {
  const { ast, entries } = parsePptxDocument(bytes);
  const [first, other] = ast.presentation.slides;
  const source = structuredClone(entries);
  const adjusted = applyPptxTransaction({ ast, sourceEntries: entries }, {
    kind: 'presentation.setShapePathPoint', slideId: first.id, shapeId: '4', path: 0, step: 1, point: 0, x: 33000,
  });
  assert.equal(adjusted.sourceEntries, entries);
  assert.deepEqual(entries, source);
  assert.equal(adjusted.ast.presentation.slides[1], other);
  assert.notEqual(adjusted.ast.presentation.slides[0], first);
  const geometry = adjusted.ast.presentation.slides[0].elements.find(item => item.id === '4').geometry;
  assert.deepEqual(geometry.source.paths[0].commands[1].points[0], { x: '33000', y: '0' });
  const saved = compilePptxArchive(adjusted.ast, adjusted.sourceEntries);
  assert.deepEqual(saved.changedParts, [first.partPath]);
  const reopened = open(saved.bytes);
  try { assert.deepEqual(shape(reopened).geometry, geometry); }
  finally { reopened.close(); }
});

test('PPTX-E170 moves a selected cubic Bézier control point while the other freeform commands survive native save/reopen', () => {
  const session = open();
  try {
    const original = shape(session).geometry;
    assert.deepEqual(original.source.paths[0].commands[1].points[0],{x:'14000',y:'0'});
    const parsed = original.paths[0].points.find(point => point.step === 1 && point.point === 0);
    assert.equal(parsed.kind,'cubicBezTo');
    assert.equal(parsed.control,true);
    assert.equal(parsed.nativeX,14000);
    assert.throws(() => session.apply({ ...command(session), point:3 }),/path point was not found/u);
    assert.throws(() => session.apply({ ...command(session), x:Infinity }),/path point is out of range/u);
    assert.ok(session.serialize().equals(bytes));
    assert.equal(session.apply(command(session)).changed,true);
    assert.equal(session.apply(command(session)).changed,false);
    const saved = session.serialize();
    const edited = readOoxmlArchive(saved);
    for (const [part, data] of archive) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(edited.get(part),data,part);
    const markup = text(edited.get('ppt/slides/slide1.xml'));
    assert.match(markup,/<a:cubicBezTo><a:pt x="33000" y="0"\/><a:pt x="73000" y="0"\/><a:pt x="100000" y="19000"\/><\/a:cubicBezTo>/u);
    const reopened = open(saved);
    try {
      const actual = shape(reopened).geometry;
      const expected = structuredClone(original.source);
      expected.paths[0].commands[1].points[0].x = '33000';
      assert.deepEqual(actual.source,expected);
      assert.notEqual(actual.paths[0].d,original.paths[0].d);
      assert.equal(actual.paths[1].d,original.paths[1].d);
      assert.deepEqual(shape(reopened).bounds,shape(session).bounds);
    } finally { reopened.close() }
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-43-path-points-native-reopened.pptx'),saved);
  } finally { session.close() }
});

test('A locked path point keeps the original native geometry and file bytes', () => {
  const locked = new Map(archive);
  const old = text(locked.get('ppt/slides/slide1.xml'));
  const marked = old.replace('<a:spLocks noResize="1"','<a:spLocks noEditPoints="1" noResize="1"');
  assert.notEqual(old,marked);
  locked.set('ppt/slides/slide1.xml',Buffer.from(marked));
  const written = writeOoxmlArchive(locked);
  const session = open(written);
  try {
    assert.equal(shape(session).locks.noEditPoints,true);
    assert.throws(() => session.apply(command(session)),/noEditPoints/u);
    assert.ok(session.serialize().equals(written));
  } finally { session.close() }
});
