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
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const fixtures = resolve(process.argv[2]);
const destination = resolve(process.argv[3]);
const load = (file) => import(pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime', file)).href);
const { parsePptxDocument } = await load('parser/document.js');
const { applyPptxTransaction } = await load('editor/transaction.js');
const { compilePptxArchive } = await load('compiler/package.js');
const { createPptxDocumentSession } = await load('session.js');
const sourceStyle = 'ppt/slideLayouts/slideLayout6.xml';
const crossMaster = 'ppt/slideLayouts/slideLayout14.xml';
const inheritedFixture = 'regressions/slide-layouts/pptx-75-inherited-title-layout-switch.pptx';

const open = name => {
  const bytes = readFileSync(join(fixtures, name));
  const { ast, entries } = parsePptxDocument(bytes);
  return { ast, sourceEntries: entries, revision: 0, original: bytes };
};
const slide = (snapshot, id = '256') => snapshot.ast.presentation.slides.find(item => item.id === id);
const title = (snapshot, id = '256') => slide(snapshot, id).elements.find(element => element.id === '2');
const font = (shape) => shape.textBody.paragraphs[0].defaultRunProperties;
const layout = (slideId, partPath) => ({ kind: 'presentation.setSlideLayout', slideId, layoutPartPath: partPath });
const save = (name, bytes) => {
  mkdirSync(destination, { recursive: true });
  writeFileSync(join(destination, name), bytes);
};
const compile = (snapshot) => {
  const compiled = compilePptxArchive(snapshot.ast, snapshot.sourceEntries);
  const parsed = parsePptxDocument(compiled.bytes);
  return { ...compiled, ast: parsed.ast, nativeEntries: parsed.entries };
};
const commit = (snapshot, command) => {
  const result = applyPptxTransaction(snapshot, command, {}, snapshot.revision);
  assert.equal(result.sourceEntries, snapshot.sourceEntries);
  assert.equal(result.result.changed, true);
  return { ...result, revision: snapshot.revision + 1 };
};

test('PPTX-E073/E517 switches the current AST to another master, preserving local content and authored transform before any save', () => {
  const initial = open(inheritedFixture);
  const originalShapes = initial.ast.presentation.slides[2].elements;
  assert.equal(font(title(initial)).fontFamily, 'Georgia');
  assert.equal(font(title(initial)).fontSize, 30);
  assert.equal(title(initial).placeholderSources.transform, 'layout');
  const draw = { x: 2130000, y: 825000, width: 6500000, height: 825000 };
  const edited = commit(initial, { kind: 'document.batch', commands: [
    { kind: 'presentation.replaceText', slideId: '256', search: 'Layout color mapping', replacement: 'Keep the authored intake title.' },
    { kind: 'presentation.setShapeTransform', slideId: '257', shapeId: '2', bounds: draw, rotation: 7, flipHorizontal: true },
    { kind: 'presentation.setShapeName', slideId: '256', shapeId: '2', name: 'Native current title node' },
  ] });
  const revised = commit(edited, { kind: 'document.batch', commands: [layout('256', crossMaster), layout('257', sourceStyle)] });
  assert.equal(edited.ast.presentation.slides[0].layout.partPath, sourceStyle);
  assert.equal(revised.ast.presentation.slides[2], edited.ast.presentation.slides[2]);
  assert.equal(revised.ast.presentation.slides[2].elements, originalShapes);
  const first = title(revised);
  assert.equal(first.text, 'Keep the authored intake title.');
  assert.equal(first.name, 'Native current title node');
  assert.equal(first.meta, title(edited).meta);
  assert.equal(first.placeholderSources.layout.partPath, crossMaster);
  assert.equal(first.placeholderSources.master.partPath, 'ppt/slideMasters/slideMaster3.xml');
  assert.equal(first.placeholderSources.transform, 'layout');
  assert.deepEqual(first.bounds, { x: 1320000, y: 490000, width: 6500000, height: 820000 });
  assert.equal(font(first).fontFamily, 'Menlo');
  assert.equal(font(first).fontSize, 25);
  assert.equal(font(first).resolvedFontFamily, undefined);
  assert.equal(first.fill.color, '#D9E8F6');
  const second = title(revised, '257');
  assert.deepEqual(second.bounds, draw);
  assert.equal(second.rotation, 7);
  assert.equal(second.flipHorizontal, true);
  assert.equal(second.placeholderSources.transform, 'direct');
  assert.equal(second.placeholderSources.layout.partPath, sourceStyle);
  assert.equal(second.placeholderSources.master.partPath, 'ppt/slideMasters/slideMaster1.xml');
  assert.equal(slide(revised).background.fill.color, '#F8EEC5');
  assert.deepEqual(initial.sourceEntries, parsePptxDocument(initial.original).entries);
  const result = compile(revised);
  assert.deepEqual(result.changedParts, [
    'ppt/slides/_rels/slide1.xml.rels', 'ppt/slides/_rels/slide2.xml.rels', 'ppt/slides/slide1.xml', 'ppt/slides/slide2.xml',
  ]);
  for (const id of ['256','257']) {
    const { meta, ...current } = title(revised, id);
    const { meta: reopenedMeta, ...reopened } = title(result, id);
    assert.deepEqual(reopened, current);
    assert.equal(reopenedMeta.nodeId, meta.nodeId);
  }
  save('pptx-75-ast-layout-rebased-and-reopened.pptx', result.bytes);
});

test('PPTX re-resolves theme scheme color and a layout-to-master placeholder without materializing the archive first', () => {
  const initial = open('pptx-42-notes-and-handout-masters.pptx');
  const badge = snapshot => slide(snapshot).elements.find(element => element.id === '3');
  assert.equal(badge(initial).fill.color, '#B23E35');
  assert.equal(title(initial).placeholderSources.transform, 'layout');
  const native = commit(initial, { kind: 'presentation.formatTextRange', slideId: '256', shapeId: '2', start: 0, end: 6,
    style: { italic: true } });
  const masterOnly = 'ppt/slideLayouts/slideLayout7.xml';
  const edited = commit(native, layout('256', masterOnly));
  assert.equal(title(edited).placeholderSources.layout, undefined);
  assert.equal(title(edited).placeholderSources.master.partPath, 'ppt/slideMasters/slideMaster1.xml');
  assert.equal(title(edited).placeholderSources.transform, 'master');
  assert.equal(title(edited).textBody.paragraphs[0].runs[0].italic, true);
  assert.equal(badge(edited).fill.color, '#1A63A7');
  assert.equal(badge(edited).fill.scheme, 'accent1');
  assert.deepEqual(slide(edited).notes, slide(initial).notes);
  const compiled = compile(edited);
  assert.deepEqual(title(compiled).bounds, title(edited).bounds);
  assert.deepEqual(title(compiled).placeholderSources, title(edited).placeholderSources);
  assert.deepEqual(title(compiled).textBody, title(edited).textBody);
  assert.deepEqual(badge(compiled).fill, badge(edited).fill);
  save('pptx-42-ast-layout-to-master-reopened.pptx', compiled.bytes);
});

test('PPTX writes authored no-fill and cleared line while retaining the destination layout style in the current projection', () => {
  const initial = open(inheritedFixture);
  const styled = commit(initial, { kind: 'presentation.setShapeStyle', slideId: '256', shapeId: '2',
    fill: { kind: 'solid', color: '#88AACC' }, line: { color: '#445566', width: 2 } });
  const cleared = commit(styled, { kind: 'presentation.setShapeStyle', slideId: '256', shapeId: '2', fill: null, line: { kind: 'none' } });
  const revised = commit(cleared, layout('256', crossMaster));
  assert.deepEqual(title(revised).fill, { kind: 'none' });
  assert.equal(title(revised).line.color, '#4285B0');
  assert.equal(slide(revised).directElements[0].line, null);
  const result = compile(revised);
  assert.deepEqual(title(result).fill, title(revised).fill);
  assert.deepEqual(title(result).line, title(revised).line);
  save('pptx-75-authored-no-fill-with-inherited-outline.pptx', result.bytes);
});

test('PPTX keeps edited local text and geometry on an unmatched placeholder and restores the full layout state through undo', () => {
  const name = 'pptx-17-master-layout-design.pptx';
  const original = readFileSync(join(fixtures, name));
  const session = createPptxDocumentSession(name, original);
  try {
    const initial = session.ast();
    const bounds = initial.presentation.slides[0].elements[0].bounds;
    const local = { kind: 'presentation.setShapeText', slideId: '256', shapeId: '2', paragraphs: [{ runs: [{ text: 'Checked at intake' }] }] };
    session.apply(local);
    const edited = session.ast();
    const target = 'ppt/slideLayouts/slideLayout13.xml';
    session.apply(layout('256', target));
    const changed = session.ast();
    const revision = session.state().revision;
    assert.equal(session.apply(layout('256', target)).changed, false);
    assert.equal(session.state().revision, revision);
    const final = parsePptxDocument(session.serialize());
    for (const ast of [changed, final.ast]) {
      const first = ast.presentation.slides[0];
      assert.equal(first.layout.partPath, target);
      assert.equal(first.master.name, 'Calibration master');
      assert.equal(first.elements[0].text, 'Checked at intake');
      assert.deepEqual(first.elements[0].bounds, bounds);
      assert.equal(first.elements[0].placeholderSources, undefined);
      assert.equal(first.elements[0].placeholder.type, 'title');
    }
    assert.equal(session.undo(), true);
    assert.equal(session.ast(), edited);
    assert.equal(session.redo(), true);
    assert.equal(session.ast(), changed);
    session.undo();
    session.undo();
    assert.equal(session.ast(), initial);
    assert.deepEqual(session.serialize(), original);
  } finally { session.close() }
});
