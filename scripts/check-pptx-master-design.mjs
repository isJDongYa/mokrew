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
import { strFromU8, unzipSync, zipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-master-design');
const runtime = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const load = member => import(pathToFileURL(join(runtime, member + '.js')));
const { parsePptxDocument } = await load('parser/document');
const { applyPptxTransaction } = await load('editor/transaction');
const { createPptxDocumentSession } = await load('session');
const file = join(fixtures, 'pptx-17-master-layout-design.pptx');
const bytes = readFileSync(file);
const original = parsePptxDocument(bytes);
const snapshot = { ast: original.ast, sourceEntries: original.entries, revision: 0 };
const deck = original.ast.presentation;
const pick = (parts, name) => parts.find(part => part.name === name);
const dispatch = pick(deck.masters, 'Dispatch master');
const calibration = pick(deck.masters, 'Calibration master');
const worksheet = pick(deck.layouts, 'Calibration worksheet');
const layoutShape = worksheet.elements[0];
const first = deck.slides[0];
const bounds = { x: 1_651_000, y: 2_159_000, width: 4_699_000, height: 1_905_000 };
const withMaster = (kind, values, base = calibration) => ({ kind: 'presentation.' + kind, masterPartPath: base.partPath, ...values });
const withLayout = (kind, values, base = worksheet) => ({ kind: 'presentation.' + kind, layoutPartPath: base.partPath, ...values });
const byPart = (parts, path) => parts.find(part => part.partPath === path);
const xml = (parts, name) => strFromU8(parts[name]);
const rels = part => part.replace(/\/([^/]+)$/u, '/_rels/$1.rels');

function packageChanges(written, source = bytes) {
  const before = unzipSync(source), after = unzipSync(written);
  return [...new Set([...Object.keys(before), ...Object.keys(after)])].filter(part =>
    !before[part] || !after[part] || Buffer.compare(before[part], after[part]) !== 0).sort();
}

function stage(base, command) {
  const next = applyPptxTransaction(base, command, {}, base.revision);
  assert.strictEqual(next.sourceEntries, base.sourceEntries);
  assert.strictEqual(next.ast.source, base.ast.source);
  assert.equal(next.result.changed, true);
  return { ...next, revision: base.revision + 1 };
}

async function witness(id, command, verify, source = bytes, base = snapshot) {
  const candidate = stage(base, command);
  const session = createPptxDocumentSession(file, source);
  const previous = session.ast();
  const change = session.apply(command);
  assert.deepEqual(change.changedParts, candidate.result.changedParts);
  verify(session.ast().presentation, undefined, false, session);
  assert.equal(session.undo(), true);
  assert.strictEqual(session.ast(), previous);
  assert.equal(session.redo(), true);
  const written = session.save();
  assert.deepEqual(packageChanges(written, source), [...change.changedParts].sort());
  const parts = unzipSync(written);
  const cold = createPptxDocumentSession(file, written);
  try {
    verify(cold.ast().presentation, parts, true, cold);
    const validation = await cold.validateSchema({});
    assert.ok(validation.checkedParts > 30);
    assert.equal(validation.invalidParts, 0, JSON.stringify(validation.issues));
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, `pptx-17-${id}-native-reopened.pptx`), written);
    assert.deepEqual(readFileSync(file), bytes);
    return { written, parts, changed: [...change.changedParts].sort() };
  } finally { cold.close(); session.close() }
}

test('PPTX-E060 adds a blank master and owned theme plus layout', async () => {
  await witness('e060', withMaster('addSlideMaster', { name: 'New shift master' }), model => {
    const master = pick(model.masters, 'New shift master');
    assert.equal(master.elements.length, 0);
    assert.notEqual(master.theme.partPath, calibration.theme.partPath);
    assert.equal(master.layoutDeclarations.length, 1);
    const layout = byPart(model.layouts, master.layoutPartPaths[0]);
    assert.equal(layout.name, 'Blank');
    assert.equal(layout.type, 'blank');
    assert.equal(layout.master.partPath, master.partPath);
  });
});

test('PPTX-E061 copies the current populated source with layout and theme ownership', async () => {
  const batch = { kind: 'document.batch', commands: [
    withMaster('renameSlideMaster', { name: 'Dirty source' }, dispatch),
    withMaster('duplicateSlideMaster', { name: 'Dispatch backup' }, dispatch),
  ] };
  await witness('e061', batch, model => {
    const copy = pick(model.masters, 'Dispatch backup');
    const source = pick(model.masters, 'Dirty source');
    assert.notEqual(copy.theme.partPath, source.theme.partPath);
    assert.deepEqual(copy.theme.colors, source.theme.colors);
    assert.deepEqual(copy.elements.map(shape => [shape.id, shape.name, shape.bounds]), source.elements.map(shape => [shape.id, shape.name, shape.bounds]));
    const owned = master => master.layoutPartPaths.map(path => byPart(model.layouts, path));
    assert.deepEqual(owned(copy).map(layout => layout.name), owned(source).map(layout => layout.name));
    assert.ok(owned(copy).every(layout => layout.master.partPath === copy.partPath && !source.layoutPartPaths.includes(layout.partPath)));
    assert.ok(copy.layoutDeclarations.every(layout => !source.layoutDeclarations.some(source => source.id === layout.id)));
  });
});

test('PPTX-E062 keeps current slide and layout references when renaming a master', async () => {
  const { changed } = await witness('e062', withMaster('renameSlideMaster', { name: 'Dispatch revision' }, dispatch), model => {
    assert.equal(model.slides[0].master.name, 'Dispatch revision');
    assert.equal(model.slides[0].master.partPath, dispatch.partPath);
    assert.equal(byPart(model.layouts, first.layout.partPath).master.name, 'Dispatch revision');
  });
  assert.deepEqual(changed, [dispatch.partPath]);
});

test('PPTX-E063 deletes only an unused master and reclaims owned parts', async () => {
  assert.throws(() => stage(snapshot, withMaster('deleteSlideMaster', {}, dispatch)), /in use/u);
  await witness('e063', withMaster('deleteSlideMaster'), (model, parts) => {
    assert.deepEqual(model.masters.map(item => item.partPath), [dispatch.partPath]);
    assert.ok(!calibration.layoutPartPaths.some(path => byPart(model.layouts, path)));
    if (parts) for (const part of [calibration.partPath, ...calibration.layoutPartPaths, calibration.theme.partPath]) {
      assert.ok(!Object.hasOwn(parts, part));
      assert.ok(!Object.hasOwn(parts, rels(part)));
    }
  });
});

test('PPTX-E064 persists preservation for an unused native master', async () => {
  const { changed } = await witness('e064', withMaster('setSlideMasterPreserve', { preserve: true }), (model, parts) => {
    assert.equal(byPart(model.masters, calibration.partPath).preserve, true);
    assert.ok(!model.slides.some(slide => slide.master.partPath === calibration.partPath));
    if (parts) assert.match(xml(parts, calibration.partPath), /<p:sldMaster\b[^>]*preserve="1"/u);
  });
  assert.deepEqual(changed, [calibration.partPath]);
});

test('PPTX-E065 inserts an independently declared layout owned by its selected master', async () => {
  await witness('e065', withMaster('addSlideLayout', { name: 'New service diagram' }), model => {
    const layout = pick(model.layouts, 'New service diagram');
    assert.equal(layout.master.partPath, calibration.partPath);
    assert.equal(byPart(model.masters, calibration.partPath).layoutPartPaths.at(-1), layout.partPath);
    assert.deepEqual(layout.elements, []);
  });
});

test('PPTX-E066 moves the declared layout order without writing relationships', async () => {
  const { changed } = await witness('e066', withLayout('moveSlideLayout', { position: 0 }), model => {
    assert.deepEqual(byPart(model.masters, calibration.partPath).layoutPartPaths, [...calibration.layoutPartPaths].reverse());
  });
  assert.deepEqual(changed, [calibration.partPath]);
});

test('PPTX-E067 renames a layout without replacing the owned placeholder identity', async () => {
  const { changed } = await witness('e067', withLayout('renameSlideLayout', { name: 'Instrument chart' }), model => {
    const layout = byPart(model.layouts, worksheet.partPath);
    assert.equal(layout.name, 'Instrument chart');
    assert.deepEqual(layout.elements, worksheet.elements);
  });
  assert.deepEqual(changed, [worksheet.partPath]);
});

test('PPTX-E068 protects active layouts and deletes the unused authored layout', async () => {
  const used = byPart(deck.layouts, first.layout.partPath);
  assert.throws(() => stage(snapshot, withLayout('deleteSlideLayout', {}, used)), /in use/u);
  await witness('e068', withLayout('deleteSlideLayout'), (model, parts) => {
    assert.ok(!byPart(model.layouts, worksheet.partPath));
    assert.deepEqual(byPart(model.masters, calibration.partPath).layoutPartPaths, calibration.layoutPartPaths.slice(0, 1));
    if (parts) assert.ok(!Object.hasOwn(parts, worksheet.partPath) && !Object.hasOwn(parts, rels(worksheet.partPath)));
  });
});

test('PPTX-E069 appends a unique native layout placeholder and retains the original', async () => {
  const { changed } = await witness('e069', withLayout('addLayoutPlaceholder', { type: 'chart', bounds }), (model, parts) => {
    const shapes = byPart(model.layouts, worksheet.partPath).elements;
    assert.equal(shapes.length, 2);
    assert.deepEqual(shapes[0], layoutShape);
    assert.deepEqual([shapes[1].placeholder.type, shapes[1].placeholder.index, shapes[1].bounds], ['chart', 2, bounds]);
    if (parts) assert.match(xml(parts, worksheet.partPath), /<p:ph\b[^>]*type="chart"[^>]*idx="2"/u);
  });
  assert.deepEqual(changed, [worksheet.partPath]);
});

test('PPTX-E070 changes placeholder type without changing bounds, content, or native identity', async () => {
  const { changed } = await witness('e070', withLayout('setLayoutPlaceholder', { shapeId: layoutShape.id, type: 'pic' }), model => {
    const shape = byPart(model.layouts, worksheet.partPath).elements[0];
    assert.deepEqual([shape.id, shape.placeholder.index, shape.placeholder.type, shape.bounds, shape.text],
      [layoutShape.id, layoutShape.placeholder.index, 'pic', layoutShape.bounds, layoutShape.text]);
  });
  assert.deepEqual(changed, [worksheet.partPath]);
});

test('PPTX-E071 moves and sizes the selected placeholder without changing native identity or type', async () => {
  const { changed } = await witness('e071', withLayout('setLayoutPlaceholder', { shapeId: layoutShape.id, bounds }), model => {
    const shape = byPart(model.layouts, worksheet.partPath).elements[0];
    assert.deepEqual([shape.id, shape.placeholder, shape.bounds], [layoutShape.id, layoutShape.placeholder, bounds]);
  });
  assert.deepEqual(changed, [worksheet.partPath]);
});

test('PPTX-E072 updates resolved fonts and forks the shared theme without rewriting slide text', async () => {
  const fonts = { majorLatin: 'Georgia', minorLatin: 'Arial', majorEastAsian: 'Songti SC', minorEastAsian: 'PingFang SC',
    majorComplexScript: 'Arial', minorComplexScript: 'Tahoma' };
  const { changed } = await witness('e072', withMaster('setSlideMasterFonts', { name: 'Shift typography', fonts }, dispatch), model => {
    const master = byPart(model.masters, dispatch.partPath);
    assert.equal(master.theme.fontSchemeName, 'Shift typography');
    assert.deepEqual(master.theme.fonts, fonts);
    assert.deepEqual(byPart(model.masters, calibration.partPath).theme, calibration.theme);
    const title = model.slides[0].elements[0];
    assert.equal(title.text, first.elements[0].text);
    assert.deepEqual([title.textBody.paragraphs[0].runs[0].fontFamily, title.textBody.paragraphs[0].runs[0].resolvedFontFamily], ['+mj-lt', 'Georgia']);
  });
  assert.ok(!changed.includes(first.partPath));
  assert.ok(changed.includes(rels(dispatch.partPath)));
  assert.ok(!changed.includes(dispatch.theme.partPath));
});

test('PPTX-E074 removes only matching authored placeholder transforms and keeps the current text', async () => {
  const command = { kind: 'presentation.resetSlidePlaceholders', slideId: first.id };
  const { changed } = await witness('e074', command, model => {
    const slide = model.slides[0];
    const inherited = byPart(model.layouts, first.layout.partPath).effectiveElements.find(shape => shape.placeholder?.type === 'title');
    assert.equal(slide.directElements[0].transformExplicit, false);
    assert.equal(slide.elements[0].text, first.elements[0].text);
    assert.equal(slide.elements[0].placeholderSources.layout.partPath, first.layout.partPath);
    assert.equal(slide.elements[0].placeholderSources.transform, 'master');
    assert.deepEqual(slide.elements[0].bounds, inherited.bounds);
    assert.deepEqual(slide.elements[2].bounds, first.elements[2].bounds);
  });
  assert.deepEqual(changed, [first.partPath]);
});

test('The current master roster and newly authored layout placeholders are directly addressable by Agent', async () => {
  const source = createPptxDocumentSession(file, bytes);
  try {
    const read = selector => source.preview({ view: 'pptx-agent-ast', selector: { scope: 'master', ...selector } }).pptx;
    const firstPage = read({ limit: 1 }).masters;
    assert.equal(firstPage.items[0].partPath, dispatch.partPath);
    assert.equal(firstPage.nextOffset, 1);
    assert.equal(read({ snapshot: source.preview({ view: 'pptx-agent-ast' }).snapshot, offset: 1, limit: 1 }).masters.items[0].partPath, calibration.partPath);
    assert.equal(read({ masterPartPath: calibration.partPath, limit: 1 }).layouts.total, 2);
    source.apply(withLayout('addLayoutPlaceholder', { type: 'chart', bounds }));
    const extra = read({ layoutPartPath: worksheet.partPath, snapshot: source.preview({ view: 'pptx-agent-ast' }).snapshot, offset: 1, limit: 1 }).shapes.items[0];
    assert.deepEqual([extra.placeholder.type, extra.bounds], ['chart', bounds]);
    assert.equal(read({ layoutPartPath: worksheet.partPath, shapeId: extra.shapeId }).shape.nodeId, extra.nodeId);
    assert.throws(() => read({ masterPartPath: dispatch.partPath, layoutPartPath: worksheet.partPath }), /版式不属于该母版/u);
  } finally { source.close() }
});

test('Staged layout deletion, movement, slide assignment, and reset all compile in their composed order', async () => {
  const staged = stage(snapshot, withMaster('addSlideLayout', { name: 'Composition layout' }));
  const added = pick(staged.ast.presentation.layouts, 'Composition layout');
  const blank = byPart(deck.layouts, calibration.layoutPartPaths[0]);
  const target = { x: 1_143_000, y: 857_250, width: 5_715_000, height: 762_000 };
  const commands = [withMaster('addSlideLayout', { name: 'Composition layout' }),
    withLayout('deleteSlideLayout', {}, blank), withLayout('moveSlideLayout', { position: 0 }, added),
    withLayout('addLayoutPlaceholder', { type: 'title', bounds: target }, added),
    { kind: 'presentation.setSlideLayout', slideId: first.id, layoutPartPath: added.partPath },
    { kind: 'presentation.resetSlidePlaceholders', slideId: first.id },
  ];
  await witness('composed-layout', { kind: 'document.batch', commands }, (model, parts) => {
    assert.equal(model.slides[0].layout.partPath, added.partPath);
    assert.equal(model.slides[0].directElements[0].transformExplicit, false);
    assert.equal(model.slides[0].elements[0].text, first.elements[0].text);
    assert.deepEqual(model.slides[0].elements[0].bounds, target);
    assert.deepEqual(byPart(model.masters, calibration.partPath).layoutPartPaths, [added.partPath, worksheet.partPath]);
    if (parts) assert.ok(!parts[blank.partPath]);
  });
  const outline = { ...first.elements[0].bounds, x: first.elements[0].bounds.x + 6350 };
  await witness('reset-followed-by-transform', { kind: 'document.batch', commands: [
    { kind: 'presentation.resetSlidePlaceholders', slideId: first.id },
    { kind: 'presentation.setShapeTransform', slideId: first.id, shapeId: first.elements[0].id, bounds: outline },
  ] }, (model, parts, cold) => {
    assert.deepEqual(model.slides[0].elements[0].bounds, outline);
    if (cold) assert.equal(model.slides[0].directElements[0].transformExplicit, true);
  });
});

test('A masterless package accepts first-master creation from the existing empty selector', async () => {
  const parts = unzipSync(bytes);
  const presentation = 'ppt/presentation.xml';
  parts[presentation] = Buffer.from(xml(parts, presentation)
    .replace(/<p:sldMasterIdLst(?:\s[^>]*)?>[\s\S]*?<\/p:sldMasterIdLst>/u, ''));
  const unlink = (part, kind) => {
    parts[part] = Buffer.from(xml(parts, part).replace(/<(?:[\w-]+:)?Relationship\b[^>]*\/>/gu, node =>
      node.includes('/' + kind + '"') ? '' : node));
  };
  unlink(rels(presentation), 'slideMaster');
  for (const slide of deck.slides) unlink(rels(slide.partPath), 'slideLayout');
  const originalBytes = zipSync(parts);
  const parsed = parsePptxDocument(originalBytes);
  assert.deepEqual(parsed.ast.presentation.masters, []);
  await witness('masterless', { kind: 'presentation.addSlideMaster', masterPartPath: '', name: 'First master' }, model => {
    assert.deepEqual(model.masters.map(part => [part.name, part.theme.fonts.majorLatin]), [['First master', 'Arial']]);
    assert.equal(byPart(model.layouts, model.masters[0].layoutPartPaths[0]).name, 'Blank');
  }, originalBytes, { ast: parsed.ast, sourceEntries: parsed.entries, revision: 0 });
});
