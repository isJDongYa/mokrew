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
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-themes');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const { parsePptxDocument } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/parser/document.js')).href);
const { applyPptxTransaction } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/editor/transaction.js')).href);
const fixture = join(fixtures, 'pptx-54-theme-gallery-and-font-replacement.pptx');
const raw = readFileSync(fixture);
const source = () => createPptxDocumentSession(fixture, raw);
const adopted = 'ppt/theme/theme3.xml';
const original = 'ppt/theme/theme1.xml';
const part = 'ppt/slideMasters/slideMaster1.xml';
const xml = (archive, path) => Buffer.from(archive[path]).toString();
const swatch = deck => deck.slides[0].elements.find(shape => shape.name === 'Palette swatch').fill.color;
const theme = (deck, path) => deck.themes.find(candidate => candidate.partPath === path);

test('PPTX-E079 changes the existing slide master relationships and keeps the old theme selectable after reopening', async () => {
  const native = source();
  let saved;
  try {
    assert.equal(swatch(native.ast().presentation), '#B23E35');
    assert.equal(native.apply({ kind: 'presentation.setPresentationTheme', themePartPath: adopted }).changed, true);
    const deck = native.ast().presentation;
    assert.ok(deck.masters.every(master => master.theme.partPath === adopted));
    assert.equal(swatch(deck), '#447D84');
    assert.equal(native.preview({ view: 'pptx-agent-ast', selector: { scope: 'slide', page: 1 } }).pptx.slide.theme.partPath, adopted);
    assert.equal(theme(deck, original).name, 'Harbor inspection theme');
    saved = native.serialize();
  } finally { native.close(); }
  const before = unzipSync(raw);
  const after = unzipSync(saved);
  const rels = 'ppt/slideMasters/_rels/slideMaster1.xml.rels';
  for (const name of Object.keys(before)) if (name !== rels) assert.deepEqual(after[name], before[name], name);
  assert.match(xml(after, rels), /Target="..\/theme\/theme3\.xml"/u);
  const reopened = createPptxDocumentSession(fixture, saved);
  try {
    assert.equal(swatch(reopened.ast().presentation), '#447D84');
    assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    assert.equal(reopened.apply({ kind: 'presentation.setPresentationTheme', themePartPath: original }).changed, true);
    assert.equal(swatch(reopened.ast().presentation), '#B23E35');
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-54-theme-adopted-reopened.pptx'), saved);
});

test('PPTX-E080 PPTX-E081 set a palette on the selected master and replace native typeface declarations', async () => {
  const native = source();
  let saved, palettePart;
  try {
    assert.equal(native.apply({ kind: 'presentation.setPresentationTheme', themePartPath: adopted }).changed, true);
    assert.throws(() => native.apply({ kind: 'presentation.setSlideMasterPalette', masterPartPath: part,
      colors: { accent24: '#222222' } }), /Unknown PPTX color role/u);
    assert.equal(native.apply({ kind: 'presentation.setSlideMasterPalette', masterPartPath: part,
      colors: { accent2: '#256A55' } }).changed, true);
    const deck = native.ast().presentation;
    palettePart = deck.masters[0].theme.partPath;
    assert.notEqual(palettePart, adopted);
    assert.equal(swatch(deck), '#256A55');
    assert.equal(deck.masters[0].theme.colors.accent1, '#2A6F70');
    assert.equal(theme(deck, adopted).colors.accent2, '#447D84');
    assert.equal(deck.masters[0].theme.fonts.majorLatin, 'Arial');
    const query = () => native.preview({ view: 'pptx-agent-ast', selector: { scope: 'master', masterPartPath: part } }).pptx.master.theme;
    assert.equal(query().colors.accent2, '#256A55');
    assert.equal(native.apply({ kind: 'presentation.replacePresentationFonts', from: 'arial', to: 'Georgia' }).changed, true);
    assert.equal(native.ast().presentation.masters[0].theme.fonts.majorLatin, 'Georgia');
    assert.equal(query().fonts.majorLatin, 'Georgia');
    const shape = native.ast().presentation.slides[0].elements.find(item => item.id === '4');
    assert.equal(native.preview({ view: 'pptx-agent-ast', selector: { scope: 'text', page: 1, shapeId: shape.id } })
      .pptx.paragraphs.items[0].runs.items[0].fontFamily, 'Georgia');
    saved = native.serialize();
  } finally { native.close(); }
  const changed = unzipSync(saved);
  assert.match(xml(changed, palettePart), /<a:accent2><a:srgbClr val="256A55"\s*\/><\/a:accent2>/u);
  assert.match(xml(changed, 'ppt/theme/theme3.xml'), /<a:accent2><a:srgbClr val="447D84"/u);
  assert.match(xml(changed, 'ppt/slides/slide1.xml'), /<a:latin typeface="Georgia"/u);
  assert.doesNotMatch(xml(changed, 'ppt/slides/slide1.xml'), /<a:latin typeface="Arial"/u);
  assert.deepEqual(changed['ppt/theme/harborSunset.xml'], unzipSync(raw)['ppt/theme/harborSunset.xml']);
  const reopened = createPptxDocumentSession(fixture, saved);
  try {
    const deck = reopened.ast().presentation;
    assert.equal(swatch(deck), '#256A55');
    assert.equal(deck.masters[0].theme.fonts.majorLatin, 'Georgia');
    assert.equal(deck.masters[1].theme.colors.accent2, '#447D84');
    assert.equal(deck.slides[3].theme.overridePartPath, 'ppt/theme/harborSunset.xml');
    assert.equal(deck.slides[3].theme.colors.accent1, '#E29E2C');
    assert.equal((await reopened.validateSchema({})).invalidParts, 0);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-54-theme-palette-font-reopened.pptx'), saved);
});

test('Theme, palette and typeface commands publish only a native transaction and retain original source storage', () => {
  const parsed = parsePptxDocument(raw);
  const commands = [
    { kind: 'presentation.setPresentationTheme', themePartPath: adopted },
    { kind: 'presentation.setSlideMasterPalette', masterPartPath: part, colors: { accent2: '#256A55' } },
    { kind: 'presentation.replacePresentationFonts', from: 'Arial', to: 'Georgia' },
  ];
  const before = [...parsed.entries];
  let state = { ast: parsed.ast, sourceEntries: parsed.entries, revision: 0 };
  for (const command of commands) {
    state = applyPptxTransaction(state, command);
    assert.equal(state.sourceEntries, parsed.entries);
    assert.equal(state.result.changed, true);
  }
  assert.deepEqual([...parsed.entries], before);
  assert.deepEqual(state.ast.structuralEdits.map(({ kind }) => kind), Array(3).fill('pptx.themeDesign'));
  assert.equal(swatch(state.ast.presentation), '#256A55');
  assert.equal(state.ast.presentation.masters[0].theme.fonts.majorLatin, 'Georgia');
  const noMatch = applyPptxTransaction(state, { kind: 'presentation.replacePresentationFonts', from: 'unavailable face', to: 'Arial' });
  assert.equal(noMatch.ast, state.ast);
  assert.equal(noMatch.result.changed, false);
  assert.throws(() => applyPptxTransaction(state, {
    kind: 'document.batch', commands: [
      { kind: 'presentation.setPresentationTheme', themePartPath: original },
      { kind: 'presentation.setSlideMasterPalette', masterPartPath: part, colors: { invalid: '#010203' } },
    ],
  }), /Unknown PPTX color role/u);
  assert.equal(swatch(state.ast.presentation), '#256A55');
});
