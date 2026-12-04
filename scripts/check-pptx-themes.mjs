import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-themes');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const fixture = join(fixtures, 'pptx-54-theme-gallery-and-font-replacement.pptx');
const raw = readFileSync(fixture);
const source = () => createPptxDocumentSession(fixture, raw);
const adopted = 'ppt/theme/theme3.xml';
const original = 'ppt/theme/theme1.xml';
const part = 'ppt/slideMasters/slideMaster1.xml';
const xml = (archive, path) => Buffer.from(archive[path]).toString();
const swatch = deck => deck.slides[0].elements.find(shape => shape.name === 'Palette swatch').fill.color;
const theme = (deck, path) => deck.themes.find(candidate => candidate.partPath === path);

test('PPTX-E079 changes the existing slide master relationships and keeps the old theme selectable after reopening', () => {
  const native = source();
  let saved;
  try {
    assert.equal(swatch(native.ast().presentation), '#B23E35');
    assert.equal(native.apply({ kind: 'presentation.setPresentationTheme', themePartPath: adopted }).changed, true);
    const deck = native.ast().presentation;
    assert.ok(deck.masters.every(master => master.theme.partPath === adopted));
    assert.equal(swatch(deck), '#447D84');
    assert.equal(theme(deck, original).name, 'Harbor inspection theme');
    assert.equal(native.state().legacyFallbackCount, 0);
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
    assert.equal(reopened.apply({ kind: 'presentation.setPresentationTheme', themePartPath: original }).changed, true);
    assert.equal(swatch(reopened.ast().presentation), '#B23E35');
  } finally { reopened.close(); }
});

test('PPTX-E080 PPTX-E081 set a palette on the selected master and replace native typeface declarations', () => {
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
    assert.equal(native.apply({ kind: 'presentation.replacePresentationFonts', from: 'arial', to: 'Georgia' }).changed, true);
    assert.equal(native.ast().presentation.masters[0].theme.fonts.majorLatin, 'Georgia');
    assert.equal(native.state().legacyFallbackCount, 0);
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
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-54-theme-palette-font-reopened.pptx'), saved);
});
