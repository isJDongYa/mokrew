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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-masters');
const model = pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js'));
const { createPptxDocumentSession } = await import(model.href);
const fixture = join(fixtures, 'pptx-40-master-colors-and-backgrounds.pptx');
const bytes = readFileSync(fixture);
const session = () => createPptxDocumentSession(fixture, bytes);
const slidePart = number => `ppt/slides/slide${number}.xml`;
const slidePath = 'ppt/slideLayouts/slideLayout6.xml';
const masterPath = 'ppt/slideMasters/slideMaster1.xml';
const xml = (parts, path) => Buffer.from(parts[path]).toString();

test('PPTX-P092–PPTX-P096 match placeholders and retain independent inheritance and master visibility', () => {
  const source = session();
  try {
    const presentation = source.ast().presentation;
    const [first, second, third] = presentation.slides;
    const firstTitle = first.elements.find(shape => shape.id === '2');
    assert.deepEqual(firstTitle.placeholderSources, {
      direct: { partPath: slidePart(1), shapeId: '2', type: 'title', index: 0 },
      layout: { partPath: slidePath, shapeId: '2', type: 'title', index: 0 },
      master: { partPath: masterPath, shapeId: '2', type: 'title', index: 0 },
      transform: 'layout', autofit: 'master',
    });
    assert.equal(firstTitle.bounds.x, 760_000);
    assert.equal(first.directElements.find(shape => shape.id === '2').transformExplicit, false);
    const date = presentation.layouts.find(part => part.partPath === slidePath).effectiveElements
      .find(shape => shape.placeholder?.type === 'dt');
    assert.equal(date.placeholderSources.direct.index, 10);
    assert.equal(date.placeholderSources.master.index, 2);
    assert.equal(date.placeholderSources.master.type, 'dt');
    assert.equal(second.elements.find(shape => shape.id === '2').placeholderSources.transform, 'direct');
    assert.equal(second.elements.find(shape => shape.id === '2').bounds.x, 1_840_000);
    assert.equal(first.showMasterShapes, true);
    assert.equal(third.showMasterShapes, false);
    assert.deepEqual(first.inheritedElements.map(shape => shape.name), ['Master teal band', 'Layout blue rule']);
    assert.deepEqual(third.inheritedElements.map(shape => shape.name), ['Layout blue rule']);
    const reserve = presentation.layouts.find(shape => shape.name === 'Reserve tide layout');
    assert.equal(reserve.preserve, true);
    assert.equal(presentation.slides.some(slide => slide.layout?.partPath === reserve.partPath), false);
    assert.equal(presentation.masters[0].background.fill.color, '#F1E4D2');
    assert.equal(presentation.layouts.find(part => part.partPath === slidePath).background.kind, 'theme-reference');
  } finally { source.close(); }
});

test('PPTX-P097–PPTX-P101 read background references, effective theme maps, role fonts, and effects', () => {
  const source = session();
  try {
    const presentation = source.ast().presentation;
    const [first, second, , fourth, fifth, sixth] = presentation.slides;
    assert.equal(first.background.index, 1001);
    assert.equal(first.background.scheme, 'bg1');
    assert.equal(first.background.fill.color, '#CBE9F2');
    assert.equal(first.backgroundOrigin, 'layout');
    assert.equal(first.theme.colorMap.accent1, 'accent2');
    assert.equal(first.elements.find(element => element.id === '3').fill.color, '#B23E35');
    assert.equal(second.theme.colorMap.accent1, 'accent1');
    assert.equal(second.elements.find(element => element.id === '3').fill.color, '#1A63A7');
    assert.equal(fourth.theme.overridePartPath, 'ppt/theme/harborSunset.xml');
    assert.equal(fourth.theme.colorSchemeName, 'Sunset palette');
    assert.equal(fourth.elements.find(element => element.id === '3').fill.color, '#E29E2C');
    assert.equal(fifth.backgroundOrigin, 'slide');
    assert.equal(fifth.background.fill.color, '#F6D9E6');
    assert.equal(sixth.backgroundOrigin, 'master');
    assert.equal(sixth.background.fill.color, '#F1E4D2');
    const { fonts, supplementalFonts, effectStyles, formatSchemeName } = presentation.masters[0].theme;
    assert.deepEqual(fonts, {
      majorLatin: 'Georgia', majorEastAsian: 'PingFang SC', majorComplexScript: 'Geeza Pro',
      minorLatin: 'Arial', minorEastAsian: 'PingFang SC', minorComplexScript: 'Geeza Pro',
    });
    assert.equal(supplementalFonts.major.Hans, '宋体');
    assert.equal(formatSchemeName, 'Harbor effects');
    assert.deepEqual(effectStyles.map(style => style.index), [1, 2, 3]);
    assert.equal(effectStyles[0].effects[0].type, 'outerShdw');
    assert.equal(effectStyles[0].effects[0].transparency, 62);
    assert.equal(effectStyles[2].scene3d, true);
  } finally { source.close(); }
});

test('PPTX-E077 PPTX-E082 PPTX-E083 save dimensions and different slide backgrounds through the AST', () => {
  const source = session();
  const oldParts = unzipSync(bytes);
  let saved;
  try {
    const [first, second] = source.ast().presentation.slides;
    const initialTitleBounds = first.elements[0].bounds;
    assert.equal(source.apply({ kind: 'presentation.setSlideSize', width: 9_144_000, height: 6_858_000, type: 'screen4x3' }).changed, true);
    assert.equal(source.apply({ kind: 'presentation.setSlideBackground', slideId: first.id, background: {
      kind: 'gradient', angle: 24.5, stops: [
        { position: 100, color: '#2F73A6' }, { position: 0, color: '#F8ECDD' },
        { position: 47.5, color: '#BACFE1', transparency: 20 },
      ],
    } }).changed, true);
    assert.equal(source.apply({ kind: 'presentation.setSlideBackground', slideId: second.id, background: { color: '#D5E5D5' } }).changed, true);
    assert.equal(source.ast().presentation.slides[0].background.fill.stops[1].position, 47.5);
    assert.deepEqual(source.ast().presentation.slides[0].elements[0].bounds, initialTitleBounds);
    saved = source.serialize();
  } finally { source.close(); }
  const parts = unzipSync(saved);
  const changed = new Set(['ppt/presentation.xml', slidePart(1), slidePart(2)]);
  for (const name of Object.keys(oldParts)) if (!changed.has(name)) assert.deepEqual(parts[name], oldParts[name], name);
  assert.match(xml(parts, 'ppt/presentation.xml'), /<p:sldSz\b[^>]*\bcx="9144000"[^>]*\bcy="6858000"/u);
  assert.match(xml(parts, slidePart(1)), /<a:gradFill\b.*?<a:gs pos="47500"><a:srgbClr val="BACFE1"><a:alpha val="80000"/u);
  assert.match(xml(parts, slidePart(1)), /<a:lin ang="1470000" scaled="1"/u);
  assert.match(xml(parts, slidePart(2)), /<a:solidFill><a:srgbClr val="D5E5D5"/u);
  const reopened = createPptxDocumentSession(fixture, saved);
  try {
    const presentation = reopened.ast().presentation;
    assert.deepEqual(presentation.slideSize, { width: 9_144_000, height: 6_858_000 });
    const [first, second] = presentation.slides;
    assert.equal(first.background.fill.kind, 'gradient');
    assert.equal(first.background.fill.angle, 24.5);
    assert.equal(first.background.fill.stops[1].transparency, 20);
    assert.equal(second.background.fill.color, '#D5E5D5');
    assert.equal(first.elements[0].placeholderSources.transform, 'layout');
    assert.equal(second.elements[0].placeholderSources.transform, 'direct');
    assert.equal(first.inheritedBackground.fill.color, '#CBE9F2');
    assert.equal(reopened.apply({ kind: 'presentation.setSlideBackground', slideId: first.id, background: null }).changed, true);
    assert.equal(reopened.ast().presentation.slides[0].backgroundOrigin, 'layout');
    assert.equal(reopened.ast().presentation.slides[0].background.fill.color, '#CBE9F2');
    const restoredCopy = createPptxDocumentSession(fixture, reopened.serialize());
    try { assert.equal(restoredCopy.ast().presentation.slides[0].backgroundOrigin, 'layout'); } finally { restoredCopy.close(); }
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-40-masters-edited-reopened.pptx'), saved);
});
