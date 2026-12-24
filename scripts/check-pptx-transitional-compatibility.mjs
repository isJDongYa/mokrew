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
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-transitional-compatibility');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const name = 'pptx-71-transitional-survey-panel.pptx';
const expectedView = {
  lastView: 'outlineView', showComments: false,
  normalView: { horizontalSplitter: 'minimized', verticalSplitter: 'maximized', showOutlineIcons: false,
    snapVerticalSplitter: true, preferSingleView: true, left: { percentage: 23.75, autoAdjust: false },
    top: { percentage: 71.25, autoAdjust: true } },
  slideViewport: { variableScale: true, scale: { x: { numerator: 124, denominator: 100 }, y: { numerator: 124, denominator: 100 } },
    origin: { x: -914400, y: -112 } },
  outlineViewport: { variableScale: false, scale: { x: { numerator: 85, denominator: 100 }, y: { numerator: 85, denominator: 100 } },
    origin: { x: 1371600, y: -79375 } },
  outlineSlides: [{ relationshipId: 'rIdOutlineSlide', collapsed: true }],
  sorterViewport: { variableScale: true, scale: { x: { numerator: 64, denominator: 100 }, y: { numerator: 64, denominator: 100 } },
    origin: { x: 180000, y: 152400 } }, sorterShowsFormatting: false,
  notesTextViewport: { variableScale: false, scale: { x: { numerator: 100, denominator: 100 }, y: { numerator: 100, denominator: 100 } },
    origin: { x: 0, y: 0 } },
  notesViewport: { variableScale: false, scale: { x: { numerator: 75, denominator: 100 }, y: { numerator: 75, denominator: 100 } },
    origin: { x: 152400, y: 0 } },
};
function settings(pres, guides) {
  assert.equal(pres.conformance, 'transitional');
  assert.equal(pres.properties.compatibilityMode, true);
  assert.equal(pres.properties.serverZoom, '50%');
  assert.deepEqual(pres.printProperties, { printWhat: 'slides', colorMode: 'clr', frameSlides: false,
    printHiddenSlides: false, scaleToFitPaper: false });
  assert.deepEqual(pres.showProperties, { mode: 'browse', showScrollbar: true, loop: false, showNarration: false,
    showAnimation: true, useTimings: true, selection: { kind: 'all' } });
  assert.deepEqual(pres.legacyWebProperties, { showAnimation: false, resizeGraphics: true, allowPng: false,
    relyOnVml: false, organizeInFolders: true, useLongFilenames: true, imageSize: '800x600',
    encoding: 'windows-1252', controlColor: 'whiteTextOnBlack' });
  assert.equal(pres.htmlPublication.showSpeakerNotes, true);
  assert.equal(pres.htmlPublication.title, '');
  assert.equal(pres.htmlPublication.outputProfile, 'W3C HTML4+CSS2');
  assert.equal(pres.htmlPublication.location.target, 'https://archive.example.invalid/presentation.htm');
  const { showGuides, ...view } = pres.viewProperties;
  assert.equal(showGuides, guides);
  for (const [key, value] of Object.entries(expectedView)) assert.deepEqual(view[key], value, key);
}

function appearance(slide) {
  const [visible, hidden] = slide.legacy.references;
  assert.deepEqual([visible.drawingId, visible.legacyShapeId, visible.namespaceUri], ['301', '_x0000_s1026',
    'http://schemas.openxmlformats.org/drawingml/2006/compatibility']);
  assert.deepEqual([visible.reference.drawingPart, visible.reference.drawingRelationshipId], ['ppt/drawings/legacyIndicator1.vml', 'rIdLegacyDrawing']);
  assert.equal(visible.reference.shape.image.relationshipId, 'rIdRaster');
  assert.equal(visible.reference.shape.image.partPath, 'ppt/media/legacyIndicator.png');
  assert.equal(hidden.reference.shape.hidden, true);
  assert.deepEqual(slide.legacy.preview.map(({ id, resourceId }) => [id, resourceId]),
    [['legacy:drawing:1026', 'ppt/media/legacyIndicator.png']]);
  const panel = slide.elements.find(({ id }) => id === '401');
  assert.deepEqual(panel.bounds, { x: 3657600, y: 1187450, width: 2286000, height: 685800 });
  assert.equal(panel.textBody.properties.leftInset, 18);
  assert.equal(panel.textBody.properties.topInset, 2.8346);
  assert.equal(panel.textBody.properties.fontScale, 75);
  assert.equal(panel.textBody.properties.lineSpaceReduction, 12.5);
}

test('PPTX-P110/P111/P115/P116 applies ECMA property defaults, retains historical view state and renders legacy coordinates and resources', async () => {
  const original = readFileSync(join(fixtures, name));
  const session = createPptxDocumentSession(name, original);
  try {
    const old = session.preview().presentation;
    const beforeValidation = await session.validateSchema({});
    assert.equal(beforeValidation.invalidParts, 0, JSON.stringify(beforeValidation));
    settings(old, false);
    appearance(old.slides[0]);
    assert.deepEqual(session.readPart('ppt/media/legacyIndicator.png'), Buffer.from(unzipSync(original)['ppt/media/legacyIndicator.png']));
    let command = { kind: 'presentation.setViewProperties', showGuides: true, snapToGrid: old.viewProperties.snapToGrid,
      snapToObjects: old.viewProperties.snapToObjects, gridSpacing: old.viewProperties.gridSpacing, guides: old.viewProperties.guides };
    assert.equal(session.apply(command).changed, true);
    command = { kind: 'presentation.setSlideBackground', slideId: old.slides[0].id, background: { color: '#FBF2DC' } };
    assert.equal(session.apply(command).changed, true);
    const bytes = session.save(), after = unzipSync(bytes);
    for (const [part, raw] of Object.entries(unzipSync(original))) {
      if (!['ppt/slides/slide1.xml', 'ppt/viewProps.xml'].includes(part)) assert.deepEqual(after[part], raw, part);
    }
    const xml = part => Buffer.from(after[part]).toString();
    assert.match(xml('ppt/viewProps.xml'), /lastView="outlineView"[^>]*showComments="false"/u);
    assert.match(xml('ppt/viewProps.xml'), /<p:restoredLeft sz="23750" autoAdjust="false"\/>/u);
    assert.match(xml('ppt/viewProps.xml'), /<p:restoredTop sz="71.25%"\/>/u);
    assert.match(xml('ppt/viewProps.xml'), /<p:origin x="-2.54cm" y="-112"\/>/u);
    assert.match(xml('ppt/slides/slide1.xml'), /<comp:legacyDrawing[^>]*spid="_x0000_s1026"\/>/u);
    assert.match(xml('ppt/slides/slide1.xml'), /<a:off x="4in" y="93.5pt"\/>/u);
    assert.match(xml('ppt/slides/slide1.xml'), /<a:bodyPr lIns="0.25in" tIns="1mm">/u);
    assert.match(xml('ppt/slides/slide1.xml'), /<a:normAutofit fontScale="75000" lnSpcReduction="12500"\/>/u);
    const reopened = createPptxDocumentSession(name, bytes);
    try {
      const next = reopened.preview().presentation;
      settings(next, true);
      appearance(next.slides[0]);
      assert.equal(next.slides[0].background.fill.color, '#FBF2DC');
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    } finally { reopened.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'comparison-71-native-transitional-edit-reopened.pptx'), bytes);
  } finally { session.close(); }
});
