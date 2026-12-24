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
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync, zipSync } from 'fflate';

const source = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-presentation-graph');
const model = pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js'));
const { createPptxDocumentSession } = await import(model.href);
const main = 'ppt/presentation.xml';
const settings = 'ppt/presProps.xml';
const views = 'ppt/viewProps.xml';
const scope = 'regressions/parser-source';
const authored = 'pptx-09-native-show-settings.pptx';
const graph = scope + '/pptx-09-authoritative-presentation-graph.pptx';
const explicitPresent = scope + '/pptx-09-authoritative-presenter.pptx';
const explicitKiosk = scope + '/pptx-09-authoritative-kiosk.pptx';
const guided = 'pptx-10-saved-view-and-guides.pptx';
const mastered = 'pptx-40-master-colors-and-backgrounds.pptx';
const fonted = 'pptx-46-embedded-font-metrics-and-fallback.pptx';
const relationshipNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const captureTag = '<fixture:capturedRoster xmlns:fixture="urn:mokrew:test:pptx:custom-show">';
const annotatedShow = '<p:extLst><p:ext uri="urn:mokrew:test:pptx:custom-show">' + captureTag
  + '<fixture:sld xmlns:r="' + relationshipNamespace + '" r:id="R55cb9f065f4444d4"/>'
  + '</fixture:capturedRoster></p:ext></p:extLst>';
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
const read = name => readFileSync(join(source, name));
const open = (name, bytes = read(name)) => createPptxDocumentSession(name, bytes);
const titleId = '2';
const regularText = 'Batch 03 parser graph witness';
const save = (name, bytes) => {
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
};

if (process.env.MOKREW_WRITE_PPTX_PARSER_FIXTURES === '1') {
  const parts = unzipSync(read(authored));
  const xml = Buffer.from(parts[main]).toString();
  const order = xml.match(/<p:sldIdLst>([\s\S]+?)<\/p:sldIdLst>/u);
  const entries = order[1].match(/<p:sldId\s[^>]+\/>/gu);
  assert.equal(entries.length, 5);
  assert.match(entries[0], /\bid="256"/u);
  assert.match(entries[1], /\bid="257"/u);
  const newOrder = [entries[1], entries[0], ...entries.slice(2)];
  const root = xml.replace(order[1], newOrder.join(''))
    .replace('<p14:sldId id="256"/><p14:sldId id="257"/>', '<p14:sldId id="257"/><p14:sldId id="256"/>')
    .replace('<p:sldSz cx="12192000" cy="6858000"/>', '<p:sldSz cx="9700000" cy="7200000" type="custom"/>')
    .replace('<p:notesSz cx="6858000" cy="9144000"/>', '<p:notesSz cx="7772400" cy="10058400"/>')
    .replace('</p:custShow>', annotatedShow + '</p:custShow>');
  assert.match(root, /<p14:sldId id="257"\/><p14:sldId id="256"\/>/u);
  const properties = Buffer.from(parts[settings]).toString();
  assert.ok(properties.includes('<p:browse showScrollbar="0"/>'));
  const mtime = new Date('2026-12-05T12:00:00+08:00');
  for (const [name, mode] of [[graph, '<p:browse showScrollbar="0"/>'], [explicitPresent, '<p:present/>'],
    [explicitKiosk, '<p:kiosk restart="24100"/>']]) {
    const archive = zipSync({ ...parts, [main]: Buffer.from(root), [settings]: Buffer.from(properties.replace('<p:browse showScrollbar="0"/>', mode)) }, { level: 6, mtime });
    const path = join(source, name);
    mkdirSync(dirname(path), { recursive: true });
    if (existsSync(path)) assert.deepEqual(Buffer.from(archive), read(name), name);
    else writeFileSync(path, archive);
  }
}

function replaceFirstTitle(session) {
  const { id, elements } = session.ast().presentation.slides[0];
  const title = elements.find(element => element.id === titleId);
  assert.ok(title?.text);
  const receipt = session.apply({ kind: 'presentation.replaceText', slideId: id, search: title.text, replacement: regularText });
  assert.equal(receipt.changed, true);
}

function checkGraph(session, edited = false) {
  const { slideSize, notesSize, slideSizeType, slides, sections, customShows } = session.ast().presentation;
  assert.deepEqual(slideSize, { width: 9_700_000, height: 7_200_000 });
  assert.equal(slideSizeType, 'custom');
  assert.deepEqual(notesSize, { width: 7_772_400, height: 10_058_400 });
  assert.deepEqual(slides.map(slide => [slide.id, slide.partPath, slide.hidden]), [
    ['257', 'ppt/slides/slide2.xml', false], ['256', 'ppt/slides/slide1.xml', false], ['258', 'ppt/slides/slide3.xml', true],
    ['259', 'ppt/slides/slide4.xml', false], ['260', 'ppt/slides/slide5.xml', false],
  ]);
  assert.equal(slides[0].elements.find(element => element.id === titleId).text, edited ? regularText : 'Section A main');
  assert.deepEqual(sections.map(section => [section.name, section.slideIds]), [
    ['Field checks', ['257', '256', '258']], ['Review window', ['259', '260']],
  ]);
  assert.equal(sections[0].id, '{283EB840-7B64-45DF-8896-1D13A8B18790}');
  assert.deepEqual(customShows, [{ id: '1', name: 'Short briefing',
    relationshipIds: ['Rc890ff30af904115', 'Ra5510d933e634de2', 'R5af8e8c2d57d448d'],
    slideIds: ['256', '259', '260'] }]);
  assert.ok(session.readPart(main).toString().includes(annotatedShow));
  const [slide] = slides;
  const { relationshipSets } = session.ast().source;
  const related = (part, suffix) => relationshipSets.find(set => set.sourcePart === part).relationships.find(item => item.type.endsWith(suffix));
  assert.equal(slide.notes.partPath, 'ppt/notesSlides/notesSlide2.xml');
  assert.equal(slide.notes.text, 'Speaker note 2 / Section A main / full text retained.');
  assert.equal(related(slide.partPath, '/notesSlide').resolvedTarget, slide.notes.partPath);
  assert.equal(related(slide.notes.partPath, '/slide').resolvedTarget, slide.partPath);
}

test('PPTX-P066 PPTX-P067 PPTX-P068 PPTX-P069 PPTX-P070 PPTX-P071 PPTX-P072 PPTX-P102 read the authored slide order, tagged roster, pages and sizes from source', async () => {
  const doc = open(graph);
  checkGraph(doc);
  const original = read(graph);
  replaceFirstTitle(doc);
  checkGraph(doc, true);
  const written = doc.save();
  doc.close();
  const after = unzipSync(written);
  const before = unzipSync(original);
  assert.deepEqual(Object.keys(after).sort(), Object.keys(before).sort());
  assert.deepEqual(Object.keys(after).filter(part => !Buffer.from(after[part]).equals(before[part])), ['ppt/slides/slide2.xml']);
  const reopened = open(graph, written);
  checkGraph(reopened, true);
  const schema = await reopened.validateSchema({ part: main });
  assert.equal(schema.checkedParts, 1);
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  reopened.close();
  save('pptx-09-authoritative-graph-reopened.pptx', written);
  save('pptx-09-authoritative-graph-sha.json', JSON.stringify({ before: digest(original), after: digest(written), editedPart: 'ppt/slides/slide2.xml' }) + '\n');
});

test('PPTX-P073 PPTX-P078 PPTX-P079 PPTX-P080 read authored print preferences, show range, loop and all three modes', () => {
  const modes = [[graph, 'browse', { showScrollbar: false }], [explicitPresent, 'present', {}],
    [explicitKiosk, 'kiosk', { restartMilliseconds: 24_100 }]];
  for (const [fixture, mode, extra] of modes) {
    const sourceDoc = open(fixture);
    const check = session => {
      const { showProperties, printProperties } = session.ast().presentation;
      assert.deepEqual(printProperties, { printWhat: 'notes', colorMode: 'gray', frameSlides: true, printHiddenSlides: true, scaleToFitPaper: false });
      assert.deepEqual(showProperties, { mode, ...extra, loop: true, showNarration: true, showAnimation: true,
        useTimings: false, selection: { kind: 'range', start: 2, end: 4 }, penColor: '#336699' });
    };
    check(sourceDoc);
    const settingsBefore = sourceDoc.readPart(settings);
    replaceFirstTitle(sourceDoc);
    const compiled = sourceDoc.save();
    sourceDoc.close();
    const reopened = open(fixture, compiled);
    check(reopened);
    assert.deepEqual(reopened.readPart(settings), settingsBefore);
    reopened.close();
    save('pptx-09-authoritative-' + mode + '-reopened.pptx', compiled);
  }
});

test('PPTX-P074 PPTX-P075 PPTX-P076 PPTX-P077 PPTX-P081 retain saved view, splitters, independent scales, guide positions and origin', () => {
  const sourceDoc = open(guided);
  const start = sourceDoc.ast().presentation.viewProperties;
  assert.equal(start.lastView, 'sldSorterView');
  assert.deepEqual(start.normalView, { horizontalSplitter: 'restored', verticalSplitter: 'minimized',
    showOutlineIcons: false, snapVerticalSplitter: true, preferSingleView: true,
    left: { percentage: 21, autoAdjust: false }, top: { percentage: 72, autoAdjust: true } });
  assert.deepEqual(start.sorterViewport, { variableScale: true, origin: { x: 100, y: 200 },
    scale: { x: { numerator: 3, denominator: 8 }, y: { numerator: 1, denominator: 2 } } });
  assert.deepEqual(start.slideViewport, { variableScale: false, origin: { x: -310, y: 620 },
    scale: { x: { numerator: 4, denominator: 5 }, y: { numerator: 4, denominator: 5 } } });
  assert.deepEqual(start.guides, [{ orientation: 'vertical', position: 1_828_800 }, { orientation: 'horizontal', position: 1_220_787.5 }]);
  assert.deepEqual(start.gridSpacing, { width: 914_400, height: 457_200 });
  const guides = [{ orientation: 'vertical', position: 2_133_600 }, start.guides[1]];
  sourceDoc.apply({ kind: 'presentation.setViewProperties', ...start, guides });
  const compiled = sourceDoc.save();
  sourceDoc.close();
  const reopened = open(guided, compiled);
  assert.deepEqual(reopened.ast().presentation.viewProperties, { ...start, guides });
  assert.match(reopened.readPart(views).toString(), /<p:guide orient="vert" pos="1344"\s*\/>/u);
  reopened.close();
  save('pptx-10-saved-view-and-guides-reopened.pptx', compiled);
});

test('PPTX-P089 PPTX-P090 PPTX-P091 preserve slide to layout to original master and theme attachment', () => {
  const masterPath = 'ppt/slideMasters/slideMaster1.xml';
  const layoutPath = 'ppt/slideLayouts/slideLayout6.xml';
  const themePath = 'ppt/theme/theme1.xml';
  const check = doc => {
    const { slides, layouts, masters } = doc.ast().presentation;
    const graph = doc.ast().source.relationshipSets;
    const relationship = (part, suffix) => graph.find(set => set.sourcePart === part).relationships.find(item => item.type.endsWith(suffix));
    const slide = slides[0];
    const layout = layouts.find(item => item.partPath === layoutPath);
    const master = masters.find(item => item.partPath === masterPath);
    assert.deepEqual([slide.layout.partPath, relationship(slide.partPath, '/slideLayout').resolvedTarget], [layoutPath, layoutPath]);
    assert.deepEqual([layout.master.partPath, relationship(layoutPath, '/slideMaster').resolvedTarget], [masterPath, masterPath]);
    assert.deepEqual([master.theme.partPath, relationship(masterPath, '/theme').resolvedTarget], [themePath, themePath]);
    return { slide: slide.id, layout: layout.partPath, master: master.partPath, theme: master.theme.partPath };
  };
  const doc = open(mastered);
  const original = check(doc);
  replaceFirstTitle(doc);
  const compiled = doc.save();
  doc.close();
  const reopened = open(mastered, compiled);
  assert.deepEqual(check(reopened), original);
  reopened.close();
  save('pptx-40-parent-graph-reopened.pptx', compiled);
});

test('PPTX-A018 PPTX-A025 distinguish the authored definition, inherited appearance and layout-derived bounds', () => {
  const verify = doc => {
    const [inherited, local, , , painted, fallback] = doc.ast().presentation.slides;
    const raw = inherited.directElements.find(element => element.id === titleId);
    const resolved = inherited.elements.find(element => element.id === titleId);
    assert.equal(raw.transformExplicit, false);
    assert.equal(resolved.placeholderSources.transform, 'layout');
    assert.notDeepEqual(raw.bounds, resolved.bounds);
    assert.equal(resolved.bounds.x, 760_000);
    assert.equal(local.elements.find(element => element.id === titleId).placeholderSources.transform, 'direct');
    assert.equal(local.elements.find(element => element.id === titleId).bounds.x, 1_840_000);
    assert.equal(fallback.backgroundOrigin, 'master');
    assert.equal(fallback.directBackground, undefined);
    assert.equal(fallback.background.fill.color, '#F1E4D2');
    assert.equal(painted.backgroundOrigin, 'slide');
    assert.equal(painted.inheritedBackgroundOrigin, 'layout');
    assert.equal(painted.inheritedBackground.fill.color, '#CBE9F2');
    assert.equal(painted.directBackground.fill.color, '#F6D9E6');
  };
  const doc = open(mastered);
  verify(doc);
  replaceFirstTitle(doc);
  const bytes = doc.save();
  doc.close();
  const reopened = open(mastered, bytes);
  verify(reopened);
  reopened.close();
});

test('PPTX-P088 reads each embedded font variant and retains referenced bytes after saving', () => {
  const check = doc => {
    const [font] = doc.ast().presentation.embeddedFonts;
    assert.equal(font.typeface, 'Echo Ink Fixture Metric');
    assert.deepEqual(Object.entries(font.variants).map(([name, variant]) => [name, variant.relationshipId, variant.partPath, variant.encoding, variant.status]), [
      ['regular', 'rIdMetricRegular', 'ppt/fonts/metric-regular.ttf', 'sfnt', 'available'],
      ['bold', 'rIdMetricBold', 'ppt/fonts/metric-bold.fntdata', 'eot', 'available'],
      ['italic', 'rIdMetricItalic', 'ppt/fonts/metric-italic.ttf', 'sfnt', 'available'],
      ['boldItalic', 'rIdMetricBoldItalic', 'ppt/fonts/metric-boldItalic.fntdata', 'eot', 'available'],
    ]);
    return Object.fromEntries(Object.values(font.variants).map(variant => [variant.partPath, digest(doc.readPart(variant.partPath))]));
  };
  const fontDoc = open(fonted);
  const sourceHashes = check(fontDoc);
  replaceFirstTitle(fontDoc);
  const compiled = fontDoc.save();
  fontDoc.close();
  const reopened = open(fonted, compiled);
  assert.deepEqual(check(reopened), sourceHashes);
  reopened.close();
  save('pptx-46-font-relationships-reopened.pptx', compiled);
});
