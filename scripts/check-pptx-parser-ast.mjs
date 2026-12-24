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
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-parser-ast');
const api = (name, path) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name, 'dist', path)).href);
const [
  { parsePptxDocument }, { createPptxDocumentSession }, { writeOoxmlArchive }, { decodeOoxmlXmlSource },
] = await Promise.all([
  api('growth.document.pptx', 'engine/pptxRuntime/parser/document.js'),
  api('growth.document.pptx', 'engine/pptxRuntime/session.js'),
  api('document', 'opc/opc/package.js'),
  api('document', 'opc/ooxml/xmlAst.js'),
]);
const { zipDirectory } = await api('document', 'opc/opc/zipCentralDirectory.js');
const plain = 'pptx-36-dispatch-package.pptx';
const strict = 'pptx-37-strict-channel-survey.pptx';
const printMaster = 'pptx-17-master-layout-design.pptx';
const grouped = 'pptx-27-decorative-reading-order-and-group-layers.pptx';
const translatedGroup = 'pptx-58-native-animation-cues-and-paragraphs.pptx';
const mediaSource = 'pptx-59-unsupported-media-and-poster.pptx';
const timed = 'pptx-19-object-clipboard-and-trigger.pptx';
const charted = 'pptx-07-tables-and-charts.pptx';
const picture = 'ppt/media/DECK%20detail.png';
const main = 'package/dispatch.xml';
const slidePart = 'package/hall/inspection.xml';
const load = name => readFileSync(join(fixtures, name));
const hash = value => createHash('sha256').update(value).digest('hex');
const byPart = (source, part) => source.relationshipSets.find(set => set.sourcePart === part).relationships;
const collect = list => list.flatMap(item => [item, ...collect(item.children ?? [])]);

mkdirSync(output, { recursive: true });

test('ZIP end record search stays inside the comment limit and respects the input view', () => {
  const source = load(plain);
  const expected = zipDirectory(source);
  const trailer = source.length - 22;
  assert.equal(source.readUInt32LE(trailer), 0x06054b50);
  assert.equal(source.readUInt16LE(trailer + 20), 0);
  for (const size of [0, 1, 21, 22, 23, 512, 65535]) {
    const bytes = Buffer.concat([Buffer.alloc(13), source, Buffer.alloc(size), Buffer.alloc(5)]).subarray(13, -5);
    bytes.writeUInt16LE(size, trailer + 20);
    if (size > 22) {
      bytes.writeUInt32LE(0x06054b50, source.length);
      bytes.writeUInt16LE(65535, source.length + 20);
    }
    assert.deepEqual(zipDirectory(bytes), expected);
    if (size) assert.throws(() => zipDirectory(bytes.subarray(0, bytes.length - 1)), {code:'ooxml-zip-central-directory'});
  }
  const empty = Buffer.alloc(22);
  empty.writeUInt32LE(0x06054b50);
  assert.deepEqual(zipDirectory(empty), []);
  for (const invalid of [Buffer.alloc(0), empty.subarray(0, 21), Buffer.concat([empty, Buffer.alloc(65536)])]) {
    assert.throws(() => zipDirectory(invalid), {code:'ooxml-zip-central-directory', offset:invalid.length});
  }
});

function record(name, file, details) {
  const source = load(file);
  writeFileSync(join(output, name + '.json'), JSON.stringify({ input: file, sha256: hash(source), ...details }, null, 2) + '\n');
}

function variants() {
  const original = load(plain);
  const { entries, ast } = parsePptxDocument(original);
  const sourceRel = ast.source.relationshipSets.find(set => set.sourcePart === main);
  const oldTarget = sourceRel.relationships.find(rel => rel.resolvedTarget === slidePart).target;

  function replace(part, before, after) {
    const copy = new Map(entries), source = decodeOoxmlXmlSource(entries.get(part));
    assert.ok(source.includes(before), before);
    copy.set(part, Buffer.from(source.replace(before, after)));
    return writeOoxmlArchive(copy);
  }
  return [
    ['regressions/parser-source/pptx-36-dangling-slide-target.pptx',
      replace(sourceRel.relationshipPart, oldTarget, './hall/missing.xml')],
    ['regressions/parser-source/pptx-36-truncated-package.pptx', original.subarray(0, original.length - 67)],
    ['regressions/parser-source/pptx-36-must-understand.pptx',
      replace(slidePart, 'mc:Ignorable="q"', 'mc:Ignorable="q" mc:MustUnderstand="q"')],
  ].map(([name, bytes]) => fixtureVariant(name, bytes));
}

function fixtureVariant(name, bytes) {
  const file = join(fixtures, name);
  if (!existsSync(file)) {
    assert.equal(process.env.MOKREW_WRITE_PPTX_PARSER_FIXTURES, '1', 'Parser fixtures must be present in test1.');
    mkdirSync(dirname(file), { recursive: true });
    writeFileSync(file, bytes, { flag: 'wx' });
  }
  assert.deepEqual(load(name), Buffer.from(bytes));
  return name;
}

test('PPTX-P401/P402/P403/P404/P408/P409/P411/P412/P413/P414/P417/A009/A015/A016 independently reads native source identities', () => {
  const bytes = load(plain);
  const { ast, entries, physicalEntries } = parsePptxDocument(bytes);
  const strictAst = parsePptxDocument(load(strict)).ast;
  assert.equal(ast.kind, 'pptx.presentation-ast');
  assert.deepEqual(ast, parsePptxDocument(Uint8Array.from(bytes)).ast);
  assert.notEqual(ast, parsePptxDocument(bytes).ast);
  assert.equal(ast.meta.sourceAnchor.locator, main);
  assert.deepEqual([ast.source.conformance, strictAst.source.conformance], ['transitional', 'strict']);
  assert.equal(ast.source.standard.part2, 'ECMA-376-2:2021 (5th edition)');
  assert.equal(ast.source.standard.part4, 'ECMA-376-4:2016 (5th edition)');
  assert.equal(strictAst.source.standard.part4, undefined);
  for (const extension of ['pptx', 'potx', 'ppsx', 'pptm', 'potm', 'ppsm']) {
    const file = extension === 'pptx' ? plain : 'comparison-38-identity.' + extension;
    assert.equal(parsePptxDocument(load(file)).ast.source.format, extension);
  }
  assert.deepEqual(ast.presentation.slides.map(s => [s.id, s.partPath]), [['256', slidePart], ['257', 'ppt/slides/slide2.xml']]);
  for (const slide of ast.presentation.slides) {
    const source = byPart(ast.source, main).find(item => item.id === slide.relationshipId);
    assert.equal(source.resolvedTarget, slide.partPath);
  }
  assert.deepEqual(ast.presentation.slides.map(slide => slide.elements.find(element => element.id === '2').meta.nodeId),
    ['pptx:shape:256:2', 'pptx:shape:257:2']);
  assert.equal(physicalEntries.length, entries.size);
  assert.equal(ast.source.parts.length, entries.size);
  assert.equal(ast.source.contentTypes.defaults.png, 'image/png');
  const internal = byPart(ast.source, slidePart).find(item => item.resolvedTarget === picture);
  assert.match(internal.target, /\.\.\//u);
  assert.equal(internal.targetMode, 'Internal');
  const external = ast.source.relationshipSets.flatMap(set => set.relationships)
    .find(rel => rel.target === 'https://example.com/deck%2Fview?gate=A#top');
  assert.deepEqual([external.targetMode, external.resolvedTarget], ['External', external.target]);
  assert.ok(!entries.has(external.target));
  assert.deepEqual(ast.source.resources.find(resource => resource.partPath === picture),
    { partPath: picture, contentType: 'image/png', bytes: entries.get(picture).byteLength, decode: 'deferred' });
  const repeated = new Map();
  for (const set of parsePptxDocument(load(printMaster)).ast.source.relationshipSets) {
    const ids = new Set();
    for (const rel of set.relationships) {
      assert.ok(!ids.has(rel.id));
      ids.add(rel.id);
      if (!repeated.has(rel.id)) repeated.set(rel.id, []);
      repeated.get(rel.id).push(rel.resolvedTarget);
    }
  }
  assert.ok([...repeated.values()].some(targets => new Set(targets).size > 1));
  record('parser-source', plain, { identity: ast.source.format,
    standard: ast.source.standard, main: ast.source.presentationPart, resources: ast.source.resources, external });
});

test('PPTX-P405/P406/P416 reports locations for an invalid relationship, truncated ZIP, and unavailable MustUnderstand namespace', () => {
  const [dangling, truncated, unavailable] = variants();
  for (const [name, expectedCode, locationAssertions] of [
    [dangling, 'broken-relationship', diagnostic => {
      assert.equal(diagnostic.location.partPath, main);
      assert.ok(diagnostic.location.relationshipId);
      assert.equal(diagnostic.location.target, './hall/missing.xml');
    }],
    [truncated, 'invalid-archive', (diagnostic, bytes) => {
      assert.equal(diagnostic.location.byteEnd, bytes.byteLength);
      assert.ok(diagnostic.location.byteStart >= 0 && diagnostic.location.byteStart < diagnostic.location.byteEnd);
    }],
    [unavailable, 'unavailable-markup-namespace', diagnostic => {
      assert.equal(diagnostic.location.partPath, slidePart);
      assert.match(diagnostic.message, /MustUnderstand.*urn:echoink:fixture:transfer/u);
    }],
  ]) {
    const bytes = load(name);
    assert.throws(() => parsePptxDocument(bytes), error => {
      assert.equal(error.name, 'PptxParseError');
      assert.equal(error.diagnostic.code, expectedCode);
      locationAssertions(error.diagnostic, bytes);
      record(expectedCode, name, { diagnostic: error.diagnostic });
      return true;
    });
  }
});

test('PPTX-P407/P415/A010/A017/A019/V509 retains opaque source elements and inactive MCE branches on saved AST reopen', () => {
  const { ast, entries } = parsePptxDocument(load(plain));
  const mainSlide = ast.presentation.slides[0];
  const text = mainSlide.elements.find(element => element.id === '2');
  const unknown = ast.source.opaqueMarkup.find(node => node.name === 'x:unknown' && node.partPath === slidePart);
  const inactive = ast.source.opaqueMarkup.filter(node => node.kind === 'inactive-compatibility-branch' && node.partPath === slidePart);
  const raw = decodeOoxmlXmlSource(entries.get(slidePart));
  assert.equal(unknown.namespaceUri, 'urn:echoink:fixture:unknown');
  assert.match(raw.slice(unknown.characterStart, unknown.characterEnd), /^<x:unknown\b/u);
  assert.equal(inactive.length, 3);
  const slices = inactive.map(node => raw.slice(node.characterStart, node.characterEnd));
  assert.match(slices[0], /^<mc:Choice Requires="a q">/u);
  assert.match(slices[2], /^<mc:Fallback>/u);
  assert.notEqual(text.text, 'Dispatch receipt ready');
  assert.equal(ast.presentation.slides[1].elements.find(element => element.id === '2').text, 'Dispatch receipt ready');
  const session = createPptxDocumentSession(plain, load(plain));
  try {
    const amended = 'Parser evidence approved in the dispatch yard';
    session.apply({ kind: 'presentation.replaceText', slideId: mainSlide.id, search: text.text, replacement: amended });
    assert.equal(session.ast().presentation.slides[0].elements.find(element => element.id === '2').text, amended);
    const file = session.serialize();
    writeFileSync(join(output, 'pptx-36-parser-opaque-roundtrip.pptx'), file);
    const reopened = parsePptxDocument(file);
    const savedSource = decodeOoxmlXmlSource(reopened.entries.get(slidePart));
    assert.equal(reopened.ast.presentation.slides[0].elements.find(element => element.id === '2').text, amended);
    for (const slice of slices) assert.ok(savedSource.includes(slice), 'Compiler must keep the original inactive source markup.');
    assert.ok(savedSource.includes(raw.slice(unknown.characterStart, unknown.characterEnd)));
    assert.ok(reopened.ast.source.opaqueMarkup.some(node => node.name === 'x:unknown' && node.namespaceUri === unknown.namespaceUri));
    record('opaque-reopen', plain, { file: 'pptx-36-parser-opaque-roundtrip.pptx', outputSha256: hash(file), unknown, inactive,
      originalInactiveSha256: slices.map(hash) });
  } finally {
    session.close();
  }
});

test('PPTX-P418/P419/P420/P421/A020/A021/A022/A024/A026 follows real drawing and cross-part references', () => {
  const layoutSource = parsePptxDocument(load(printMaster)).ast;
  const slide = layoutSource.presentation.slides[0];
  const layout = layoutSource.presentation.layouts.find(item => item.partPath === slide.layout.partPath);
  const master = layoutSource.presentation.masters.find(item => item.partPath === slide.master.partPath);
  assert.equal(layout.master.partPath, master.partPath);
  const [slideLayout, layoutMaster, masterTheme] = [[slide.partPath, '/slideLayout'], [layout.partPath, '/slideMaster'], [master.partPath, '/theme']]
    .map(([path, role]) => byPart(layoutSource.source, path).find(rel => rel.type.endsWith(role)));
  assert.deepEqual([slideLayout.resolvedTarget, layoutMaster.resolvedTarget, masterTheme.resolvedTarget],
    [layout.partPath, master.partPath, layoutSource.presentation.themes[0].partPath]);
  assert.equal(new Set([slide.partPath, layout.partPath, master.partPath, masterTheme.resolvedTarget]).size, 4);
  const groupSource = parsePptxDocument(load(grouped)).ast;
  const groupSlide = groupSource.presentation.slides[0];
  const group = groupSlide.elements.find(shape => shape.id === '43');
  assert.equal(group.type, 'group');
  assert.deepEqual(group.bounds, { x: 742950, y: 2476500, width: 6019800, height: 2571750 });
  assert.deepEqual(group.children.map(shape => shape.id), ['40', '57', '54']);
  assert.deepEqual(group.childBounds, { x: 742950, y: 2476500, width: 6019800, height: 2571750 });
  const transformed = parsePptxDocument(load(translatedGroup)).ast.presentation.slides[1].elements
    .find(shape => shape.id === '7');
  assert.deepEqual(transformed.bounds, { x: 2978150, y: 2413000, width: 5562600, height: 2571750 });
  assert.deepEqual(transformed.childBounds, { x: 2914650, y: 2400300, width: 5562600, height: 2571750 });
  assert.deepEqual(transformed.children.map(shape => shape.id), ['4', '5']);
  assert.deepEqual(group.children.map(shape => shape.meta.sourceAnchor.locator), ['40', '57', '54'].map(id => groupSlide.partPath + '#shape=' + id));
  const timing = parsePptxDocument(load(timed)).ast.presentation.slides[0];
  const trigger = timing.animations.find(item => item.trigger === 'shapeClick');
  assert.deepEqual([trigger.id, trigger.behaviorTimeNodeId, trigger.targetShapeId, trigger.triggerShapeId], ['2', '3', '5', '4']);
  const knownShapeIds = new Set(collect(timing.elements).map(shape => shape.id));
  assert.ok(knownShapeIds.has(trigger.targetShapeId) && knownShapeIds.has(trigger.triggerShapeId));
  const chartSource = parsePptxDocument(load(charted));
  const chartSlide = chartSource.ast.presentation.slides[1];
  const chart = chartSlide.elements.find(shape => shape.type === 'chart');
  assert.equal(chart.partPath, 'ppt/slides/charts/chart1.xml');
  const chartRel = byPart(chartSource.ast.source, chartSlide.partPath).find(rel => rel.type.endsWith('/chart'));
  const workbook = byPart(chartSource.ast.source, chart.partPath).find(rel => rel.type.endsWith('/package'));
  assert.deepEqual([chartRel.resolvedTarget, workbook.resolvedTarget], [chart.partPath, 'ppt/embeddings/fixture-chart-1.xlsx']);
  assert.deepEqual([...chartSource.entries.get(workbook.resolvedTarget).slice(0, 4)], [80, 75, 3, 4]);
  assert.deepEqual([chart.meta.nodeId, chartSource.ast.presentation.slides[2].elements.find(shape => shape.id === chart.id).meta.nodeId],
    ['pptx:shape:257:5', 'pptx:shape:258:5']);
  const media = parsePptxDocument(load(mediaSource));
  const mediaSlide = media.ast.presentation.slides[0];
  const mediaRelations = byPart(media.ast.source, mediaSlide.partPath);
  const notes = mediaRelations.find(rel => rel.type.endsWith('/notesSlide'));
  assert.equal(notes.resolvedTarget, mediaSlide.notes.partPath);
  assert.ok(media.entries.has(notes.resolvedTarget) && mediaSlide.notes.elements.length);
  const video = mediaSlide.elements.find(shape => shape.name === 'Legacy AVI playback');
  const videoRelation = mediaRelations.find(rel => rel.id === video.relationshipId);
  const posterRelation = mediaRelations.find(rel => rel.id === video.posterRelationshipId);
  assert.deepEqual([videoRelation.resolvedTarget, posterRelation.resolvedTarget],
    ['ppt/media/authored-legacy.avi', 'ppt/media/inspection-original.png']);
  assert.equal(videoRelation.resolvedTarget, video.resourceId);
  assert.equal(posterRelation.resolvedTarget, video.posterResourceId);
  assert.equal(Buffer.from(media.entries.get(video.resourceId)).subarray(0, 4).toString(), 'RIFF');
  record('source-notes-and-media', mediaSource, { notes: notes.resolvedTarget, media: video.resourceId, poster: video.posterResourceId });
  record('source-group-transform', translatedGroup, { bounds: transformed.bounds, childBounds: transformed.childBounds });
  record('source-layout', printMaster, { layout: slideLayout, master: layoutMaster, theme: masterTheme });
  record('source-group', grouped, { bounds: group.bounds, childBounds: group.childBounds, childIds: group.children.map(shape => shape.id) });
  record('source-animation', timed, { trigger });
  record('source-chart', charted, { chart: chart.partPath, workbook: workbook.resolvedTarget });
});

test('PPTX-P410 retains an undecodable embedded font and its load status through native save and reopen', () => {
  const base = 'pptx-46-embedded-font-metrics-and-fallback.pptx';
  const { entries, ast } = parsePptxDocument(load(base));
  const validFont = ast.presentation.embeddedFonts.find(font => font.typeface === 'Echo Ink Fixture Metric');
  assert.equal(validFont.variants.bold.status, 'available');
  const part = validFont.variants.bold.partPath;
  const corrupt = Buffer.from('fixture: intentionally unsupported font bytes\0');
  const copy = new Map(entries);
  copy.set(part, corrupt);
  const name = fixtureVariant('regressions/parser-source/pptx-46-unsupported-font.pptx', writeOoxmlArchive(copy));
  const original = load(name);
  const opened = parsePptxDocument(original);
  const { presentation } = opened.ast;
  const family = presentation.embeddedFonts.find(font => font.typeface === validFont.typeface);
  const bad = family.variants.bold;
  assert.deepEqual([bad.partPath, bad.relationshipId, bad.status], [part, validFont.variants.bold.relationshipId, 'unsupported']);
  assert.equal(bad.resourceId, undefined);
  assert.equal(family.variants.regular.status, 'available');
  assert.ok(opened.ast.source.parts.some(source => source.partPath === part && source.bytes === corrupt.length));
  assert.deepEqual(Buffer.from(opened.entries.get(part)), corrupt);
  const document = createPptxDocumentSession(name, original);
  try {
    const slide = document.ast().presentation.slides[0];
    document.apply({ kind: 'presentation.replaceText', slideId: slide.id,
      search: 'Pressure gauge lettering', replacement: 'Verified pressure gauge lettering' });
    const saved = document.serialize();
    const next = parsePptxDocument(saved);
    assert.equal(next.ast.presentation.embeddedFonts[0].variants.bold.status, 'unsupported');
    assert.equal(next.ast.presentation.slides[0].elements.find(element => element.id === '2').text, 'Verified pressure gauge lettering');
    assert.deepEqual(Buffer.from(next.entries.get(part)), corrupt);
    writeFileSync(join(output, 'pptx-46-unsupported-font-native-reopened.pptx'), saved);
    record('unsupported-resource-reopen', name, { base, part, status: bad.status, partSha256: hash(corrupt), savedSha256: hash(saved) });
  } finally {
    document.close();
  }
});

test('report missing drawing targets without bypassing package rejection or growing an unbounded list', () => {
  const { entries } = parsePptxDocument(load(timed));
  const rels = 'ppt/slides/_rels/slide1.xml.rels';
  const raw = decodeOoxmlXmlSource(entries.get(rels));
  const missing = Array.from({ length: 160 }, (_, i) => '<Relationship Id="missing' + i
    + '" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"'
    + ' Target="../diagrams/absent' + i + '.xml"/>');
  const next = raw.replace(/<\/(?:[\w.-]+:)?Relationships>/u, end => missing.join('') + end);
  assert.notEqual(raw, next);
  const copy = new Map(entries);
  copy.set(rels, Buffer.from(next));
  assert.throws(() => parsePptxDocument(writeOoxmlArchive(copy)), ({ diagnostic }) => {
    assert.equal(diagnostic.code, 'broken-relationship');
    assert.equal(diagnostic.missingTargetCount, missing.length);
    assert.equal(diagnostic.missingTargets.length, 128);
    assert.equal(diagnostic.location.relationshipId, 'missing0');
    assert.deepEqual(diagnostic.missingTargets[127], {
      relationshipId: 'missing127', sourcePart: 'ppt/slides/slide1.xml', partPath: rels,
      target: '../diagrams/absent127.xml', resolvedTarget: 'ppt/diagrams/absent127.xml',
    });
    assert.ok(Object.isFrozen(diagnostic.missingTargets));
    assert.ok(diagnostic.missingTargets.every(Object.isFrozen));
    return true;
  });
});

test('Modern review relationship errors identify the affected slide without accepting orphaned threads', () => {
  const source = load('pptx-52-native-review-anchors.pptx');
  const { entries } = parsePptxDocument(source);
  const partPath = 'ppt/slides/slide1.xml';
  const rels = 'ppt/slides/_rels/slide1.xml.rels';
  const verify = (part, match, replacement, message, expected) => {
    const edited = new Map(entries);
    const before = decodeOoxmlXmlSource(edited.get(part));
    const after = before.replace(match, replacement);
    assert.notEqual(before, after);
    edited.set(part, Buffer.from(after));
    assert.throws(() => parsePptxDocument(writeOoxmlArchive(edited)), ({ diagnostic }) => {
      assert.equal(diagnostic.code, 'broken-relationship');
      assert.match(diagnostic.message, message);
      assert.deepEqual(diagnostic.location, { partPath, ...expected });
      return true;
    });
  };
  verify(partPath, /<p188:commentRel [^>]*\/>/u, '', /0 references, 1 relationships/u,
    { relationshipId: 'rSlideReview', target:'../comments/thread1.xml' });
  verify(rels, /<Relationship Id="rSlideReview"[^>]*\/>/u, '', /1 references, 0 relationships/u,
    { relationshipId: 'rSlideReview' });
  verify(partPath, 'r:id="rSlideReview"', 'r:id="rUnbound"', /relationship is missing/u,
    { relationshipId: 'rUnbound' });
});

test('PPTX open validates references in the raw slide, independently from later strict save checks', async () => {
  const {validatePptxPackageForSave}=await api('growth.document.pptx','engine/pptxRuntime/presentation/validation.js');
  const bytes=load(timed), {entries}=parsePptxDocument(bytes);
  const partPath='ppt/slides/slide1.xml';
  const source=decodeOoxmlXmlSource(entries.get(partPath));
  const edited=(from,to)=>{
    const copy=new Map(entries), xml=source.replace(from,to);
    assert.notEqual(xml,source);
    copy.set(partPath,Buffer.from(xml));
    return copy;
  };
  const results=[];
  for(const [element,from,to] of [
    ['a:stCxn','<a:stCxn id="4"','<a:stCxn id="00420001"'],
    ['a:endCxn','<a:endCxn id="5"','<a:endCxn id="420001"'],
    ['p:spTgt','<p:spTgt spid="6"','<p:spTgt spid="420001"'],
    ['p:tn','<p:cond delay="0"/>','<p:cond delay="0"><p:tn val="420001"/></p:cond>'],
  ]){
    const copy=edited(from,to), data=writeOoxmlArchive(copy);
    const location={partPath,target:'420001',element};
    const check=error=>{
      assert.equal(error.diagnostic?.code,'broken-relationship');
      assert.deepEqual(error.diagnostic.location,location);
      return true;
    };
    assert.throws(()=>parsePptxDocument(data),check);
    assert.throws(()=>validatePptxPackageForSave(copy),check);
    results.push({location,sha256:hash(data),refused:['open','save']});
  }
  const duplicate=edited('<p:cNvPr id="7"','<p:cNvPr id="0002"');
  const conflict=parsePptxDocument(writeOoxmlArchive(duplicate)).ast.identityConflicts;
  assert.deepEqual(conflict.map(c=>[c.code,c.shapeId,c.partPath]),[['duplicate-shape-id','2',partPath]]);
  assert.throws(()=>validatePptxPackageForSave(duplicate),/duplicate shape Id 2/u);
  // A failed open cannot contaminate the next session, even on the same paths.
  const valid=edited('<p:spTgt spid="6"','<p:spTgt spid="0006"');
  assert.equal(parsePptxDocument(writeOoxmlArchive(valid)).ast.identityConflicts,undefined);
  assert.equal(validatePptxPackageForSave(valid).slides,2);
  const last='ppt/slides/slide2.xml', saved=valid.get(last);
  valid.set(last,edited('<a:endCxn id="5"','<a:endCxn id="420001"').get(partPath));
  assert.throws(()=>validatePptxPackageForSave(valid),error=>{
    assert.deepEqual(error.diagnostic?.location,{partPath:last,target:'420001',element:'a:endCxn'});
    return true;
  });
  valid.set(last,saved);
  assert.equal(validatePptxPackageForSave(valid).slides,2);
  assert.deepEqual(load(timed),bytes);
  record('reference-validation',timed,{results,conflict,validPaddedId:true,recheckedLastSlide:last});
});

test('Read-only validation still projects nested compatibility attributes and default-namespace choices', async () => {
  const {validatePptxPackageForSave}=await api('growth.document.pptx','engine/pptxRuntime/presentation/validation.js');
  const {entries}=parsePptxDocument(load(timed));
  const part='ppt/slides/slide1.xml';
  const target='<p:spTgt spid="6"/>';
  const compatibility='http://schemas.openxmlformats.org/markup-compatibility/2006';
  const source=decodeOoxmlXmlSource(entries.get(part));
  assert.ok(source.includes(target));
  function input(replacement){
    const result=new Map(entries);
    result.set(part,Buffer.from(source.replace(target,replacement)));
    return result;
  }
  const illegal=input('<p:spTgt spid="6" xmlns:x="'+compatibility+'" xmlns:bad="urn:test:unavailable" x:MustUnderstand="bad"/>');
  assert.throws(()=>parsePptxDocument(writeOoxmlArchive(illegal)),/MustUnderstand/u);
  assert.throws(()=>validatePptxPackageForSave(illegal),/MustUnderstand/u);
  const wrap=inside=>'<AlternateContent xmlns="'+compatibility+'" xmlns:bad="urn:test:unavailable">'+inside+'</AlternateContent>';
  const choice='<Choice Requires="bad"><p:spTgt spid="420001"/></Choice>';
  const fallback='<Fallback>'+target+'</Fallback>';
  const wrongOrder=input(wrap(fallback+choice));
  assert.throws(()=>parsePptxDocument(writeOoxmlArchive(wrongOrder)),/Choice elements followed/u);
  assert.throws(()=>validatePptxPackageForSave(wrongOrder),/Choice elements followed/u);
  const valid=input(wrap(choice+fallback));
  assert.equal(parsePptxDocument(writeOoxmlArchive(valid)).ast.identityConflicts,undefined);
  validatePptxPackageForSave(valid);
});

test('The last declared slide is checked for its root, profile and retired IDs on every open',async()=>{
  const {validatePptxPackageForSave}=await api('growth.document.pptx','engine/pptxRuntime/presentation/validation.js');
  const {pptxIdentityExtension:uri,pptxIdentityNamespace:ns}=await api('growth.document.pptx','engine/pptxRuntime/ast/nodeIdentity.js');
  const {entries,ast}=parsePptxDocument(load(timed));
  const last=ast.presentation.slides.at(-1),part=last.partPath;
  assert.equal(part,'ppt/slides/slide2.xml');
  const xml=decodeOoxmlXmlSource(entries.get(part));
  const replace=value=>new Map(entries).set(part,Buffer.from(value));
  for(const [bad,message] of [
    [xml.replace('<p:sld ','<p:notes ').replace('</p:sld>','</p:notes>'),/sld root is missing/],
    [xml.replace('http://schemas.openxmlformats.org/presentationml/2006/main','urn:incorrect-profile'),/namespace does not match/],
  ]){
    const parts=replace(bad);
    assert.throws(()=>validatePptxPackageForSave(parts),message);
    assert.throws(()=>parsePptxDocument(writeOoxmlArchive(parts)),message);
  }
  const identities='<p:extLst><p:ext uri="'+uri+'"><mk:retired xmlns:mk="'+ns+'" ids="44 00045 44 0"/></p:ext></p:extLst>';
  const withIds=replace(xml.replace('</p:sld>',identities+'</p:sld>'));
  const input=writeOoxmlArchive(withIds);
  const retired=parsePptxDocument(input).ast.retiredIdentities.shapes;
  assert.deepEqual(retired[last.id],['44','45']);
  assert.ok(Object.isFrozen(retired[last.id]));
  assert.deepEqual(parsePptxDocument(load(timed)).ast.retiredIdentities,ast.retiredIdentities);
  record('last-slide-root',timed,{part,lastId:last.id,retired,sha256:hash(input)});
});
